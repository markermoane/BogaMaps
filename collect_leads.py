#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
collect_leads.py - Сбор лидов из 2ГИС и создание файла hot_leads.xlsx

Парсит 4 поисковые выдачи 2ГИС (Ижевск/Автосервисы, Ижевск/Стоматологии,
Казань/Автосервисы, Казань/Стоматологии), фильтрует компании малого/среднего
бизнеса без собственного сайта и формирует готовый файл с контактами.
"""

import csv
import json
import os
import re
import subprocess
import sys
import urllib.parse
from pathlib import Path

import openpyxl

BASE_DIR = Path(__file__).resolve().parent


# ============================================================================
# Константы и настройки
# ============================================================================

CITIES_QUERIES = [
    # (city_alias, search_query, output_xlsx_file)
    ("izhevsk", "avto servis", "izhevsk_avto.xlsx"),
    ("izhevsk", "stomatolog", "izhevsk_stomat.xlsx"),
    ("kazan", "avto servis", "kazan_avto.xlsx"),
    ("kazan", "stomatolog", "kazan_stomat.xlsx"),
]

NICHE_TEXTS = {
    "avto": {
        "whatsapp_text": "Здравствуйте! Хотите узнать точную стоимость ремонта вашего автомобиля? У нас есть онлайн-калькулятор, где можете рассчитать цену услуг онлайн. Запишитесь на диагностику!",
        "telegram_text": "Здравствуйте! Хотите узнать точную стоимость ремонта вашего автомобиля? У нас есть онлайн-калькулятор на сайте, где можете рассчитать цену услуг. Запишитесь на диагностику!",
    },
    "stomatology": {
        "whatsapp_text": "Здравствуйте! Хотите записаться на проверный осмотр? У нас есть мобильный сайт с квиз-записью на прием к врачу. Узнайте доступное время онлайн!",
        "telegram_text": "Здравствуйте! Хотите записаться на проверный осмотр? У нас есть мобильный сайт с квиз-записью на прием к врачу. Узнайте доступное время онлайн!",
    },
}

PHONE_PATTERN = re.compile(r'(\+7|8|7)?\s*\(?(\d{3})\)?\s*[\s-]?(\d{3})[\s-]?(\d{2})[\s-]?(\d{2})')
EXCLUDED_DOMAINS = {"vk.com", "t.me", "taplink.ru", "ok.ru"}


def normalize_phone(phone):
    """Нормализует телефон в формат +7XXXXXXXXXX."""
    if not phone:
        return ""
    # Удаляем все кроме цифр и +
    cleaned = re.sub(r'[^0-9+]', '', str(phone))
    # Если начинается с 8, заменяем на +7
    if cleaned.startswith('8'):
        cleaned = '+7' + cleaned[1:]
    # Если начинается с 7 (без +), добавляем +
    if cleaned.startswith('7') and not cleaned.startswith('+7'):
        cleaned = '+' + cleaned
    # Если +7 в начале, обеспечиваем формат +7XXXXXXXXXX (11 символов)
    if cleaned.startswith('+7') and len(cleaned) == 11:
        return cleaned
    # Если +7 но длиннее - обрезаем
    if cleaned.startswith('+7') and len(cleaned) > 11:
        cleaned = cleaned[:11]
    # Если +7 но короче - достраиваем
    if cleaned.startswith('+7') and len(cleaned) < 11:
        cleaned = cleaned + '0' * (11 - len(cleaned))
    # Fallback: извлекаем цифры и нормируем
    digits_only = re.sub(r'[^0-9]', '', cleaned)
    if len(digits_only) >= 10:
        if digits_only.startswith('8'):
            return '+7' + digits_only[1:10]
        elif digits_only.startswith('7'):
            return '+7' + digits_only[1:10]
        else:
            return '+7' + digits_only[:9]
    return "+7" + digits_only[:9] if digits_only else ""


def is_excluded_website(website):
    """Проверяет, является ли сайт исключением (соцсети вместо сайта)."""
    if not website:
        return True
    website_lower = website.lower().strip()
    # Если сайт ведет только на vk.com, t.me, taplink.ru, ok.ru
    for domain in EXCLUDED_DOMAINS:
        if domain in website_lower:
            return True
    return False


def get_niche_text(niche_key):
    """Возвращает текстовое предложение под нишу."""
    if niche_key in NICHE_TEXTS:
        return NICHE_TEXTS[niche_key]["whatsapp_text"]
    return ""


def construct_2gis_url(city_alias, search_query):
    """Конструирует URL для поиска 2ГИС с правильной кодировкой."""
    base = "https://2gis.ru"
    # URL-кодируем путь
    encoded_city = urllib.parse.quote(city_alias, safe='')
    encoded_query = urllib.parse.quote(search_query, safe='')
    return f"{base}/{encoded_city}/search/{encoded_query}"


def read_xlsx_data(filepath):
    """Читает данные из XLSX файла и возвращает список словарей.
    
    Учитывает структуру с расширенными колонками (phone_1, website_1 и т.д.),
    которые создает parser-2gis при парсинге.
    """
    data = []
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = wb.active
        
        # Получаем заголовки
        headers = []
        for c in range(1, ws.max_column + 1):
            val = ws.cell(row=1, column=c).value
            if val is not None:
                headers.append(str(val).strip())
            else:
                headers.append(f"col_{c}")
        
        # ЧИТАЕМ ДАННЫЕ - ищем строки с реальными данными (не заголовки)
        for r in range(2, ws.max_row + 1):
            row_data = {}
            has_data = False
            for c, header in enumerate(headers, 1):
                val = ws.cell(row=r, column=c).value
                if val is not None:
                    val_str = str(val).strip()
                    if val_str:  # Не пустые значения
                        has_data = True
                    row_data[header] = val_str
                else:
                    row_data[header] = ""
            
            # Если в строке есть хоть какие-то данные - добавляем
            if has_data:
                # Нормализуем имя поля 'Телефон' из возможных вариантов
                phone = row_data.get("Телефон", row_data.get("phone", row_data.get("Телефон 1", "")))
                website = row_data.get("Веб-сайт", row_data.get("website", row_data.get("Веб-сайт 1", "")))
                # Если нет в расширенных колонках, проверяем базовые
                if not phone:
                    phone = row_data.get("Телефон", "")
                if not website:
                    website = row_data.get("Веб-сайт", "")
                
                # Нормализуем название города
                city = row_data.get("Город", row_data.get("city", ""))
                
                data.append({
                    "name": row_data.get("Наименование", row_data.get("name", "")),
                    "address": row_data.get("Адрес", row_data.get("address", "")),
                    "phone": phone,
                    "website": website,
                    "rubrics": row_data.get("Рубрики", row_data.get("rubrics", "")),
                    "city": city,
                    "type": row_data.get("Тип", row_data.get("type", "")),
                })
    except Exception as e:
        print(f"Ошибка чтения {filepath}: {e}")
    return data


def filter_and_enhance_records(records):
    """Фильтрует записи: оставляем только компании без сайта (только соцсети)
    и enrich с телефонами, ссылками и текстом."""
    enhanced = []
    
    for rec in records:
        # Проверяем поле website - исключаем компании с собственным сайтом
        website = rec["website"]
        
        # Исключаем компании с собственным сайтом (не соцсети)
        if website and not is_excluded_website(website):
            # У компании есть свой сайт - пропускаем
            continue
        
        # Извлекаем телефон
        phone = rec["phone"]
        normalized_phone = normalize_phone(phone)
        if not normalized_phone:
            continue
        
        # Определяем нишу по названию или рубрикам
        name = rec["name"]
        rubrics = rec["rubrics"]
        niche_key = "stomatology" if re.search(r'стомат|зуб|зубная', (name + rubrics).lower()) else "avto"
        
        # Получаем текст предложения
        text = get_niche_text(niche_key)
        
        # Формируем ссылки WhatsApp и Telegram
        # normalized_phone формат +7XXXXXXXXXX
        # WhatsApp: https://wa.me/7XXXXXXXXXX (ставляем 7 после wa.me/)
        # Telegram: https://t.me/+7XXXXXXXXXX (формат с плюсом)
        wa_link = f"https://wa.me/{normalized_phone[1:]}"  # убираем + но оставляем 7
        tg_link = f"https://t.me/+{normalized_phone[1:]}" if normalized_phone.startswith('+7') else ""
        
        # Добавляем enriched данные
        enhanced_rec = {
            "Наименование": name,
            "Адрес": rec["address"],
            "Телефон": normalized_phone,
            "Веб-сайт": website or "",
            "Ниша": niche_key,
            "WhatsApp ссылка": wa_link,
            "Telegram ссылка": tg_link,
            "Первое предложение": text,
            "Город": rec["city"],
        }
        enhanced.append(enhanced_rec)
    
    return enhanced


def save_to_xlsx(records, filepath, sheet_name="Лиды без сайта"):
    """Сохраняет записи в XLSX файл."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    
    # Заголовки
    headers = [
        "Наименование", "Адрес", "Телефон", "Веб-сайт",
        "Ниша", "WhatsApp ссылка", "Telegram ссылка", "Первое предложение", "Город"
    ]
    ws.append(headers)
    
    # Данные
    for rec in records:
        row = [
            rec.get("Наименование", ""),
            rec.get("Адрес", ""),
            rec.get("Телефон", ""),
            rec.get("Веб-сайт", ""),
            rec.get("Ниша", ""),
            rec.get("WhatsApp ссылка", ""),
            rec.get("Telegram ссылка", ""),
            rec.get("Первое предложение", ""),
            rec.get("Город", ""),
        ]
        ws.append(row)
    
    wb.save(filepath)
    print(f"Сохранено {len(records)} записей в {filepath}")


def main():
    print("=" * 60)
    print("Сбор лидов из 2ГИС")
    print("=" * 60)
    
    # Шаг 1: Парсим 4 поисковые выдачи
    parsed_files = []
    for i, (city_alias, search_query, output_file) in enumerate(CITIES_QUERIES, 1):
        filepath = os.path.join(str(BASE_DIR), output_file)
        url = construct_2gis_url(city_alias, search_query)
        
        print(f"\n[{i}/4] Парсинг: {city_alias} -> {search_query}")
        print(f"URL: {url}")
        
        # Запускаем парсинг без headless режима (требуется для взаимодействия с DOM)
        # и с небольшим количеством записей для теста
        success = subprocess.run(
            [sys.executable, "parser-2gis.py", "-i", url,
             "-o", filepath, "-f", "xlsx",
             "--parser.max-records", "50",
             "--parser.skip-404-response", "yes"],
            cwd=str(BASE_DIR),
            capture_output=True,
            text=True,
            timeout=300
        )
        
        if success.returncode == 0:
            parsed_files.append(filepath)
            # Проверяем, сколько запирей собралось
            try:
                wb = openpyxl.load_workbook(filepath)
                ws = wb.active
                record_count = ws.max_row - 1  # минус заголовок
                print(f"  Успешно сохранено: {filepath} ({record_count} записей)")
            except:
                print(f"  Файл сохранен: {filepath}")
        else:
            print(f"  Предупреждение: парсинг завершен с кодом {success.returncode}")
            # Проверяем вывод stderr
            if success.stderr:
                print(f"  stderr: {success.stderr[:200]}")
    
    # Шаг 2: Собираем данные из всех файлов
    all_records = []
    for filepath in parsed_files:
        print(f"\nЧтение данных из {filepath}")
        records = read_xlsx_data(filepath)
        print(f"  Записей: {len(records)}")
        all_records.extend(records)
    
    print(f"\nВсего записей перед фильтрацией: {len(all_records)}")
    
    # Шаг 3: Фильтруем и enrich
    enhanced = filter_and_enhance_records(all_records)
    print(f"Записей после фильтрации (без сайта): {len(enhanced)}")
    
    # Шаг 4: Сохраняем результат
    output_file = os.path.join(str(BASE_DIR), "hot_leads.xlsx")
    save_to_xlsx(enhanced, output_file)
    
    # Статистика
    print("\n" + "=" * 60)
    print("Статистика:")
    print("=" * 60)
    cities_count = {}
    niche_counts = {}
    for rec in enhanced:
        city = rec.get("Город", "unknown")
        cities_count[city] = cities_count.get(city, 0) + 1
        niche = rec.get("Ниша", "unknown")
        niche_counts[niche] = niche_counts.get(niche, 0) + 1
    
    print(f"Всего лидов: {len(enhanced)}")
    print(f"По городам: {cities_count}")
    print(f"По нишам: {niche_counts}")
    print("\nГотово! Файл hot_leads.xlsx создан.")


if __name__ == "__main__":
    main()

# --- YANDEX DISK AUTO-UPLOAD ---
if __name__ == "__main__":
    try:
        from yadisk_sync import upload_file as _upload
        for _fn in ("hot_leads.xlsx", "leads.html"):
            _fp = BASE_DIR / _fn
            if _fp.exists():
                _upload(str(_fp), f"BogaMaps/{_fn}")
    except Exception as _e:
        print("Yandex Disk sync warning:", _e)
