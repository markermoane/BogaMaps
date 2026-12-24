import html
import re
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
import openpyxl
from yadisk_sync import upload_file

def clean_phone(raw: str) -> str:
    digits = re.sub(r"\D", "", str(raw or ""))
    if len(digits) == 11 and digits.startswith("8"):
        digits = "7" + digits[1:]
    return digits if len(digits) == 11 and digits.startswith("7") else ""

def is_mobile(phone: str) -> bool:
    return len(phone) == 11 and phone.startswith("79")

def check_url_alive(url: str) -> bool:
    if not url:
        return False
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=6) as resp:
            body = resp.read(15000).decode("utf-8", "ignore").lower()
            if "tgme_page_icon" in body and "tgme_page_title" not in body:
                return False
            if "страница не найдена" in body or "404 not found" in body:
                return False
            return resp.status == 200
    except Exception:
        return False

wb_out = openpyxl.Workbook()
ws_out = wb_out.active
ws_out.title = "Лиды без сайта"
ws_out.append([
    "Название", "Адрес", "Телефон", "Тип номера", "Ниша",
    "ВКонтакте (валидный)", "Telegram (из 2ГИС)", "WhatsApp", "Telegram по номеру",
    "Поиск в ВК", "Город", "Готовый оффер"
])

leads = []
seen = set()

for file in sorted(Path(".").glob("*.xlsx")):
    if file.name == "hot_leads.xlsx":
        continue
    city = "Ижевск" if "izhevsk" in file.name.lower() else ("Казань" if "kazan" in file.name.lower() else "")
    niche = "Автосервис" if "avto" in file.name.lower() else ("Стоматология" if "stomat" in file.name.lower() else file.stem)

    try:
        wb = openpyxl.load_workbook(file, data_only=True)
    except Exception:
        continue
    ws = wb.active
    headers = [str(c.value or "").strip().lower() for c in ws[1]]

    idx_name = next((i for i, h in enumerate(headers) if "назван" in h or "name" in h), 0)
    idx_addr = next((i for i, h in enumerate(headers) if "адрес" in h or "address" in h), None)
    idx_phone = next((i for i, h in enumerate(headers) if "телефон" in h or "phone" in h), None)
    idx_site = next((i for i, h in enumerate(headers) if "сайт" in h or "site" in h or "web" in h), None)

    for row in ws.iter_rows(min_row=2, values_only=True):
        row_strs = [str(v or "").strip() for v in row]
        name = row_strs[idx_name] if idx_name < len(row_strs) else ""
        addr = row_strs[idx_addr] if (idx_addr is not None and idx_addr < len(row_strs)) else ""
        phone_raw = row_strs[idx_phone] if (idx_phone is not None and idx_phone < len(row_strs)) else ""
        site = row_strs[idx_site] if (idx_site is not None and idx_site < len(row_strs)) else ""

        if not name or not phone_raw:
            continue

        # Исключаем компании, у которых уже есть полноценный собственный сайт
        has_real_site = bool(site) and not any(
            s in site.lower() for s in ("vk.com", "vk.ru", "t.me", "telegram", "instagram", "ok.ru", "taplink", "wa.me", "whatsapp")
        )
        if has_real_site:
            continue

        phone = clean_phone(phone_raw.split(",")[0])
        if not phone or (name, phone) in seen:
            continue
        seen.add((name, phone))

        full_row_text = " ".join(row_strs)
        vk_match = re.search(r"https?://(?:m\.)?(?:vk\.com|vk\.ru)/[A-Za-z0-9_.-]+", full_row_text)
        tg_match = re.search(r"https?://(?:t\.me|telegram\.me)/[A-Za-z0-9_.-]+", full_row_text)

        vk_url = vk_match.group(0) if vk_match else ""
        tg_direct = tg_match.group(0) if tg_match else ""

        vk_valid = vk_url if check_url_alive(vk_url) else ""
        tg_direct_valid = tg_direct if check_url_alive(tg_direct) else ""

        mobile = is_mobile(phone)
        wa_link = "/".join(["https:/", "wa.me", phone]) if mobile else ""
        tg_phone_link = "/".join(["https:/", "t.me", f"+{phone}"]) if mobile else ""
        vk_search = "/".join(["https:/", "vk.com", "search?c%5Bq%5D="]) + urllib.parse.quote(f"{name} {city}".strip()) + "&c%5Bsection%5D=communities"

        if "Авто" in niche:
            offer = (
                f"Здравствуйте! Нашёл «{name}» ({city}) в 2ГИС. Обратил внимание, что у вас пока нет отдельного сайта "
                f"с онлайн-записью и калькулятором стоимости ТО/ремонта, из-за чего часть автовладельцев из поиска уходит к конкурентам. "
                f"Я разрабатываю сайты для автосервисов под рост заявок. Собрал для вас пример первого экрана — "
                f"могу прислать скриншот посмотреть? Это бесплатно и ни к чему не обязывает."
            )
        else:
            offer = (
                f"Здравствуйте! Нашёл «{name}» ({city}) в 2ГИС. Обратил внимание, что у вас пока нет отдельного современного сайта "
                f"с мобильной версией и быстрой квиз-записью на приём, из-за чего часть пациентов из поиска уходит в другие клиники. "
                f"Я разрабатываю сайты для стоматологий. Набросал пример первого экрана под вашу клинику — "
                f"могу прислать скриншот посмотреть? Это ни к чему не обязывает."
            )

        item = {
            "name": name, "addr": addr, "phone": f"+{phone}", "mobile": mobile, "niche": niche,
            "vk": vk_valid, "tg_direct": tg_direct_valid, "wa": wa_link, "tg_phone": tg_phone_link,
            "vk_search": vk_search, "city": city, "offer": offer
        }
        leads.append(item)
        ws_out.append([
            name, addr, f"+{phone}", "Мобильный" if mobile else "Городской", niche,
            vk_valid or "Не указан", tg_direct_valid or "Не указан", wa_link or "Городской номер",
            tg_phone_link or "Городской номер", vk_search, city, offer
        ])

wb_out.save("hot_leads.xlsx")

# Сортируем: первыми идут те, у кого есть подтверждённый ВК или прямой Telegram из 2ГИС
leads.sort(key=lambda x: (bool(x["vk"] or x["tg_direct"]), x["mobile"]), reverse=True)

cards = []
for i, r in enumerate(leads, 1):
    badges = []
    if r["vk"]:
        badges.append("<span style='background:#e7f1ff;color:#0077FF;padding:2px 8px;border-radius:4px;font-size:12px;'>✅ ВК подтверждён</span>")
    if r["tg_direct"]:
        badges.append("<span style='background:#e3f6fc;color:#0088cc;padding:2px 8px;border-radius:4px;font-size:12px;'>✅ TG канал/чат из 2ГИС</span>")
    if not r["mobile"]:
        badges.append("<span style='background:#fff3cd;color:#856404;padding:2px 8px;border-radius:4px;font-size:12px;'>☎️ Городской (писать в ВК)</span>")

    btns = []
    if r["vk"]:
        btns.append(f"<a href='{html.escape(r['vk'])}' target='_blank' style='background:#0077FF;color:#fff;padding:6px 12px;border-radius:6px;text-decoration:none;margin-right:6px;'>ВКонтакте</a>")
    if r["tg_direct"]:
        btns.append(f"<a href='{html.escape(r['tg_direct'])}' target='_blank' style='background:#0088cc;color:#fff;padding:6px 12px;border-radius:6px;text-decoration:none;margin-right:6px;'>Telegram (из 2ГИС)</a>")
    if r["wa"]:
        btns.append(f"<a href='{html.escape(r['wa'])}' target='_blank' style='background:#25D366;color:#fff;padding:6px 12px;border-radius:6px;text-decoration:none;margin-right:6px;'>WhatsApp</a>")
    if r["tg_phone"]:
        btns.append(f"<a href='{html.escape(r['tg_phone'])}' target='_blank' style='background:#229ED9;color:#fff;padding:6px 12px;border-radius:6px;text-decoration:none;margin-right:6px;'>TG по номеру</a>")
    btns.append(f"<a href='{html.escape(r['vk_search'])}' target='_blank' style='background:#6c757d;color:#fff;padding:6px 12px;border-radius:6px;text-decoration:none;margin-right:6px;'>Найти в ВК</a>")
    btns.append(f"<button onclick=\"navigator.clipboard.writeText(document.getElementById('t{i}').innerText);this.innerText='Скопировано!'\" style='padding:6px 12px;border-radius:6px;border:1px solid #ccc;cursor:pointer;'>Скопировать оффер</button>")

    cards.append(f"""
    <div style="border:1px solid #ddd;border-radius:10px;padding:14px;margin-bottom:12px;background:#fff;">
      <div style="font-weight:700;font-size:17px;">{i}. {html.escape(r['name'])} <span style="color:#666;font-size:13px;">({html.escape(r['city'])} · {html.escape(r['niche'])})</span> {' '.join(badges)}</div>
      <div style="color:#444;margin:6px 0;">📍 {html.escape(r['addr'])} | 📞 <b>{html.escape(r['phone'])}</b></div>
      <div style="margin:10px 0;line-height:2.2;">{''.join(btns)}</div>
      <pre id="t{i}" style="white-space:pre-wrap;background:#f7f7f7;padding:10px;border-radius:6px;font-family:inherit;margin:0;">{html.escape(r['offer'])}</pre>
    </div>""")

page = f"<!doctype html><html><head><meta charset='utf-8'><title>Лиды 2ГИС + ВК ({len(leads)})</title></head><body style='font-family:sans-serif;max-width:960px;margin:20px auto;background:#f0f2f5;'><h2>Горячие лиды без сайта (ВК + Мессенджеры): {len(leads)} шт.</h2><p style='color:#555;'>Сверху показаны компании с подтверждённым ВКонтакте и прямым Telegram из 2ГИС.</p>{''.join(cards)}</body></html>"
Path("leads.html").write_text(page, encoding="utf-8")

print(f"Готово! Обработано лидов: {len(leads)}")
print("С подтверждённым ВК:", sum(1 for x in leads if x["vk"]))
print("С прямым Telegram:", sum(1 for x in leads if x["tg_direct"]))
print("Яндекс Диск XLSX:", upload_file("hot_leads.xlsx", "BogaMaps/hot_leads.xlsx"))
print("Яндекс Диск HTML:", upload_file("leads.html", "BogaMaps/leads.html"))
