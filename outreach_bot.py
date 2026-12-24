"""
outreach_bot.py — мультиканальная отправка персональных КП по базе 2ГИС.

Каналы:
  * Email — автоматическая фоновая отправка по SMTP (пауза 180–300 с, максимум 20 писем в сутки).
  * Telegram / WhatsApp / ВКонтакте — интерактивная карточка в управляющем боте:
    готовый текст в <code> (копируется в 1 тап) + кнопки перехода в чат. Никаких userbot-рассылок.

База статусов: outreach.db (SQLite), бэкап на Яндекс Диск по /stats.

Запуск:
    python outreach_bot.py
"""

from __future__ import annotations

import html
import logging
import os
import random
import re
import smtplib
import sqlite3
import threading
import time
import urllib.parse
from contextlib import contextmanager
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr
from pathlib import Path
from typing import Callable, Iterator

import requests

BASE_DIR = Path(__file__).resolve().parent
ENV_FILES = (BASE_DIR / ".env",)
DB_PATH = BASE_DIR / "outreach.db"
HOT_LEADS_PATH = BASE_DIR / "hot_leads.xlsx"

GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"
GROQ_MODEL = "llama-3.3-70b-versatile"

EMAIL_DAILY_LIMIT = 20
EMAIL_PAUSE_RANGE = (180, 300)

STATUSES = ("new", "email_sent", "msg_sent", "replied", "skip")
EMPTY_MARKERS = {"", "не указан", "городской номер", "none", "nan", "-", "—"}
EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

logger = logging.getLogger("outreach_bot")


# ───────────────────────────── env ─────────────────────────────

def load_env(paths=ENV_FILES) -> None:
    """Подгружает локальный .env. Реальные переменные окружения не перезаписываются."""
    for path in paths:
        path = Path(path)
        if not path.exists():
            continue
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


# ───────────────────────────── helpers ─────────────────────────────

def clean(value) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_MARKERS else text


def norm_key(*parts: str) -> str:
    text = " ".join(p or "" for p in parts).lower().replace("ё", "е")
    return re.sub(r"[^0-9a-zа-я]", "", text)


def phone_digits(phone: str) -> str:
    """'8 (900) 000-00-01 (доб. 1)' / '+7 900 000-00-02' -> '79000000001'."""
    first = re.split(r"[,;(]", phone or "")[0]
    digits = re.sub(r"\D", "", first)
    if len(digits) == 11 and digits[0] == "8":
        digits = "7" + digits[1:]
    if len(digits) == 10:
        digits = "7" + digits
    return digits


def is_mobile(phone: str) -> bool:
    digits = phone_digits(phone)
    return len(digits) == 11 and digits.startswith("79")


def first_valid_email(*values) -> str:
    for value in values:
        for chunk in re.split(r"[,;\s]+", clean(value)):
            if EMAIL_RE.match(chunk):
                return chunk.lower()
    return ""


def now_str() -> str:
    return datetime.now().isoformat(timespec="seconds")


# ───────────────────────────── database ─────────────────────────────

SCHEMA = """
CREATE TABLE IF NOT EXISTS leads (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    name            TEXT NOT NULL,
    city            TEXT DEFAULT '',
    niche           TEXT DEFAULT '',
    address         TEXT DEFAULT '',
    phone           TEXT DEFAULT '',
    email           TEXT DEFAULT '',
    vk_url          TEXT DEFAULT '',
    tg_url          TEXT DEFAULT '',
    wa_url          TEXT DEFAULT '',
    status          TEXT DEFAULT 'new',
    generated_offer TEXT DEFAULT '',
    base_offer      TEXT DEFAULT '',
    updated_at      TEXT DEFAULT '',
    UNIQUE(name, city, address)
);
CREATE TABLE IF NOT EXISTS email_log (
    id       INTEGER PRIMARY KEY AUTOINCREMENT,
    lead_id  INTEGER,
    email    TEXT,
    sent_at  TEXT
);
"""


@contextmanager
def connect(db_path=None) -> Iterator[sqlite3.Connection]:
    """Соединение на одну операцию: commit при успехе, rollback при ошибке, всегда close (потокобезопасно)."""
    conn = sqlite3.connect(str(db_path or DB_PATH), timeout=30)
    conn.row_factory = sqlite3.Row
    try:
        with conn:
            yield conn
    finally:
        conn.close()


def init_db(db_path=None) -> None:
    with connect(db_path) as conn:
        conn.executescript(SCHEMA)


def get_lead(lead_id: int, db_path=None) -> dict | None:
    with connect(db_path) as conn:
        row = conn.execute("SELECT * FROM leads WHERE id = ?", (lead_id,)).fetchone()
    return dict(row) if row else None


def set_status(lead_id: int, status: str, db_path=None) -> None:
    if status not in STATUSES:
        raise ValueError(f"Unknown status: {status}")
    with connect(db_path) as conn:
        conn.execute("UPDATE leads SET status = ?, updated_at = ? WHERE id = ?", (status, now_str(), lead_id))


def save_offer(lead_id: int, offer: str, db_path=None) -> None:
    with connect(db_path) as conn:
        conn.execute("UPDATE leads SET generated_offer = ?, updated_at = ? WHERE id = ?", (offer, now_str(), lead_id))


PRIORITY_SQL = """
    CASE WHEN vk_url != '' OR tg_url != '' THEN 0
         WHEN wa_url != '' OR phone LIKE '+79%' OR phone LIKE '79%' OR phone LIKE '89%' THEN 1
         ELSE 2 END
"""


def next_lead(db_path=None) -> dict | None:
    """Следующий лид для мессенджеров: status=new, приоритет — ВК/TG, затем мобильный."""
    with connect(db_path) as conn:
        row = conn.execute(
            f"SELECT * FROM leads WHERE status = 'new' ORDER BY {PRIORITY_SQL}, id LIMIT 1"
        ).fetchone()
    return dict(row) if row else None


def next_email_lead(db_path=None) -> dict | None:
    with connect(db_path) as conn:
        row = conn.execute(
            "SELECT * FROM leads WHERE status = 'new' AND email != '' ORDER BY id LIMIT 1"
        ).fetchone()
    return dict(row) if row else None


def emails_sent_today(db_path=None) -> int:
    today = datetime.now().strftime("%Y-%m-%d")
    with connect(db_path) as conn:
        return conn.execute("SELECT COUNT(*) FROM email_log WHERE sent_at LIKE ?", (f"{today}%",)).fetchone()[0]


def log_email(lead_id: int, email: str, db_path=None) -> None:
    with connect(db_path) as conn:
        conn.execute("INSERT INTO email_log (lead_id, email, sent_at) VALUES (?, ?, ?)", (lead_id, email, now_str()))


def get_stats(db_path=None) -> dict:
    with connect(db_path) as conn:
        counts = dict(conn.execute("SELECT status, COUNT(*) FROM leads GROUP BY status").fetchall())
        total = conn.execute("SELECT COUNT(*) FROM leads").fetchone()[0]
        with_email = conn.execute("SELECT COUNT(*) FROM leads WHERE status='new' AND email != ''").fetchone()[0]
    return {
        "total": total,
        "email_sent": counts.get("email_sent", 0),
        "msg_sent": counts.get("msg_sent", 0),
        "replied": counts.get("replied", 0),
        "skip": counts.get("skip", 0),
        "left": counts.get("new", 0),
        "left_with_email": with_email,
        "emails_today": emails_sent_today(db_path),
    }


# ───────────────────────────── import ─────────────────────────────

def read_sheet(path: Path) -> list[dict]:
    """Читает первый лист xlsx как список словарей по заголовкам. Битые/пустые файлы -> []."""
    try:
        import openpyxl

        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        logger.warning("Не удалось открыть %s: %s", path.name, exc)
        return []
    try:
        rows = wb.worksheets[0].iter_rows(values_only=True)
        headers = None
        result = []
        for row in rows:
            if headers is None:
                if row and any(row):
                    headers = [clean(h) or f"col_{i}" for i, h in enumerate(row)]
                continue
            if not row or not any(row):
                continue
            result.append({h: row[i] if i < len(row) else None for i, h in enumerate(headers)})
        return result
    finally:
        wb.close()


def build_email_index(source_dir: Path, exclude: Path | None = None) -> dict[str, str]:
    """Индекс email из исходных выгрузок 2ГИС: ключи name+address, name+city, phone."""
    index: dict[str, str] = {}
    for path in sorted(Path(source_dir).glob("*.xlsx")):
        if exclude and path.resolve() == Path(exclude).resolve():
            continue
        if path.name.startswith("~$"):
            continue
        for row in read_sheet(path):
            email = first_valid_email(*(v for k, v in row.items() if k.lower().startswith("e-mail")))
            if not email:
                continue
            name = clean(row.get("Наименование"))
            if not name:
                continue
            keys = [
                "na:" + norm_key(name, clean(row.get("Адрес"))),
                "nc:" + norm_key(name, clean(row.get("Город"))),
            ]
            for k, v in row.items():
                if k.startswith("Телефон"):
                    digits = phone_digits(clean(v))
                    if len(digits) == 11:
                        keys.append("ph:" + digits)
            for key in keys:
                index.setdefault(key, email)
    return index


def lead_from_hot_row(row: dict) -> dict:
    phone = clean(row.get("Телефон"))
    tg = clean(row.get("Telegram (из 2ГИС)"))
    if not tg.startswith("http"):
        tg_by_phone = clean(row.get("Telegram по номеру"))
        tg = tg_by_phone if tg_by_phone.startswith("http") else ""
    vk = clean(row.get("ВКонтакте (валидный)"))
    wa = clean(row.get("WhatsApp"))
    return {
        "name": clean(row.get("Название")),
        "city": clean(row.get("Город")),
        "niche": clean(row.get("Ниша")),
        "address": clean(row.get("Адрес")),
        "phone": phone,
        "vk_url": vk if vk.startswith("http") else "",
        "tg_url": tg,
        "wa_url": wa if wa.startswith("http") else "",
        "base_offer": clean(row.get("Готовый оффер")),
        "email": first_valid_email(row.get("Email"), row.get("E-mail")),
    }


def import_leads(hot_path=None, source_dir=None, db_path=None) -> tuple[int, int]:
    """Импорт hot_leads.xlsx + обогащение email из исходников 2ГИС. Повторный запуск не плодит дубли.
    Возвращает (добавлено новых, дополнено email)."""
    hot_path = Path(hot_path or HOT_LEADS_PATH)
    source_dir = Path(source_dir or hot_path.parent)
    init_db(db_path)
    index = build_email_index(source_dir, exclude=hot_path)
    added = enriched = 0
    with connect(db_path) as conn:
        for row in read_sheet(hot_path):
            lead = lead_from_hot_row(row)
            if not lead["name"]:
                continue
            if not lead["email"]:
                for key in (
                    "na:" + norm_key(lead["name"], lead["address"]),
                    "ph:" + phone_digits(lead["phone"]),
                    "nc:" + norm_key(lead["name"], lead["city"]),
                ):
                    if key in index:
                        lead["email"] = index[key]
                        break
            cur = conn.execute(
                """INSERT OR IGNORE INTO leads
                   (name, city, niche, address, phone, email, vk_url, tg_url, wa_url, base_offer, status, updated_at)
                   VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'new', ?)""",
                (lead["name"], lead["city"], lead["niche"], lead["address"], lead["phone"], lead["email"],
                 lead["vk_url"], lead["tg_url"], lead["wa_url"], lead["base_offer"], now_str()),
            )
            if cur.rowcount:
                added += 1
                enriched += bool(lead["email"])
            elif lead["email"]:
                cur = conn.execute(
                    "UPDATE leads SET email = ?, updated_at = ? WHERE name = ? AND city = ? AND address = ? AND email = ''",
                    (lead["email"], now_str(), lead["name"], lead["city"], lead["address"]),
                )
                enriched += cur.rowcount
    return added, enriched


# ───────────────────────────── offer generation ─────────────────────────────

SYSTEM_PROMPT = (
    "Ты пишешь первое короткое сообщение владельцу малого бизнеса от частного веб-разработчика. "
    "Пиши как живой человек: просто, по делу, на «вы». Строго 3–4 предложения. "
    "Запрещено: канцелярит, штампы ИИ («в современном мире», «надеюсь, это сообщение», «уникальное решение», "
    "«выведем на новый уровень»), эмодзи, восклицательные знаки подряд, подпись, плейсхолдеры в квадратных скобках, цены. "
    "Начни с «Здравствуйте». Упомяни название компании. Суть: у компании нет своего сайта, "
    "предложи бесплатно прислать скриншот первого экрана сайта, собранного под их компанию. "
    "Закончи лёгким вопросом. Верни только текст сообщения без кавычек."
)


def fetch_vk_info(url: str) -> str:
    """Лёгкий GET страницы ВК: заголовок + описание группы. Любая ошибка -> ''."""
    if not url:
        return ""
    try:
        resp = requests.get(url, timeout=5, headers={"User-Agent": "Mozilla/5.0"})
        if resp.status_code != 200:
            return ""
        page = resp.text[:200_000]
    except Exception:
        return ""
    parts = []
    title = re.search(r"<title[^>]*>(.*?)</title>", page, re.S | re.I)
    if title:
        parts.append(title.group(1))
    for prop in ("og:description", "description"):
        meta = re.search(
            rf'<meta[^>]+(?:property|name)=["\']{prop}["\'][^>]+content=["\']([^"\']*)', page, re.I
        )
        if meta:
            parts.append(meta.group(1))
            break
    text = html.unescape(" — ".join(p.strip() for p in parts if p.strip()))
    return re.sub(r"\s+", " ", text)[:400]


def base_offer_text(lead: dict) -> str:
    if lead.get("base_offer"):
        return lead["base_offer"]
    return (
        f"Здравствуйте! Нашёл «{lead.get('name', '')}» ({lead.get('city', '')}) в 2ГИС и заметил, "
        f"что у вас пока нет своего сайта. Я делаю сайты для малого бизнеса и собрал пример первого экрана "
        f"под вашу компанию. Могу бесплатно прислать скриншот, посмотрите?"
    )


def groq_chat(messages: list[dict], temperature: float = 0.8) -> str | None:
    api_key = env("GROQ_API_KEY")
    if not api_key:
        return None
    try:
        resp = requests.post(
            GROQ_URL,
            headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
            json={"model": GROQ_MODEL, "messages": messages, "temperature": temperature, "max_tokens": 400},
            timeout=30,
        )
        if resp.status_code != 200:
            logger.warning("Groq HTTP %s: %s", resp.status_code, resp.text[:300])
            return None
        return resp.json()["choices"][0]["message"]["content"]
    except Exception as exc:
        logger.warning("Groq недоступен: %s", exc)
        return None


def _sanitize(text: str) -> str:
    text = (text or "").strip().strip('"«»“”').strip()
    text = re.sub(r"\[[^\]]{0,40}\]", "", text)
    return re.sub(r"[ \t]+", " ", text).strip()


def generate_offer(lead: dict, channel: str = "msg") -> str:
    """Персональный текст через Groq; при недоступности — базовый текст."""
    vk_info = fetch_vk_info(lead.get("vk_url", ""))
    facts = [
        f"Компания: {lead.get('name', '')}",
        f"Город: {lead.get('city', '')}",
        f"Ниша: {lead.get('niche', '')}",
    ]
    if vk_info:
        facts.append(f"Из их группы ВКонтакте: {vk_info}")
    facts.append("Канал: email (можно чуть официальнее)" if channel == "email" else "Канал: личное сообщение в мессенджере")
    text = groq_chat([
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": "\n".join(facts)},
    ])
    text = _sanitize(text or "")
    if len(text) < 60 or len(text) > 1200:
        return base_offer_text(lead)
    return text


# ───────────────────────────── email ─────────────────────────────

def email_subject(lead: dict) -> str:
    return f"Пример сайта для «{lead.get('name', '')}»"


def email_body(offer: str) -> str:
    return offer + "\n\nЕсли тема неактуальна — просто ответьте «нет», больше писать не буду."


def send_email(to_addr: str, subject: str, body: str) -> None:
    host = env("SMTP_HOST", "smtp.yandex.ru") or "smtp.yandex.ru"
    port = int(env("SMTP_PORT", "465") or 465)
    user, password = env("SMTP_USER"), env("SMTP_PASS")
    if not user or not password:
        raise RuntimeError("SMTP_USER / SMTP_PASS не заданы в .env")

    msg = EmailMessage()
    msg["From"] = formataddr((env("SMTP_FROM_NAME"), user)) if env("SMTP_FROM_NAME") else user
    msg["To"] = to_addr
    msg["Subject"] = subject
    msg.set_content(body)

    if port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=30) as smtp:
            smtp.login(user, password)
            smtp.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=30) as smtp:
            smtp.starttls()
            smtp.login(user, password)
            smtp.send_message(msg)


class EmailBlaster(threading.Thread):
    """Фоновая безопасная рассылка: пауза между письмами, суточный лимит, отчёт после каждого письма."""

    def __init__(self, notify: Callable[[str], None], db_path=None,
                 pause_range=EMAIL_PAUSE_RANGE, daily_limit=EMAIL_DAILY_LIMIT):
        super().__init__(daemon=True, name="email-blaster")
        self.notify = notify
        self.db_path = db_path
        self.pause_range = pause_range
        self.daily_limit = daily_limit
        self.stop_event = threading.Event()
        self.sent = 0

    def stop(self) -> None:
        self.stop_event.set()

    def run(self) -> None:
        try:
            self._loop()
        except Exception as exc:
            logger.exception("Email blast crashed")
            self.notify(f"❌ Рассылка остановлена из-за ошибки: {html.escape(str(exc))}")

    def _loop(self) -> None:
        while not self.stop_event.is_set():
            used = emails_sent_today(self.db_path)
            if used >= self.daily_limit:
                self.notify(f"⛔ Суточный лимит {self.daily_limit} писем исчерпан. Продолжите завтра: /email_blast")
                return
            lead = next_email_lead(self.db_path)
            if not lead:
                self.notify(f"🏁 Email-рассылка завершена. Отправлено за запуск: {self.sent}.")
                return

            offer = generate_offer(lead, channel="email")
            try:
                send_email(lead["email"], email_subject(lead), email_body(offer))
            except (smtplib.SMTPRecipientsRefused, smtplib.SMTPSenderRefused) as exc:
                set_status(lead["id"], "skip", self.db_path)
                self.notify(f"⚠️ {html.escape(lead['name'])}: адрес отклонён ({html.escape(str(exc)[:150])}), лид пропущен.")
                continue
            except smtplib.SMTPAuthenticationError:
                self.notify("❌ SMTP: ошибка авторизации. Проверьте SMTP_USER / SMTP_PASS (пароль приложения).")
                return
            except Exception as exc:
                self.notify(f"❌ SMTP ошибка на {html.escape(lead['email'])}: {html.escape(str(exc)[:200])}. Рассылка остановлена.")
                return

            save_offer(lead["id"], offer, self.db_path)
            set_status(lead["id"], "email_sent", self.db_path)
            log_email(lead["id"], lead["email"], self.db_path)
            self.sent += 1
            used += 1

            pause = random.randint(*self.pause_range) if self.pause_range[1] > 0 else 0
            self.notify(
                f"✉️ {used}/{self.daily_limit} · <b>{html.escape(lead['name'])}</b> ({html.escape(lead['city'])}) "
                f"→ {html.escape(lead['email'])}\nСледующее письмо через {pause} с."
            )
            if self.stop_event.wait(pause):
                break
        self.notify(f"⏹ Рассылка остановлена. Отправлено за запуск: {self.sent}.")


# ───────────────────────────── Telegram ─────────────────────────────

class TelegramAPI:
    def __init__(self, token: str):
        self.base = f"https://api.telegram.org/bot{token}/"

    def call(self, method: str, _http_timeout: int = 40, **params):
        resp = requests.post(self.base + method, json=params, timeout=_http_timeout)
        data = resp.json()
        if not data.get("ok"):
            logger.warning("Telegram %s error: %s", method, data)
        return data.get("result")


def wa_link(lead: dict, text: str) -> str:
    url = lead.get("wa_url", "")
    if not url:
        return ""
    sep = "&" if "?" in url else "?"
    return f"{url}{sep}text={urllib.parse.quote(text)}"


def build_card(lead: dict, offer: str, left: int) -> tuple[str, dict]:
    lines = [
        f"<b>{html.escape(lead['name'])}</b> · {html.escape(lead['city'])} · {html.escape(lead['niche'])}",
    ]
    if lead.get("address"):
        lines.append(f"📍 {html.escape(lead['address'])}")
    if lead.get("phone"):
        lines.append(f"📞 {html.escape(lead['phone'])}")
    if lead.get("email"):
        lines.append(f"✉️ {html.escape(lead['email'])}")
    lines.append(f"В очереди: {left}")
    lines.append("")
    lines.append(f"<code>{html.escape(offer)}</code>")

    links = []
    if lead.get("vk_url"):
        links.append({"text": "ВКонтакте", "url": lead["vk_url"]})
    if lead.get("tg_url"):
        links.append({"text": "Telegram", "url": lead["tg_url"]})
    if lead.get("wa_url"):
        links.append({"text": "WhatsApp", "url": wa_link(lead, offer)})
    actions = [
        {"text": "🔄 Переписать", "callback_data": f"regen:{lead['id']}"},
        {"text": "✅ Отправлено в ЛС", "callback_data": f"sent:{lead['id']}"},
        {"text": "⏭ Пропустить", "callback_data": f"skip:{lead['id']}"},
    ]
    keyboard = [links] if links else []
    keyboard.append(actions)
    return "\n".join(lines), {"inline_keyboard": keyboard}


HELP_TEXT = (
    "<b>Outreach-бот</b>\n"
    "/next — следующий лид для ЛС (ВК / Telegram / WhatsApp)\n"
    "/email_blast — фоновая email-рассылка (3–5 мин пауза, ≤20/сутки)\n"
    "/stop_blast — остановить email-рассылку\n"
    "/stats — сводка + бэкап outreach.db на Яндекс Диск\n"
    "/import — перечитать hot_leads.xlsx и дотянуть email"
)


class OutreachBot:
    def __init__(self, api, allowed_user_id: int | set[int], db_path=None, backup: Callable[[], bool] | None = None):
        self.api = api
        self.allowed_user_id = {allowed_user_id} if isinstance(allowed_user_id, int) else set(allowed_user_id)
        self.db_path = db_path
        self.backup = backup or self._yadisk_backup
        self.blaster: EmailBlaster | None = None

    def _yadisk_backup(self) -> bool:
        from yadisk_sync import upload_file

        return upload_file(str(self.db_path or DB_PATH), "BogaMaps/outreach.db")

    def send(self, chat_id, text: str, markup: dict | None = None):
        params = {"chat_id": chat_id, "text": text, "parse_mode": "HTML", "disable_web_page_preview": True}
        if markup:
            params["reply_markup"] = markup
        return self.api.call("sendMessage", **params)

    # --- updates ---

    def handle_update(self, update: dict) -> None:
        if "message" in update:
            msg = update["message"]
            if msg.get("from", {}).get("id") not in self.allowed_user_id:
                return
            self.handle_command(msg["chat"]["id"], (msg.get("text") or "").strip())
        elif "callback_query" in update:
            cq = update["callback_query"]
            if cq.get("from", {}).get("id") not in self.allowed_user_id:
                self.api.call("answerCallbackQuery", callback_query_id=cq["id"], text="Нет доступа")
                return
            self.handle_callback(cq)

    def handle_command(self, chat_id, text: str) -> None:
        cmd = text.split()[0].split("@")[0].lower() if text else ""
        if cmd == "/next":
            self.show_next(chat_id)
        elif cmd == "/email_blast":
            self.start_blast(chat_id)
        elif cmd == "/stop_blast":
            if self.blaster and self.blaster.is_alive():
                self.blaster.stop()
                self.send(chat_id, "Останавливаю рассылку после текущего письма…")
            else:
                self.send(chat_id, "Рассылка не запущена.")
        elif cmd == "/stats":
            self.show_stats(chat_id)
        elif cmd == "/import":
            added, enriched = import_leads(db_path=self.db_path)
            self.send(chat_id, f"Импорт: новых лидов {added}, дополнено email {enriched}.")
        else:
            self.send(chat_id, HELP_TEXT)

    def show_next(self, chat_id) -> None:
        lead = next_lead(self.db_path)
        if not lead:
            self.send(chat_id, "🎉 Лидов со статусом new больше нет.")
            return
        offer = lead.get("generated_offer") or generate_offer(lead)
        if not lead.get("generated_offer"):
            save_offer(lead["id"], offer, self.db_path)
        text, markup = build_card(lead, offer, get_stats(self.db_path)["left"])
        self.send(chat_id, text, markup)

    def handle_callback(self, cq: dict) -> None:
        action, _, raw_id = (cq.get("data") or "").partition(":")
        chat_id = cq["message"]["chat"]["id"]
        message_id = cq["message"]["message_id"]
        lead = get_lead(int(raw_id), self.db_path) if raw_id.isdigit() else None
        if not lead:
            self.api.call("answerCallbackQuery", callback_query_id=cq["id"], text="Лид не найден")
            return

        if action == "regen":
            self.api.call("answerCallbackQuery", callback_query_id=cq["id"], text="Переписываю…")
            offer = generate_offer(lead)
            save_offer(lead["id"], offer, self.db_path)
            text, markup = build_card(lead, offer, get_stats(self.db_path)["left"])
            self.api.call("editMessageText", chat_id=chat_id, message_id=message_id, text=text,
                          parse_mode="HTML", reply_markup=markup, disable_web_page_preview=True)
            return

        status = {"sent": "msg_sent", "skip": "skip"}.get(action)
        if not status:
            self.api.call("answerCallbackQuery", callback_query_id=cq["id"], text="Неизвестное действие")
            return
        set_status(lead["id"], status, self.db_path)
        label = "✅ Отправлено" if status == "msg_sent" else "⏭ Пропущено"
        self.api.call("answerCallbackQuery", callback_query_id=cq["id"], text=label)
        self.api.call("editMessageReplyMarkup", chat_id=chat_id, message_id=message_id,
                      reply_markup={"inline_keyboard": [[{"text": f"{label}: {lead['name']}", "callback_data": "noop:0"}]]})
        self.show_next(chat_id)

    def start_blast(self, chat_id) -> None:
        if self.blaster and self.blaster.is_alive():
            self.send(chat_id, "Рассылка уже идёт. /stop_blast — остановить.")
            return
        if not env("SMTP_USER") or not env("SMTP_PASS"):
            self.send(chat_id, "❌ Не заданы SMTP_USER / SMTP_PASS в .env.")
            return
        stats = get_stats(self.db_path)
        left_today = max(0, EMAIL_DAILY_LIMIT - stats["emails_today"])
        self.send(chat_id, f"🚀 Старт email-рассылки. В очереди с email: {stats['left_with_email']}, "
                           f"сегодня можно ещё {left_today} из {EMAIL_DAILY_LIMIT}.")
        self.blaster = EmailBlaster(lambda t: self.send(chat_id, t), db_path=self.db_path)
        self.blaster.start()

    def show_stats(self, chat_id) -> None:
        s = get_stats(self.db_path)
        ok = False
        try:
            ok = self.backup()
        except Exception as exc:
            logger.warning("Backup failed: %s", exc)
        blast = "идёт" if self.blaster and self.blaster.is_alive() else "не запущена"
        self.send(chat_id, (
            f"<b>Статистика</b>\n"
            f"Всего лидов: {s['total']}\n"
            f"Отправлено на Email: {s['email_sent']} (сегодня {s['emails_today']}/{EMAIL_DAILY_LIMIT})\n"
            f"Отправлено в мессенджеры: {s['msg_sent']}\n"
            f"Ответили: {s['replied']} · Пропущено: {s['skip']}\n"
            f"Осталось: {s['left']} (из них с email: {s['left_with_email']})\n"
            f"Email-рассылка: {blast}\n"
            f"Бэкап на Яндекс Диск: {'✅' if ok else '❌ (проверьте YADISK_TOKEN)'}"
        ))

    # --- polling ---

    def run_forever(self) -> None:
        offset = None
        logger.info("Бот запущен, long-polling…")
        while True:
            try:
                params = {"timeout": 30, "allowed_updates": ["message", "callback_query"]}
                if offset is not None:
                    params["offset"] = offset
                updates = self.api.call("getUpdates", _http_timeout=40, **params) or []
                for update in updates:
                    offset = update["update_id"] + 1
                    try:
                        self.handle_update(update)
                    except Exception:
                        logger.exception("Ошибка обработки апдейта")
            except requests.RequestException as exc:
                logger.warning("Сеть: %s — повтор через 5 с", exc)
                time.sleep(5)


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    load_env()
    token = env("OUTREACH_BOT_TOKEN")
    allowed = env("ALLOWED_USER_ID")
    allowed_ids = {int(x.strip()) for x in allowed.split(",") if x.strip().isdigit()}
    if not token or not allowed_ids:
        raise SystemExit("Задайте OUTREACH_BOT_TOKEN и ALLOWED_USER_ID (число) в .env")

    added, enriched = import_leads()
    logger.info("Импорт: новых %s, с email %s", added, enriched)

    bot = OutreachBot(TelegramAPI(token), allowed_ids)
    bot.run_forever()


if __name__ == "__main__":
    main()
