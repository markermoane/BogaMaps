"""Юнит-тесты outreach_bot.py (unittest, SMTP и Groq замоканы).

Запуск:
    .venv\\Scripts\\python.exe -m unittest discover -s tests -p "test_outreach*.py" -v
"""

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import outreach_bot as ob  # noqa: E402

HOT_HEADERS = ["Название", "Адрес", "Телефон", "Тип номера", "Ниша", "ВКонтакте (валидный)",
               "Telegram (из 2ГИС)", "WhatsApp", "Telegram по номеру", "Поиск в ВК", "Город", "Готовый оффер"]
SRC_HEADERS = ["Наименование", "Адрес", "Город", "Телефон 1", "E-mail 1", "E-mail 2"]

GROQ_TEXT = ("Здравствуйте! Посмотрел группу «Demo Auto» во ВКонтакте — видно, что с ремонтом у вас всё серьёзно. "
             "Своего сайта у вас пока нет, а клиенты часто ищут автосервис именно через поиск. "
             "Я собрал пример первого экрана под вашу компанию. Прислать скриншот?")


def write_xlsx(path, headers, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def groq_response(text=GROQ_TEXT, status=200):
    resp = mock.Mock(status_code=status, text="")
    resp.json.return_value = {"choices": [{"message": {"content": text}}]}
    return resp


class BaseCase(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.db = self.tmp / "outreach.db"
        self.hot = self.tmp / "hot_leads.xlsx"
        write_xlsx(self.hot, HOT_HEADERS, [
            ["Demo Auto", "улица Пример, 1", "+79120000001", "Мобильный", "Автосервис",
             "https://vk.com/demo_auto", "Не указан", "https://wa.me/79120000001", "https://t.me/+79120000001",
             "", "Ижевск", "Базовый оффер Demo Auto"],
            ["City Motors", "улица Пример, 2", "+73412000002", "Городской", "Автосервис",
             "Не указан", "Не указан", "Городской номер", "Городской номер", "", "Ижевск", "Базовый оффер City Motors"],
            ["Demo Dental", "проспект Пример, 3", "+78432000003", "Городской", "Стоматология",
             "Не указан", "Не указан", "Городской номер", "Городской номер", "", "Казань", ""],
        ])
        write_xlsx(self.tmp / "izhevsk_avto.xlsx", SRC_HEADERS, [
            ["Demo Auto", "улица Пример, 1", "Ижевск", "89120000001", "demo-auto@example.com", None],
        ])
        write_xlsx(self.tmp / "kazan_stomat.xlsx", SRC_HEADERS, [
            ["Demo Dental", "другой адрес", "Казань", "88432000003", "не email", "demo-dental@example.com"],
        ])
        (self.tmp / "broken_empty.xlsx").write_bytes(b"")  # как izhevsk_avto_test2.xlsx (0 байт)

        self.env = mock.patch.dict(os.environ, {
            "GROQ_API_KEY": "test-key", "SMTP_USER": "bot@example.com", "SMTP_PASS": "test-app-password",
            "SMTP_HOST": "smtp.yandex.ru", "SMTP_PORT": "465",
        })
        self.env.start()
        # сеть в тестах запрещена: ВК по умолчанию «недоступен»
        self.net = mock.patch.object(ob.requests, "get", side_effect=ob.requests.Timeout())
        self.net.start()

    def tearDown(self):
        self.net.stop()
        self.env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def do_import(self):
        return ob.import_leads(hot_path=self.hot, source_dir=self.tmp, db_path=self.db)


class ImportTests(BaseCase):
    def test_import_and_email_enrichment(self):
        added, enriched = self.do_import()
        self.assertEqual(added, 3)
        self.assertEqual(enriched, 2)

        with ob.connect(self.db) as conn:
            rows = {r["name"]: dict(r) for r in conn.execute("SELECT * FROM leads")}
        prostor = rows["Demo Auto"]
        self.assertEqual(prostor["email"], "demo-auto@example.com")       # по name+address
        self.assertEqual(prostor["vk_url"], "https://vk.com/demo_auto")
        self.assertEqual(prostor["tg_url"], "https://t.me/+79120000001")   # фоллбэк «Telegram по номеру»
        self.assertEqual(prostor["status"], "new")
        self.assertEqual(rows["Demo Dental"]["email"], "demo-dental@example.com")       # по телефону, второй столбец email
        avtostar = rows["City Motors"]
        self.assertEqual((avtostar["email"], avtostar["vk_url"], avtostar["tg_url"], avtostar["wa_url"]),
                         ("", "", "", ""))                                   # «Не указан»/«Городской номер» -> пусто

    def test_reimport_no_duplicates(self):
        self.do_import()
        added, _ = self.do_import()
        self.assertEqual(added, 0)
        self.assertEqual(ob.get_stats(self.db)["total"], 3)

    def test_next_lead_priority(self):
        self.do_import()
        self.assertEqual(ob.next_lead(self.db)["name"], "Demo Auto")  # есть ВК/TG


class OfferTests(BaseCase):
    def test_groq_offer_uses_vk_info(self):
        lead = {"name": "Demo Auto", "city": "Ижевск", "niche": "Автосервис", "vk_url": "https://vk.com/demo_auto"}
        vk_page = mock.Mock(status_code=200, text=(
            '<html><title>Demo Auto | Автосервис</title>'
            '<meta property="og:description" content="Пример описания деятельности компании"></html>'))
        with mock.patch.object(ob.requests, "get", return_value=vk_page) as get, \
             mock.patch.object(ob.requests, "post", return_value=groq_response()) as post:
            text = ob.generate_offer(lead)
        self.assertEqual(text, GROQ_TEXT)
        get.assert_called_once()
        self.assertEqual(get.call_args.kwargs["timeout"], 5)
        payload = post.call_args.kwargs["json"]
        self.assertEqual(payload["model"], "llama-3.3-70b-versatile")
        self.assertIn("Пример описания деятельности компании", payload["messages"][1]["content"])

    def test_fallback_when_groq_down(self):
        lead = {"name": "City Motors", "city": "Ижевск", "niche": "Автосервис", "vk_url": "", "base_offer": "Базовый текст"}
        with mock.patch.object(ob.requests, "post", side_effect=ob.requests.ConnectionError("down")):
            self.assertEqual(ob.generate_offer(lead), "Базовый текст")
        with mock.patch.object(ob.requests, "post", return_value=groq_response(status=500)):
            self.assertEqual(ob.generate_offer(lead), "Базовый текст")

    def test_fallback_template_without_base_offer(self):
        lead = {"name": "Demo Dental", "city": "Казань", "niche": "Стоматология", "vk_url": ""}
        with mock.patch.dict(os.environ, {"GROQ_API_KEY": ""}):
            text = ob.generate_offer(lead)
        self.assertIn("«Demo Dental»", text)
        self.assertIn("скриншот", text)


class EmailTests(BaseCase):
    def test_send_email_ssl(self):
        with mock.patch.object(ob.smtplib, "SMTP_SSL") as smtp_cls:
            ob.send_email("client@example.com", "Тема", "Текст")
        smtp_cls.assert_called_once_with("smtp.yandex.ru", 465, timeout=30)
        smtp = smtp_cls.return_value.__enter__.return_value
        smtp.login.assert_called_once_with("bot@example.com", "test-app-password")
        msg = smtp.send_message.call_args.args[0]
        self.assertEqual(msg["To"], "client@example.com")
        self.assertEqual(msg["Subject"], "Тема")

    def test_blast_sends_and_updates_status(self):
        self.do_import()
        notes = []
        with mock.patch.object(ob.smtplib, "SMTP_SSL") as smtp_cls, \
             mock.patch.object(ob.requests, "get", side_effect=ob.requests.Timeout()), \
             mock.patch.object(ob.requests, "post", return_value=groq_response()):
            blaster = ob.EmailBlaster(notes.append, db_path=self.db, pause_range=(0, 0))
            blaster.run()
        smtp = smtp_cls.return_value.__enter__.return_value
        self.assertEqual(smtp.send_message.call_count, 2)
        self.assertEqual(ob.get_stats(self.db)["email_sent"], 2)
        self.assertEqual(ob.emails_sent_today(self.db), 2)
        self.assertEqual(len([n for n in notes if n.startswith("✉️")]), 2)  # отчёт после каждого письма
        self.assertTrue(notes[-1].startswith("🏁"))
        lead = ob.get_lead(1, self.db)
        self.assertEqual(lead["status"], "email_sent")
        self.assertEqual(lead["generated_offer"], GROQ_TEXT)

    def test_blast_respects_daily_limit(self):
        self.do_import()
        notes = []
        with mock.patch.object(ob.smtplib, "SMTP_SSL") as smtp_cls, \
             mock.patch.dict(os.environ, {"GROQ_API_KEY": ""}):
            ob.EmailBlaster(notes.append, db_path=self.db, pause_range=(0, 0), daily_limit=1).run()
            ob.EmailBlaster(notes.append, db_path=self.db, pause_range=(0, 0), daily_limit=1).run()
        self.assertEqual(smtp_cls.return_value.__enter__.return_value.send_message.call_count, 1)
        self.assertTrue(notes[-1].startswith("⛔"))
        self.assertEqual(ob.get_stats(self.db)["left_with_email"], 1)

    def test_refused_recipient_marked_skip(self):
        self.do_import()
        with mock.patch.object(ob.smtplib, "SMTP_SSL") as smtp_cls, \
             mock.patch.dict(os.environ, {"GROQ_API_KEY": ""}):
            smtp_cls.return_value.__enter__.return_value.send_message.side_effect = [
                ob.smtplib.SMTPRecipientsRefused({"x": (550, b"no")}), None]
            ob.EmailBlaster(lambda t: None, db_path=self.db, pause_range=(0, 0)).run()
        statuses = sorted(r for r in (ob.get_lead(i, self.db)["status"] for i in (1, 3)))
        self.assertEqual(statuses, ["email_sent", "skip"])


class BotTests(BaseCase):
    OWNER = 111

    def setUp(self):
        super().setUp()
        self.do_import()
        self.api = mock.Mock()
        self.backup = mock.Mock(return_value=True)
        self.bot = ob.OutreachBot(self.api, self.OWNER, db_path=self.db, backup=self.backup)
        self.groq = mock.patch.object(ob.requests, "post", return_value=groq_response())
        self.vk = mock.patch.object(ob.requests, "get", side_effect=ob.requests.Timeout())
        self.groq.start()
        self.vk.start()

    def tearDown(self):
        self.groq.stop()
        self.vk.stop()
        super().tearDown()

    def msg(self, text, user=OWNER):
        return {"message": {"from": {"id": user}, "chat": {"id": user}, "text": text}}

    def callback(self, data, user=OWNER):
        return {"callback_query": {"id": "cq1", "from": {"id": user}, "data": data,
                                   "message": {"chat": {"id": user}, "message_id": 5}}}

    def sent_texts(self):
        return [c.kwargs.get("text", "") for c in self.api.call.call_args_list if c.args[0] == "sendMessage"]

    def test_foreign_user_ignored(self):
        self.bot.handle_update(self.msg("/next", user=999))
        self.bot.handle_update(self.callback("sent:1", user=999))
        self.assertEqual(ob.get_lead(1, self.db)["status"], "new")
        self.assertEqual(self.sent_texts(), [])

    def test_next_card(self):
        self.bot.handle_update(self.msg("/next"))
        call = next(c for c in self.api.call.call_args_list if c.args[0] == "sendMessage")
        self.assertIn("<code>", call.kwargs["text"])
        self.assertIn("Demo Auto", call.kwargs["text"])
        rows = call.kwargs["reply_markup"]["inline_keyboard"]
        self.assertEqual([b["text"] for b in rows[0]], ["ВКонтакте", "Telegram", "WhatsApp"])
        self.assertTrue(rows[0][2]["url"].startswith("https://wa.me/79120000001?text="))
        self.assertEqual([b["callback_data"] for b in rows[1]], ["regen:1", "sent:1", "skip:1"])
        self.assertEqual(ob.get_lead(1, self.db)["generated_offer"], GROQ_TEXT)

    def test_status_callbacks(self):
        self.bot.handle_update(self.callback("sent:1"))
        self.assertEqual(ob.get_lead(1, self.db)["status"], "msg_sent")
        self.bot.handle_update(self.callback("skip:2"))
        self.assertEqual(ob.get_lead(2, self.db)["status"], "skip")
        self.assertEqual(ob.next_lead(self.db)["name"], "Demo Dental")

    def test_regen_edits_message(self):
        self.bot.handle_update(self.callback("regen:1"))
        edit = next(c for c in self.api.call.call_args_list if c.args[0] == "editMessageText")
        self.assertEqual(edit.kwargs["message_id"], 5)
        self.assertEqual(ob.get_lead(1, self.db)["status"], "new")

    def test_stats_with_backup(self):
        ob.set_status(1, "msg_sent", self.db)
        self.bot.handle_update(self.msg("/stats"))
        self.backup.assert_called_once()
        text = self.sent_texts()[-1]
        self.assertIn("Всего лидов: 3", text)
        self.assertIn("Отправлено в мессенджеры: 1", text)
        self.assertIn("Осталось: 2", text)

    def test_default_backup_calls_yadisk(self):
        bot = ob.OutreachBot(self.api, self.OWNER, db_path=self.db)
        fake = mock.Mock(upload_file=mock.Mock(return_value=True))
        with mock.patch.dict(sys.modules, {"yadisk_sync": fake}):
            self.assertTrue(bot.backup())
        fake.upload_file.assert_called_once_with(str(self.db), "BogaMaps/outreach.db")


if __name__ == "__main__":
    unittest.main()
