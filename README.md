# BogaMaps

[![CI](https://github.com/markermoane/BogaMaps/actions/workflows/ci.yml/badge.svg)](https://github.com/markermoane/BogaMaps/actions/workflows/ci.yml)

**BogaMaps** is a Python lead-research and outreach toolkit for local service businesses. It collects company listings from 2GIS, filters out businesses that do not have their own website, enriches the list with ready-to-use WhatsApp/Telegram links and a niche-specific opening message, renders a shareable HTML lead board, and lets a single owner process leads from a Telegram bot with optional AI-personalized offers, rate-limited SMTP email sending and private Yandex Disk backups.

The project was built for a web-development lead-generation workflow (for example, auto repair shops and dental clinics) and is published as a portfolio sample. No scraped contact data, lead databases, `.env` files or tokens are included in this repository.

> **Responsible use:** scraping and cold outreach are regulated by the terms of the source website and by anti-spam / personal-data laws. Use the toolkit only with data you are allowed to process, respect opt-outs, and do not send unsolicited bulk email.

## What is included

| Area | File(s) | What it does |
| --- | --- | --- |
| 2GIS collection | `parser_2gis/`, `parser-2gis.py` | Vendored [parser-2gis](https://github.com/interlark/parser-2gis) 1.2.1 engine that drives Google Chrome via CDP (`pychrome`) and exports listings to XLSX, CSV or JSON |
| Lead pipeline | `collect_leads.py` | Runs the parser for configured city/niche queries, keeps only companies without a real website, normalizes phones to `+7XXXXXXXXXX`, adds WhatsApp/Telegram links and a niche first message, writes `hot_leads.xlsx` |
| Lead board | `make_html.py` | Reads raw 2GIS exports, checks which VK/Telegram links are alive, builds `hot_leads.xlsx` and a self-contained `leads.html` board with link buttons and copy-offer buttons |
| Outreach bot | `outreach_bot.py` | Owner-only Telegram bot (long polling) that imports `hot_leads.xlsx` into SQLite, enriches missing emails from raw exports, serves the next lead, generates a personal offer via Groq (with template fallback), tracks statuses, and runs email sending with a pause and daily cap |
| Backups | `yadisk_sync.py` | Private Yandex Disk REST uploads; refuses `.env`, `.git`, `.venv` and similar reserved paths and never publishes public links |
| Demo landings | `demo_avto.html`, `demo_stomat.html` | Two standalone interactive landing-page prototypes (auto service and dental clinic) with a price/quiz widget; the submit button only shows a demo `alert` and sends nothing |

### How the outreach workflow fits together

```text
2GIS search pages
      |  parser_2gis (Google Chrome)
      v
raw *.xlsx exports  -->  collect_leads.py  -->  hot_leads.xlsx  -->  yadisk_sync.py
      |                        |                      |
      +-------------->  make_html.py  -->  leads.html
                             |                      v
                             +------------>  outreach_bot.py (SQLite outreach.db)
                                                    |
                          +-------------------------+--------------------------+
                          v                         v                          v
                 manual messenger card       Groq offer generation     SMTP email queue
                 (VK / Telegram / WhatsApp)  (template fallback)       (180-300 s pause, <=20/day)
```
## Screenshots

Demo landing prototypes (captured from the tracked HTML files with demo placeholders, no real company data):

| Auto service demo | Dental clinic demo |
| --- | --- |
| ![Auto service landing demo](docs/screenshots/demo-auto.png) | ![Dental clinic landing demo](docs/screenshots/demo-dental.png) |

Open `demo_avto.html` or `demo_stomat.html` in a browser to try the interactive calculator. Both pages accept `?name=...&addr=...&city=...&phone=...` query parameters to preview a branded version.

## Tech stack

- **Language:** Python 3.10+ (CI runs on Python 3.11)
- **Collection:** vendored `parser-2gis` 1.2.1 (LGPL-3.0) built on Google Chrome / `pychrome`, `pydantic` 1.x, `requests`, `xlsxwriter`
- **Data processing:** `openpyxl` for XLSX reading/writing, `sqlite3` for the lead state database
- **Bot:** Telegram Bot API over HTTPS long polling, inline callbacks, HTML cards
- **AI offer generation:** Groq Chat Completions API (`llama-3.3-70b-versatile`), optional, with a deterministic template fallback
- **Email:** Python `smtplib` / `email.message` (SSL on port 465 or STARTTLS on other ports)
- **Storage and backup:** SQLite (`outreach.db`) and optional Yandex Disk REST API
- **Tests:** `unittest` with mocked HTTP/SMTP/Groq calls and temporary databases

## Project structure

```text
BogaMaps/
|-- parser_2gis/              vendored parser-2gis 1.2.1 package and data (LGPL-3.0)
|-- parser-2gis.py            CLI entry point for the vendored parser
|-- collect_leads.py          parse queries -> filter/enrich -> hot_leads.xlsx
|-- make_html.py              raw exports -> validated hot_leads.xlsx + leads.html
|-- outreach_bot.py           Telegram bot, SQLite state, Groq offers, SMTP sender
|-- yadisk_sync.py            private Yandex Disk backup helper
|-- demo_avto.html            interactive auto-service landing prototype
|-- demo_stomat.html          interactive dental-clinic landing prototype
|-- tests/
|   |-- test_outreach_bot.py  offline unit tests for the bot, import and email flow
|   `-- test_parser.py        upstream live parser check (needs Chrome + network)
|-- docs/screenshots/         README screenshots of the demo landings
|-- scripts/                  upstream helper scripts to refresh 2GIS city/rubric lists
|-- .github/workflows/ci.yml  offline CI: compile check + unit tests
|-- .env.example              environment template (placeholders only)
|-- LICENSE                   GNU LGPL v3 (from parser-2gis)
`-- setup.py                  packaging metadata for the vendored parser package
```

## Getting started

Requirements: Python 3.10+, pip, Google Chrome (for live 2GIS parsing). The outreach bot and demo pages do not need Chrome.

```powershell
git clone https://github.com/markermoane/BogaMaps.git
cd BogaMaps
python -m venv .venv
.\.venv\Scripts\Activate.ps1      # Linux/macOS: source .venv/bin/activate
python -m pip install --upgrade pip
pip install -e . openpyxl
Copy-Item .env.example .env       # Linux/macOS: cp .env.example .env
```

Edit `.env` locally. The file is git-ignored; never commit real tokens.

### 1. Collect and filter leads

Adjust `CITIES_QUERIES` in `collect_leads.py` if you need other cities/queries, then run:

```powershell
python collect_leads.py
```

The script launches `parser-2gis.py` for each query (up to 50 records per query by default), reads the resulting XLSX files, keeps companies without a website (VK/Telegram/Taplink/OK profiles are treated as "no own website"), normalizes phones, builds WhatsApp and Telegram links, and writes `hot_leads.xlsx`. If `YADISK_TOKEN` is set, the result is also uploaded to Yandex Disk.

### 2. Build the lead board

```powershell
python make_html.py
```

This produces `hot_leads.xlsx` (validated VK/Telegram links, ready offers) and `leads.html`. Open `leads.html` in a browser to work through the cards.

### 3. Run the outreach bot

```powershell
python outreach_bot.py
```

On startup the bot initializes `outreach.db`, imports `hot_leads.xlsx` (re-imports do not duplicate leads) and starts polling Telegram. Only user IDs listed in `ALLOWED_USER_ID` are served.

| Command | Purpose |
| --- | --- |
| `/next` | Show the next `new` lead, prioritized by confirmed VK/Telegram, then mobile number |
| `/email_blast` | Start the background email queue (requires SMTP settings) |
| `/stop_blast` | Stop after the current email |
| `/stats` | Show lead status counts and upload `outreach.db` to Yandex Disk |
| `/import` | Re-read `hot_leads.xlsx` and enrich missing emails from raw exports |

Inline buttons on each lead card: **Rewrite** (new Groq offer), **Sent in DM** (marks `msg_sent`), **Skip** (marks `skip`). Messenger delivery is intentionally manual: the bot prepares the text and link buttons, and the owner presses send. Only email sending is automated, with a random 180-300 second pause between messages and a hard limit of 20 emails per calendar day.
### Run tests

```powershell
python -m unittest discover -s tests -p "test_outreach*.py" -v
```

16 offline tests cover import/enrichment, duplicate suppression, lead priority, Groq/VK offer generation with fallbacks, SMTP TLS/limits/refusals, owner-only access, callbacks and backup hooks. `tests/test_parser.py` is the upstream live integration test: it needs Google Chrome and internet access to 2GIS and is intentionally excluded from CI.

## Configuration

All variables are read from the local `.env` or the process environment.

| Variable | Required | Description |
| --- | --- | --- |
| `OUTREACH_BOT_TOKEN` | yes, for the bot | Telegram bot token from @BotFather |
| `ALLOWED_USER_ID` | yes, for the bot | Numeric Telegram user ID(s) allowed to control the bot; comma-separated |
| `GROQ_API_KEY` | no | Groq API key for personalized offers; without it the template offer is used |
| `SMTP_HOST` | no | SMTP server host; set explicitly in `.env` |
| `SMTP_PORT` | no | SMTP port, default `465` (SSL); other ports use STARTTLS |
| `SMTP_USER` | for email blast | Sender mailbox / SMTP login |
| `SMTP_PASS` | for email blast | Mailbox app password (not the main account password) |
| `SMTP_FROM_NAME` | no | Display name in the `From` header |
| `YADISK_TOKEN` | no | Yandex Disk OAuth token for private backups and result uploads |
| `YADISK_FOLDER` | no | Root backup folder on Yandex Disk, default `/BogaMapsBackups` |

The bot token is stored in memory and used only for Telegram API calls. The SMTP password and Yandex token are only read from the environment.

## Data and privacy notes

- Raw 2GIS exports (`*.xlsx`), `hot_leads.xlsx`, `leads.html` and `outreach.db` contain business contact data and are excluded by `.gitignore`. This repository intentionally ships none of them.
- Unit tests use synthetic demo companies (`Demo Auto`, `City Motors`, `Demo Dental`), reserved `example.com` email addresses and fake phone numbers in the `+7 900 000-00-xx` range.
- `yadisk_sync.py` refuses to upload paths containing `.env`, `.git`, `.venv` and similar service names, and uploads files without creating public sharing links.
- The demo landings are static prototypes: the form buttons call `alert()` and do not transmit or store any data.
- The bot never sends messages to leads automatically through Telegram/WhatsApp/VK; it only opens/prepares links for the owner.

## CI

`.github/workflows/ci.yml` runs on pushes and pull requests: installs the package with `openpyxl`, byte-compiles the pipeline modules, and runs the offline `test_outreach_bot.py` suite. No secrets, network access to 2GIS, or live Telegram/Groq/SMTP services are required.

## Licensing and attribution

- `parser_2gis/`, `parser-2gis.py`, `setup.py` and the helper scripts in `scripts/` come from [interlark/parser-2gis](https://github.com/interlark/parser-2gis) and are distributed under the **GNU Lesser General Public License v3.0** - see `LICENSE`.
- The BogaMaps-specific automation (`collect_leads.py`, `make_html.py`, `outreach_bot.py`, `yadisk_sync.py`), tests and demo HTML pages do not declare a separate license in this repository.
- `parser-2gis` parses a third-party website; respect 2GIS terms of service and applicable law when using it.