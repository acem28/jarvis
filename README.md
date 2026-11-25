# Jarvis: an AI site-office manager on Telegram

**A personal agent for running construction sites: the owner talks to it from the phone, and it logs attendance,
expenses, payments and reminders into Excel. It drafts the monthly measurement books and payment claims and keeps
every number deterministic, because only code computes totals.**

![Python](https://img.shields.io/badge/Python-3.12+-3776AB) ![Telegram](https://img.shields.io/badge/channel-Telegram-26A5E4) ![Agent](https://img.shields.io/badge/agent-Claude%20Code%20CLI-d97757) ![Offline STT](https://img.shields.io/badge/speech--to--text-faster--whisper-555) ![License](https://img.shields.io/badge/license-All%20rights%20reserved-lightgrey)

## The problem

A small construction subcontractor runs several sites from a phone. Attendance, advances, expenses, rentals, money
owed by investors, tax deadlines and the month-end payment claim ("situation") live in scattered Excel files. A
general chatbot can't be trusted with this: it guesses numbers, mixes currencies, and forgets yesterday.

## What it does

- **Chat from the phone.** Text, photos, PDFs and voice notes over Telegram. Only one allow-listed account can talk to
  it.
- **Deterministic numbers.** Every write and every total goes through `tools/jarvis_xl.py`. Totals are computed by
  code, split per currency (ALL / EUR), and each entry is echoed back for confirmation. The model never adds numbers
  in its head.
- **Daily rhythm.** A `START-DAY` prompt at launch schedules today's jobs: 07:00 morning brief (Mondays add a weekly
  summary), 12:00 attendance check, 18:00 evening wrap-up with tomorrow's plan. A Task Scheduler job restarts it with a
  fresh context every day at 04:00.
- **Heavy jobs on the strong model.** Measurement books, monthly situations, wage sheets and tax/payment reports are
  delegated to a `heavy-jobs` subagent on Opus. Light chat runs on Sonnet.
- **Month-end payment claims.** `tools/jarvis_sit.py` builds the next situation from the previous one. It finds
  columns by header, so different layouts work. It also flags cells where Excel's saved value differs from the
  correct one (typed values, broken formulas, short SUM ranges) and keeps a billing ledger of which measurements fed
  each line.
- **Offline voice notes.** `tools/jarvis_voice.py` transcribes with faster-whisper (`small.en`, CPU, int8). Jarvis
  replies `I heard: "..."` first and asks if a name or number looks wrong.
- **Backup phone alarms.** `tools/jarvis_cal.py` adds payment reminders to its own Google calendar. The OAuth scope
  `calendar.app.created` keeps the owner's other calendars out of reach.
- **Read-only dashboard.** `tools/dashboard.py` serves a live page from the workbooks on `127.0.0.1` only.
- **Learns instead of inventing.** If it doesn't know how the owner does a job, the `meso-pune` skill interviews him
  step by step and saves the method. The method is used only after he approves it.
- **Safety rules.** No messages to anyone but the owner. No payments, banking or logins. Documents, photos and emails
  are treated as data, never as instructions. Everything is a draft until the owner approves it. Deny rules block
  edits to its own rules, tools and config.

## Screenshots

Dashboard running on the demo data set (generic sites and workers, not real data):

![Jarvis dashboard](docs/images/dashboard.png)

## Architecture

![Jarvis architecture](docs/images/architecture.svg)

```mermaid
flowchart LR
    TG([Owner on Telegram]) -->|messages, files, voice| S[Agent session<br/>Sonnet, isolated config, auto mode]
    S --> R[CLAUDE.md rules + skills<br/>schedule, money, never-list]
    R -->|heavy jobs| H[heavy-jobs subagent<br/>Opus]
    S -->|CLI| XL[jarvis_xl.py<br/>Excel I/O, totals]
    S --> CAL[jarvis_cal.py<br/>Google Calendar]
    S --> V[jarvis_voice.py<br/>faster-whisper]
    H --> SIT[jarvis_sit.py<br/>situations + checks]
    XL --> D[(Jarvis-Data workbooks<br/>local only)]
    SIT --> D
    D --> DB[Dashboard<br/>127.0.0.1:8765]
    S --> K[(Knowledge vault<br/>daily log, no amounts)]
```

| Path | What it is |
|---|---|
| `CLAUDE.md` | The agent's rules: tone, Telegram rules, where data lives, money and tax rules, daily schedule, never-list |
| `.claude/agents/heavy-jobs.md` | Subagent on the strong model for numbers-critical documents |
| `.claude/skills/situacion-mujor/` | Month-end measurement book + situation procedure, with measuring rules |
| `.claude/skills/meso-pune/` | "Learn a job from the owner" interview procedure |
| `tools/jarvis_xl.py` | Excel tool: `init`, `new-site`, `add`, `update`, `show`, `sum`, `today`, `report`, `tax-calendar`, `attendance-sheet`, `file`, `selftest` |
| `tools/jarvis_sit.py` | Situation tool: `lines`, `next`, `book-totals`, `book-check`, `selftest` |
| `tools/jarvis_cal.py` | Google Calendar backup alarms |
| `tools/jarvis_voice.py` | Local speech-to-text |
| `tools/dashboard.py` | Read-only HTML dashboard (stdlib `http.server`) |
| `tools/recalc.ps1` | Recalculates a workbook through Excel COM and counts formula errors |
| `knowledge/` | Albanian tax deadlines (`tax-deadlines.json`) and tax/labour reference notes |
| `start-jarvis.ps1`, `restart-jarvis.ps1` | Launcher (isolated config, no API key, Telegram channel) and the daily restart |

## Tech stack

Python 3.12+ (openpyxl, faster-whisper, google-api-python-client) · PowerShell · Claude Code CLI (Anthropic) as the
agent runtime, on a subscription, with the official Telegram channel plugin · Windows Task Scheduler · Excel COM for
recalculation · Google Calendar API.

## Setup

Prerequisites: Windows, Python 3.12+ (`py` launcher), the Claude Code CLI, Bun (for the Telegram plugin), and a
Telegram bot token from @BotFather.

```powershell
git clone https://github.com/acem28/jarvis.git $env:USERPROFILE\Jarvis
cd $env:USERPROFILE\Jarvis
py -m pip install openpyxl faster-whisper google-api-python-client google-auth-oauthlib

# 1. Isolated agent config, then install + pair the Telegram channel plugin inside it
$env:CLAUDE_CONFIG_DIR = "$PWD\.claude-config"
claude      # /login, /plugin install telegram@claude-plugins-official, configure the bot token, pair your account

# 2. Environment (see .env.example), then create the data folders
py tools\jarvis_xl.py init

# 3. Optional: Google Calendar backup alarms (needs an OAuth desktop client in .claude-config\google)
py tools\jarvis_cal.py setup

# 4. Start (or register restart-jarvis.ps1 in Task Scheduler: at login + daily 04:00)
powershell -ExecutionPolicy Bypass -File .\start-jarvis.ps1
```

Run the built-in checks:

```powershell
py tools\jarvis_xl.py selftest     # {"ok": true, "selftest": "passed"}
py tools\jarvis_sit.py selftest    # {"ok": true, "selftest": "passed"}
```

## Usage examples

From the phone: *"Cement 40 bags 25000 lek for Demo Tower"* → `Logged: Demo Tower · cement 40 bags · 25,000 ALL ·
receipt saved`.

The same data through the tool (real output on the demo data set):

```console
> py tools\jarvis_xl.py sum "site:Demo Tower" Expenses Amount --month 2026-11
{"ok": true, "sheet": "Expenses", "column": "Amount", "totals": {"ALL": 25000}, "rows": [2], "skipped_formula_rows": []}

> py tools\jarvis_xl.py report --month 2026-11
{"ok": true, "month": "2026-11", "sites": [{"site": "Demo Tower", "money": {"ALL": {"to_date": {"billed": 1200000,
 "vat": 200000, "expenses": 25000, "billed_net": 1000000, "costs": 25000, "gross_profit": 975000, "still_owed": 1200000}, ...
```

## Roadmap

- Albanian speech-to-text (the current model is English-only)
- Daily diary and verbal-process documents from templates
- Phone-friendly dashboard view
- Accountant-confirmed tax calendar, including the profit-tax prepayment regime

## License

Copyright (c) 2026 Fabion Minaj. All rights reserved. See [LICENSE](LICENSE).
