# AGENTS.md — college-schedule-bot

- **Purpose:** Monitor main `.xls` schedule and `.pdf` substitution files on `rgkript.ru` for group `ТЭТ-22` with Telegram alerts.
- **Stack:** Python 3.12 (`playwright` headless Chromium, `requests`, `beautifulsoup4`, `xlrd`, `pandas`, `pdfplumber`), runs in GitHub Actions.
- **Entrypoint:** `main.py` — loads JS-rendered `https://rgkript.ru/raspisanie-zanyatiy/` via Playwright, downloads `.xls`/`.pdf` in the same browser context, compares SHA-256 hashes, sends Telegram updates.
- **Output:** Latest `.xls`/`.pdf` hashes persisted to `schedule_state.json`; structured weekly schedule, teacher-to-subject mappings, and daily replacements exported to `schedule_data.json` for `college-homework-bot`.
- **Dependencies & CI:** Secrets `TELEGRAM_TOKEN`, `TELEGRAM_CHAT_ID`; Playwright retries (`3x`, 45s timeout) for `rgkript.ru` + `4x` HTTP retries for Telegram API; `.github/workflows/check.yml` (`workflow_dispatch`, external `cron-job.org`) installs Chromium.

## Recent Changes
- 2026-12-07: Export structured schedule, teacher-to-subject mappings (`Преподаватели` sheet), and per-date replacement records (including `б/з` cancellations) to `schedule_data.json`.
- 2026-12-04: Migrated `rgkript.ru` page fetch and `.xls`/`.pdf` downloads to Playwright headless Chromium (`context.request.get`) and added Chromium install step to CI.
- 2026-11-30 (`461da08`): Configured 3 daily schedule checks (`15 11,15 * * 0-5` and `30 4 * * 1-6` UTC).
- 2026-11-27 (`ed28b51`): Added HTTP retries and timeout handling for `rgkript.ru`.
- 2026-11-27 (`fa947e6`): Updated tracked file state in `schedule_state.json`.
