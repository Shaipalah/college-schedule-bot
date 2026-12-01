# AGENTS.md — college-schedule-bot

- **Purpose:** Monitor main `.xls` schedule and `.pdf` substitution files on `rgkript.ru` for group `ТЭТ-22` with Telegram alerts.
- **Stack:** Python 3.12 (`requests`, `beautifulsoup4`, `xlrd`, `pandas`, `pdfplumber`), scheduled in GitHub Actions.
- **Entrypoint:** `main.py` — scrapes `https://rgkript.ru/raspisanie-zanyatiy/`, compares SHA-256 hashes, sends Telegram updates.
- **Output:** Latest `.xls` and `.pdf` hashes and metadata persisted and committed to `schedule_state.json`.
- **Dependencies & CI:** Secrets `TELEGRAM_TOKEN`, `TELEGRAM_CHAT_ID`; `4x` HTTP retries (`backoff_factor=2`, timeout `(20, 45)`s); cron `.github/workflows/check.yml` (`15 11,15 * * 0-5`, `30 4 * * 1-6` UTC).

## Recent Changes
- 2026-11-30 (`461da08`): Configured 3 daily schedule checks (`15 11,15 * * 0-5` and `30 4 * * 1-6` UTC).
- 2026-11-27 (`ed28b51`): Added HTTP retries and timeout handling for `rgkript.ru`.
- 2026-11-27 (`fa947e6`): Updated tracked file state in `schedule_state.json`.
- 2026-11-27 (`2e43659`): Initial commit — base RGKRIPT schedule and substitution monitor.
