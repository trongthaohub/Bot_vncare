# AGENTS.md

## Project
- Async `python-telegram-bot` application for logging into VnCare HIS hospital systems and exporting patient lists to Excel. Keep code, comments, and user-facing text in Vietnamese.
- `bot.py` is the Telegram entrypoint and contains handlers, account parsing, filtering, export orchestration, and `main()`.
- `libs/login.py` owns VnCare authentication; `Controller/bvlaichau.py` is the controller imported by `bot.py`. `Controller/bvbinhthuan.py` is standalone and not wired in.
- `database/` creates/uses SQLite `database/bot.db` at import time. `libs/sel_dept.py` caches departments/rooms there.
- `hospitals.json` is the hospital catalog. `tinh_tp.json` and `libs/tinh_tp.py` drive the 63-province filter, including merged-province matching.
- `check_province.py` answers "tài khoản này thuộc tỉnh nào": logs in, samples patients (`--limit`, default 20), and reads the province from each `DIACHI` with the same `libs/tinh_tp` helpers the bot uses. `--province` adds a strict/merged comparison.

## Commands and configuration
- Install in the ignored virtual environment: `pip install -r requirements.txt`; run with `python bot.py`.
- Runtime configuration is `config.py`; the README and `.env.example` describe an older setup. Never print, replace, or commit the real `BOT_TOKEN` in `config.py`.
- There is no automated test/lint/formatter configuration. Minimum verification after Python edits: `python -m py_compile bot.py Controller/bvlaichau.py libs/tinh_tp.py`.
- `test/export_noi.py` is a manual live-backend script with hardcoded credentials; do not run it as a normal test.

## Behavior that is easy to break
- `login()` returns `error_kind` (`ok`, `auth`, `network`, or `unexpected`); use `is_retryable()` and do not treat network failures as bad credentials.
- Normal export input must include a VnCare URL per account (`url:user:pass`, `url user pass`, full `/vnpthis` URL, or `url|user|pass`). `normalize_vncare_url()` is the security gate and only permits `*.vncare.vn` hosts.
- The filter flow accepts `user:pass`, asks for province and count, samples up to five patients across candidate systems, and returns `url:user:pass`. Large scans show progress/ETA and can be stopped; keep `Application.builder().concurrent_updates(True)` so stop callbacks are processed.
- Province matching reads the province-level segment of `DIACHI`, never a substring: `province_in_address()` splits on commas and takes the last `Tỉnh/Thành phố` segment (a bare province name only counts as the final segment). Do not go back to `\bname\b` search — ward/district names like `Phường Bắc Kạn` inside a `Tỉnh Thái Nguyên` address would be read as the province. `TP.` counts as a province prefix only when it is the last segment (`TP.Bắc Kạn` is a city inside Thái Nguyên).
- `MERGED_INTO` is applied in both directions: `province_search_names()` widens an old province toward its new name, `merged_old_names()` widens a new province toward the old names it absorbed. That is why choosing `Thái Nguyên` matches the `Tỉnh Bắc Kạn` rows that were never migrated after 01/07/2025, and choosing `Bắc Kạn` returns those as `merged`, not `strict`. `test/kiem_tra_tinh.py` pins this with real addresses — run `python test/kiem_tra_tinh.py` (named without the `test_` prefix so the repo's `test_*.py` ignore rule does not swallow it).
- `get_patients_by_room()` fetches pages 2..N concurrently, then re-fetches only the pages that came back shorter than expected (`records` snapshot) or failed, because RestService paginates by offset and drifts while data changes. It never raises on a short count: it returns the rows it has plus `partial`/`partial_reason` (`user_stop`, `api_error`, `api_short`) and `missing`. `export_hospital_patients_excel()` therefore only fails when zero rows were collected, and forwards `partial_reason`, `expected_records`, `missing_records` so `bot.py` can caption a short file as incomplete instead of dumping the whole procedure. Do not restore the old "raise and discard everything" behaviour — a 124k/130k procedure used to produce no file at all.
- `EXPORT_PAGE_ROWS` is 20000 on purpose. On `bvvinhphuc` (130k rows) every page costs ~14-20s regardless of `rows`, because the server scans the whole result set per request: `rows=1000` → 131 pages and ~1.2k duplicate rows from offset drift; `rows=20000` → 7 pages with no duplicates. If a server caps rows per page lower than requested, the sweep extends `total_pages` to `ceil(records / observed_page_size)` so no block is left unfetched.
- Shortfalls within `max(10, records // 1000)` are treated as live-data churn, not as `api_short`, so a 1-row difference does not caption a 130k export as incomplete.
- The probe that picks which procedure to fetch must never read an empty page as "no data". `bvvinhphuc` returns `records=130.470` with an empty `rows` array on page 1 (seen at `rows=10` too), so `_probe_proc` retries 3 times and, if the page stays empty while `records > 0`, still returns the procedure as valid (`initial_res=None`) so the full sweep runs. When no procedure survives the probe at all, `export_hospital_patients_excel()` fetches `NGT.002` then `NGT.001.BVTM.01` in sequence and keeps the first that yields rows. Merged results are validated with `has_required_patient_fields()` on the first row, so a statistics procedure with a different schema cannot produce an empty-column workbook.
- `get_patients_by_room()` de-duplicates by `KHAMBENHID` only. `MABENHNHAN` repeats for returning patients, so keying on it would delete real visits.
- `httpx` calls intentionally use `trust_env=False` in the relevant clients; removing it can make local proxy/TLS settings break VnCare requests.
- Telegram messages must stay under 4096 characters; use `safe_edit_or_reply()` for long output. File export uploads use long timeouts and may be slow.

## Operations and repository hygiene
- Production is the `botvncare` systemd service on `/root/Bot_vncare`; use `systemctl stop/restart botvncare`, not `kill`, because restart-on-failure respawns it. Inspect app output in `/root/Bot_vncare/logs/bot.log`; `journalctl -u botvncare` mainly shows service lifecycle.
- Telegram `409 Conflict` means another poller is using the same token. `main()` also binds UDP `127.0.0.1:47615` as a single-instance guard.
- `logs/bot.log`, `database/bot.db`, and generated `__pycache__/` files may appear as noisy changes. Never use `git add -A`; stage only files intentionally changed.
