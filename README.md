**ASRI Duplicate Detection — Code Analysis**

Overview
- **Purpose:** Analyze and detect duplicate ServiceNow tickets created by the AUTO process, optionally close AUTO tickets, export Excel reports, and store results in an Oracle database.
- **Primary script:** [asri_duplicateclose.py](asri_duplicateclose.py)

How It Works
- **Active Tickets Analysis (`detect_duplicate`)**: Fetches AUTO tasks and all active tasks/incidents for the configured assignment group(s); 
extracts order identifiers from item variables and text; 
builds indices and finds duplicates by matching order IDs; 
applies decision logic to close or keep AUTO tickets; 
exports `auto_task_duplicates.xlsx`; 
inserts detail and summary records into DB with `RUN_TYPE='ACTIVE_DETECTION'`.
- **Closed Tickets Analysis (`analyze_closed_duplicates`)**: Fetches AUTO tasks closed in May 2026 (hard-coded); selects those likely closed as duplicates; searches closed and active tasks/incidents for matching order IDs; exports `auto_closed_duplicates_may2026.xlsx`; inserts results with `RUN_TYPE='CLOSED_ANALYSIS'`.

- **Closed Tickets Analysis (`analyze_closed_duplicates`)**: Analyzes closed tickets for May 2026.
	- Generates Excel report (`auto_closed_duplicates_may2026.xlsx`).
	- Inserts analysis rows into the database with `RUN_TYPE='CLOSED_ANALYSIS'`.
	- Database tracking: creates/updates the `DUPLICATE_DETECT_CLOSE` and `DUPLICATE_DETECT_SUMMARY` tables for audit and reporting.
- **Database Tracking:** Creates (if missing) two Oracle tables: `DUPLICATE_DETECT_CLOSE` (detail) and `DUPLICATE_DETECT_SUMMARY` (daily summary). Insertion truncates long text to fit Oracle VARCHAR2 limits.

Key Components
- **ServiceNow access:** Uses basic auth via `requests.Session()` with `USER` and `PWD` values in script.
- **Order extraction:** Keyword matching and regex patterns (`ORDER_PATTERNS`) plus scanning `sc_item_option_mtom` and `sc_item_option` for request variables.
- **Duplicate decision rules:** If any USER ticket exists for an order, close AUTO tickets; if only AUTO tickets exist, close all but keep the first (script uses `tasks_to_keep_open` to preserve one AUTO).
- **Outputs:** Excel files (via `pandas` + `openpyxl`) and database rows.

Notable Issues & Risks
- **Hard-coded dates:** Closed-ticket queries are fixed to May 2026. This limits reuse and requires editing the code to analyze other months.
- **Credentials in code:** ServiceNow `USER`/`PWD` are hard-coded. This is a security risk.
- **Mixed prints and logging:** Uses both `print()` and `logging` inconsistently; prefer central logging with verbosity levels.
- **Decision logic subtlety:** `analyze_duplicates_for_closing()` returns a boolean but the final decision also depends on `tasks_to_keep_open`; this coupling is fragile and easy to misinterpret.
- **Network resilience:** No retries/backoff for API calls; could fail under transient network issues or ServiceNow throttling.
- **SQL and schema assumptions:** Oracle identity syntax and VARCHAR2 sizes assume a compatible DB version and sizing; large exports may need batching.

Recommendations (priority order)
- **Parameterize date ranges:** Replace hard-coded May 2026 helpers with generic `fetch_closed_tasks(session, group_ids, start_date, end_date, opened_by=None)` and make `analyze_closed_duplicates(start_date, end_date)` accept params or CLI args.
- **Move secrets to config or env:** Put ServiceNow credentials into `db_config.ini` or environment variables; ideally use API tokens instead of basic auth.
- **Clarify decision logic:** Return explicit actions (e.g., `CLOSE`, `KEEP`, `NONE`) from the duplicate-analysis function to remove cross-function coupling.
- **Add HTTP retries:** Mount a `requests.adapters.Retry` adapter on `session` to handle transient failures and rate limits.
- **Improve logging:** Use structured logging, include request identifiers/status, and remove most `print()` calls in favor of `logging.info/debug/error`.
- **Make patterns configurable:** Allow `ORDER_PATTERNS` and `ORDER_LABEL_KEYWORDS` to be loaded from config to adapt to additional order formats.

Quick Run & Requirements
- **Python:** 3.8+ recommended.
- **Libraries:** `pandas`, `openpyxl`, `requests`, `cx_Oracle` (plus `configparser` which is stdlib).
- **Install:**

```bash
pip install pandas openpyxl requests cx_Oracle
```

- **Config:** Provide an `db_config.ini` containing Oracle credentials. Move ServiceNow `USER` and `PWD` into a separate config or environment variables before running.



