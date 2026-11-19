# YCONN Cockpit – Technical Documentation

**As of:** 2026-11-19 · **Audience:** developers taking over or continuing to build on this project
**Project folder:** `C:\WF\sap-robots` (Windows machine, CATENSYS Germany GmbH)

This document is a snapshot of the *actual* current system, not of the original project idea. It does not replace the outdated `README.md`/`START_HIER.txt` in the project folder, but supplements them with the current state — the system has grown from the original skeleton idea (4 SAP robots: AP/AR/GL/AA) into a full finance/controlling platform with more than 30 functional modules.

---

## 1. System Overview

YCONN is an in-house automation and reporting platform built on top of SAP ECC/S4-HANA for the finance/controlling processes of the CATENSYS group (multiple company codes/entities worldwide, including Germany 0435, USA 0440, India 0439/0449, Korea, Slovakia, China). Among other things, it covers: US customs/HTS reporting (CBP Form 7501), IFRS16 leasing, warranty provisions, fixed-asset accounting/depreciation, intercompany reconciliation, personnel/payroll calculation, travel expenses, dunning (Customer Overdue), interest postings, F110 payment runs, and more.

It runs **locally on a single Windows machine** (no cloud hosting), consisting of three independent processes plus a SAP connection:

```
┌─────────────────────┐   HTTP (fetch)    ┌───────────────────────────┐
│  Cockpit (Browser)  │ ─────────────────►│  Orchestrator (FastAPI)   │
│  static HTML/JS     │ ◄─────────────────│  Port 8000, SQLite DBs    │
│  cockpit/*.html     │   JSON             │  orchestrator/main.py     │
└─────────────────────┘                    └─────────────┬─────────────┘
                                                            │ RFC (pyrfc) /
                                                            │ SAP GUI Scripting
                                                            ▼
                                              ┌───────────────────────────┐
                                              │  Worker / Bridge           │
                                              │  worker/bridge.py          │
                                              │  worker/handlers.py        │
                                              └─────────────┬─────────────┘
                                                            │ RFC/BAPI
                                                            ▼
                                              ┌───────────────────────────┐
                                              │   SAP ECC / S/4HANA        │
                                              │   SEP (Prod) / SEQ (QAS)   │
                                              └───────────────────────────┘
```

Important for understanding the system: the **Orchestrator** and **Worker/Bridge** are two separate Python processes with separate `.venv`s, separate `.env` files, and separate restart mechanisms. Only the worker process has `pyrfc` installed and is allowed to talk to SAP directly; the Orchestrator serves the Cockpit and most functional modules directly from its own SQLite databases, but also calls out via its own RFC connection functions for SAP access (not via the worker) — see Section 4.

---

## 2. Directory Structure (excerpt, live-relevant)

```
C:\WF\sap-robots\
├── orchestrator\              FastAPI backend (port 8000)
│   ├── main.py                 Main app, ~725 KB, 382 endpoints (see Section 3)
│   ├── us_tariff_extractor.py  US customs/HTS module: PDF extraction, Report-Gesamt, master data
│   ├── orchestrator.db         Main SQLite DB, ~820 MB, WAL mode
│   ├── us_tariff.db            Separate SQLite DB for the US Tariff module only
│   ├── ic_pricing.db           Intercompany pricing module
│   ├── requirements.txt
│   ├── .env / .env.dev / .env.test / .env.prod
│   └── main.py.bak-G###-*      Backups taken before every code change (see Section 8)
├── worker\                     SAP bridge (separate process, only runs on a machine with SAP GUI/RFC SDK)
│   ├── bridge.py                Polling/execution loop
│   ├── handlers.py              ~514 KB, all concrete SAP RFC/BAPI handlers
│   ├── sap_secrets.py, crypto.py  Encryption of SAP credentials
│   ├── requirements.txt
│   └── .env / .env.dev / .env.test / .env.prod
├── cockpit\                    Static frontend – plain HTML/CSS/vanilla JS, no build step
│   ├── startseite.html          Entry point / module overview ("Startseite" = home page)
│   ├── <module>.html            One HTML file per functional module (see Section 5)
│   ├── i18n.js, i18n-1.js        Internationalization (very large, >200 KB each)
│   └── <file>.html.bak-G###-*   Backups, same pattern as the backend
├── docs\                       (this document)
├── 0439-India\, esra\, server-setup\, invoices\, pdf_archive\, backups\, data\
├── *.bat                       Start/stop/deploy scripts (see Section 7)
└── fix_*.py, migrate_*.py, insert_*.py   Historical one-off data-correction scripts –
                                            NOT part of the running application, kept only for
                                            traceability of past manual corrections.
```

**Note:** The project root also contains `main.py`, `orchestrator_main.py`, `orchestrator_main_patched.py` — these are **old snapshot copies, not the live application**. The live application is exclusively `orchestrator\main.py` (`Orchestrator starten.bat` does `cd orchestrator` and starts `uvicorn main:app` there). If in doubt, check `Orchestrator starten.bat` / `SERVER - Neustart und Verifikation.bat` — they show the actual startup path.

---

## 3. Orchestrator (`orchestrator/main.py`)

- FastAPI app, started with: `uvicorn main:app --host 0.0.0.0 --port 8000`
- API documentation (Swagger/OpenAPI) is **live and always up to date** at `https://localhost:8000/docs` — that is the most reliable source for the exact endpoint catalogue, not this document.
- Persistence: SQLAlchemy (per `requirements.txt`) + several separate SQLite files (see Section 6).
- Scheduling: `apscheduler` for time-triggered runs.
- 382 endpoints, grouped via FastAPI `tags`. Distribution (number of endpoints per module tag, as of this documentation):

| Tag | Endpoints | Functional area |
|---|---|---|
| U.S. Tariff | 66 | CBP Form 7501, HTS codes, Report-Gesamt, Sales/Purchasing-Data import |
| LE-Package | 34 | Logistics Execution package |
| Reporting | 26 | general reports |
| Rückstellung | 24 | provision postings |
| Reisekosten | 22 | travel expense accounting |
| IFRS16 | 22 | IFRS 16 lease accounting |
| Gewaehrleistung | 17 | warranty provision (IFRS, customer, sales, R&D) |
| 3W-Engine | 13 | internal "3W" database control center |
| SFTP | 10 | SFTP sync |
| Fixed-Assets | 10 | fixed asset accounting |
| Budget | 9 | budget/sales planning |
| AI-Offline | 8 | local AI functions (RAG, `ai_rag.py`) |
| India Export | 7 | India export invoices |
| Sales | 6 | sales reports |
| Monatsabschluss | 6 | month-end close checklist |
| E-Mail | 6 | email sending/processing |
| Decision-Engine | 6 | rule engine/decision logic |
| AfA-Lauf | 6 | depreciation run |
| Versionierung | 5 | module version status/backup overview |
| USt-Firmenwagen | 5 | VAT on company cars |
| Personal-RST | 5 | personnel provision calculation |
| Knowledge-Universe | 5 | internal knowledge/documentation module |
| Management Invoice | 4 | internal management invoices |
| KI-Konfiguration | 4 | AI configuration |
| DB-Konfiguration | 4 | database configuration |
| Backup | 3 | backup control |
| System / Protokoll / PayRoll / Global / Bridge-Proxy | 2 each / 1 | cross-cutting functions |

> This table is a **structural overview**, not a substitute for an API reference. For concrete request/response schemas, always open `/docs` on the running Orchestrator.

---

## 4. Worker / Bridge (`worker/`)

The worker is a **separate process** that — unlike the original README concept of "one worker per robot on a separate VM" — in practice runs as a single central bridge holding direct RFC connections to SAP.

- `bridge.py` (~56 KB): main loop/execution logic.
- `handlers.py` (~514 KB, 85 top-level functions): contains all concrete SAP handlers (RFC_READ_TABLE calls, BAPIs, GUI-scripting routines) for every functional module.
- **Two different RFC connection functions** — a central, non-obvious architectural detail:
  - `_rfc_connection_service_account()` (line ~842): uses the service user `RFC_COFACE`. Limited permissions — works for CO-PA/CE1 read access, but **not** for tables that require `S_TABU_DIS` (e.g. VBRK/VBRP reads for SD billing documents).
  - `_rfc_connection_with_auth()` (line ~761): uses a named user with broader permissions, needed for the cases above.
  - `_rfc_connection()` (line ~80): an older/general connection function, still used in parts of the code.
  - **Rule of thumb when extending the code:** if a new RFC_READ_TABLE call fails with a "missing authorization" error or similar, first check which of the three connection functions is being used, and switch to `_rfc_connection_with_auth()` if needed.
- `_rfc_read(conn, table, fields, options, maxrows, rowskips)` (line ~4677): thin wrapper around `RFC_READ_TABLE`. `maxrows=0` means, per SAP convention, **unlimited** (no row cap) — important, because the naive reflex of "raise the cap" silently truncates data for large result sets (e.g. >5000 invoices for one company code) if `maxrows` is set too low.
- `_rfc_read_all(conn, table, fields, options, page_size, max_total)` (line ~4692): paginated reading via `ROWSKIPS` as an alternative to `maxrows=0`, currently only used in a few places.
- SAP environments: `SAP_ASHOST` in `.env` controls whether the system talks to SEQ (QAS, `172.28.189.11`) or SEP (production, `172.28.189.8`). Switch with `python env_switch.py dev|test|prod` (copies the matching `.env.<env>` to `.env` for **both** processes, Orchestrator and worker).
- Secrets (`SAP_PASSWORD`, `ANTHROPIC_API_KEY`, etc.) are, in practice, stored **in plain text** in the `.env` files on the machine — the README explicitly warns against this and recommends a vault, but this has not yet been implemented (as of this documentation). If security is a priority for further development, start here.

---

## 5. Cockpit (`cockpit/`)

Purely static HTML/CSS/vanilla JS, **no build step, no framework, no `package.json`**. Every page is a self-contained `.html` file that talks directly to the Orchestrator (`https://localhost:8000/...`) via `fetch()`. Entry point: `startseite.html` ("home page").

Module overview (link target → purpose, taken from `startseite.html`):

| File | Module |
|---|---|
| `cockpit.html` / `cockpit-v2.html` | AR/AP postings (two version states, v2 is the current one) |
| `us-tariff.html` + `us-tariff-report-gesamt.html`, `us-tariff-details-*.html`, `us-tariff-verrechnung.html` | US customs/HTS module (Tariff database, CBP Form 7501) |
| `rechnung.html` | Invoice creation |
| `ar-invoice.html` | Internal AR invoices (company code 0440) |
| `mgmt-invoice.html` | Internal incoming invoices (management invoice) |
| `payroll.html` / `payroll-1.html` | Payroll postings |
| `personal-kalkulation.html`, `personal-resturlaub.html`, `personal-stammdaten.html`, `personal-ueberstunden.html` | Personnel calculation/provisions (remaining vacation, overtime, master data) |
| `rueckstellung.html` | Provision postings |
| `afa.html` | Depreciation run |
| `fixed-assets.html` | Fixed asset accounting |
| `ifrs16.html` | IFRS 16 leasing |
| `gewaehrleistung.html` + `gewaehrleistung-ifrs.html`, `-kunde.html`, `-rd.html`, `-sales.html` | Warranty provision |
| `reisekosten.html` | Travel expenses |
| `customer-overdue.html` | Dunning / AR overdue |
| `ap_aging.html` | AP aging (vendor due dates) |
| `india-export.html` | India export invoice |
| `sales.html` | Sales report |
| `budget.html` | Sales planning (calls into `sales-planning.html` logic) |
| `monatsabschluss.html` | Month-end close checklist |
| `le-package.html` | Logistics Execution package |
| `ic-pricing.html` | Intercompany pricing (`orchestrator/ic_pricing.py`) |
| `zinsen.html` | Interest postings |
| `kundenstamm.html` | Customer master data / payment terms |
| `lieferanten.html` | Vendor master data |
| `stammdaten.html` | SAP master data (general) |
| `db-kontrollzentrum.html` / `db-admin.html` / `db-config.html` | "3W" database control center / details / configuration |
| `verbindungen.html` | SAP connection editor |
| `server-info.html` | Network access |
| `sftp-sync.html` | SFTP sync |
| `cockpit-bridge.html` | Bridge status/control |
| `backup.html` / `versions.html` | Backup control / module versions |
| `benutzer.html` | User management |
| `regeln.html` | App rules (decision engine) |
| `voice.html` / `brain.html` | Voice assistant "Esra" / "Digital Brain" (AI functions) |
| `login.html`, `auth.js` | Login |
| `einstellungen.html` | General settings |

Shared JS files: `i18n.js`/`i18n-1.js` (internationalization, very large), `cockpit-bar.js` (shared navigation bar), `auth.js`, `env-banner.js`, `bukrs.js`, `booking-history.js`, `sv-faktor.js`, `bonus-daten.js`.

**Export pattern (for new Excel exports):** client-side with SheetJS (`xlsx.full.min.js` from cdnjs), see e.g. `exportReportGesamtExcel()` in `us-tariff-report-gesamt.html` or `exportStammdatenHtsusExcel()` in `us-tariff.html`: fetch data from the existing GET endpoint via `fetch()`, build an array-of-arrays, `XLSX.utils.aoa_to_sheet()` → `XLSX.writeFile()`. No dedicated backend endpoint needed.

---

## 6. Data Storage

Several **separate SQLite files**, no single unified schema:

| File | Location | Contents |
|---|---|---|
| `orchestrator.db` | `orchestrator/` | Main DB, ~820 MB, WAL mode (`-wal`/`-shm` files present — **live, high write load**). Contains the original robot/task/run tables plus functional tables added over time for most modules. |
| `us_tariff.db` | `orchestrator/` | Dedicated DB for the US Tariff module only: `entries`, `entry_lines`, `sales_data`, `purchasing_data`, `goods_receipts`, `htsus_claim_config`, `stammdaten_zuord_mat_kd` (customer master, material mapping), `stammdaten_zuord_mat_lief` (vendor master), among others. |
| `ic_pricing.db` | `orchestrator/` | Intercompany pricing module |
| `warranty.db` | root | Warranty data, ~42 MB |
| `yconn.db` | multiple, root/worker/orchestrator | **0 bytes each** — apparently unused placeholders/leftovers |

**No ORM migration tool (e.g. Alembic) is in use.** Schema changes happen via direct `ALTER TABLE`/`CREATE TABLE IF NOT EXISTS` statements in the Python code (e.g. in `us_tariff_extractor.py`, in the `CREATE TABLE IF NOT EXISTS` blocks near the top of the file). If you need a new field: find the analogous pattern, add `ALTER TABLE ... ADD COLUMN`, and migrate.

### ⚠ Important pitfall: writing to a DB while the Orchestrator is running

Direct write access (e.g. `ALTER TABLE`) to `us_tariff.db` from outside the app (e.g. via a script, while the Orchestrator process has the same file open) can fail with `sqlite3.OperationalError: disk I/O error` and leave behind a stuck rollback journal (`<db>-journal`) that blocks *further* access (even reads!) until it is cleaned up. Observed on 2026-11-18/19 during a schema update to `htsus_claim_config`.

**Safe procedure:**
1. Before any schema change: `cp <db> <db>.bak-<tag>-<date>` (a plain file copy, not a SQLite write).
2. Perform the schema change **only while the Orchestrator is stopped**, or at least with the awareness that a conflict is possible.
3. On `disk I/O error`: **do not** blindly retry. Check whether a `<db>-journal` file exists; if so, invalidate it via `open(path, 'wb').close()` (truncate — no `rm` needed, and `rm` is blocked by default in the connected folder anyway), then run `PRAGMA integrity_check`. If in doubt, restore from the backup taken beforehand (`cp <db>.bak-... <db>`), then re-confirm `integrity_check`.
4. Only then repeat the actual write.

---

## 7. Start, Stop, Deploy

All control happens via `.bat` files in the project root (Windows):

| Script | Purpose |
|---|---|
| `Orchestrator starten.bat` | Starts the Orchestrator. First checks whether port 8000 is already in use (e.g. via autostart) and aborts cleanly instead of starting a second instance. Creates the `.venv` and installs `requirements.txt` if needed. |
| `SERVER - Neustart und Verifikation.bat` | **The only script that actively kills the running Orchestrator process** (`taskkill` on the port-8000 process) and then restarts it, including firewall rules and binding to `0.0.0.0` instead of `127.0.0.1`. After every code change to `orchestrator/*.py`, use **this** script, not `Orchestrator starten.bat` (which would leave an already-running, now-stale process in place). |
| `Bridge starten.bat` | Starts the worker/bridge process. Deletes `__pycache__/handlers.cpython-*.pyc` beforehand to avoid stale bytecode. After changes to `worker/*.py`, run **this** script again — independently of any Orchestrator restart. |
| `Cockpit oeffnen.bat` | Opens the Cockpit in the default browser. After changes to `cockpit/*.html`, a normal browser refresh (F5) is enough — no script needed. |
| `Autostart einrichten.bat` / `Autostart entfernen.bat` | Windows Task Scheduler entry "YCONN_Orchestrator" for automatic startup at login. |
| `Backup erstellen.bat` / `backup.py` | Project backup. |
| `GitHub sync.bat` / `GitHub Auto-Sync starten.bat` / `git_autosync.py` | Git synchronization. |
| `env_switch.py dev|test|prod|status` | Switch environment (see Section 4). |

**Rule of thumb:** change backend Python code → run the matching `*.bat` restart script (Orchestrator: the **Neustart-und-Verifikation** script, not the plain start script; worker: **Bridge starten.bat**). Change HTML/JS in the Cockpit → just refresh the browser.

---

## 8. Development Conventions (established in this project, please continue following them)

1. **Ticket references in comments:** every non-trivial change gets a running short-code comment in the code, in the form `G-<number>` (e.g. `G-195-Nachtrag`), usually with a date and a short justification from the user's point of view ("Nutzer-Wunsch: ..." = "user request: ..."). This serves as an in-code changelog, since there is no separate CHANGELOG and no classic, consistently-used Git workflow (a `.git` folder exists, but backups happen primarily via file copies, see below).
2. **Backup-before-change rule:** before any code change to a file, a copy with the suffix `.bak-<tag>-<date>` (sometimes with a timestamp) is created in the same folder, e.g. `main.py.bak-G195-20261118`. These backups are **not deleted** (dozens exist per file) — they serve as an audit trail and rollback option.
3. **Deploy discipline for files edited via a local cache copy** (`orchestrator/us_tariff_extractor.py`, `cockpit/*.html`): local syntax check (`ast.parse`, or `node --check` for embedded `<script>` blocks) → MD5 comparison against the live version before writing (drift detection) → backup on the device → file transferred → MD5 compared again afterwards → syntax re-checked directly on the device.
4. **`worker/handlers.py`** is **not** edited via a local cache copy (too large/too volatile); instead it is modified directly on the device via a Python script using exact `str.replace()` calls with a count assertion (`count == 1` before writing), then verified with `ast.parse` directly on the device.
5. Comments and variable names are predominantly **German**, with English technical terms where they originate from SAP or customs law (VBRK, HTSUS, PSC, etc.).

---

## 9. Known Pitfalls / Quirks

- **SQLite lock conflict on live write access** — see Section 6. The most painful and least obvious pitfall.
- **`htsus_claim_config.erstattungsfaehig`** has a `CHECK` constraint on `('ja','nein')` — a finer classification (who reimburses: customer/CBP/supplier) must be stored in an **additional column** (`erstattung_partei`), not in the existing field.
- **Two RFC connection functions** with different permissions (`_rfc_connection_service_account` vs. `_rfc_connection_with_auth`) — see Section 4. Picking the wrong one leads to cryptic SAP authorization errors.
- **`RFC_READ_TABLE` row limit:** `maxrows` caps the result set server-side **before** any client-side filtering. For large company codes (e.g. >5000 invoices), this can make an import look "stuck" even though it technically completes "successfully". Fix: server-side `WHERE` pre-filtering (e.g. via `VKORG`) and/or `maxrows=0` (unlimited) instead of a fixed cap.
- **Device-bridge restriction:** files in connected folders cannot be deleted via `rm`/`del` without first obtaining user approval — relevant for cleanup/migration scripts.
- **Root-level copies of `main.py`** (see Section 2) are not live — a trap for new developers who might reflexively edit the largest/newest file in the project root.
- **`us_tariff_extractor.py.OLD-unused-shadowed-stale-copy`** (project root): as the name says, do not use it.

---

## 10. Open Security Notes (read before further development)

- The import-history view (Sales-Data import tab) is, as far as currently known, rendering a stored session/user object as page text in the "Benutzer" (user) column — **including the SAP login password in plain text**. This issue is known but **not yet fixed** (as of this documentation) and requires explicit confirmation from the business owner before a fix is made, since it may affect other places in the code that process the session object similarly.
- `.env` files with plain-text credentials (SAP password, API keys) live directly in the project folder, even though the original `README.md` explicitly calls for a vault (Azure Key Vault/HashiCorp Vault/DPAPI). Needs to be retrofitted before production use in a stricter sense.
- No end-to-end TLS/auth between the three runtime components (deliberately left out of the skeleton, see the "Security" section of `README.md`).

---

## 11. Quick Guide: Making a Safe Code Change

1. Identify the affected file(s) (`orchestrator/*.py`, `worker/handlers.py`, or `cockpit/*.html`).
2. Create a backup: `cp <file> <file>.bak-G<new-or-running-number>-<date>`.
3. Make the change (for backend Python: prefer a targeted `str.replace()`/edit over rewriting the whole file).
4. Check syntax locally/on the device (`python3 -c "import ast; ast.parse(open('<file>').read())"`, or `node --check` for embedded JS in `.html`).
5. For database schema changes: follow Section 6 (backup, ideally with the Orchestrator stopped, journal handling on errors).
6. Deploy and restart:
   - `orchestrator/*.py` changed → `SERVER - Neustart und Verifikation.bat`
   - `worker/*.py` changed → `Bridge starten.bat`
   - `cockpit/*.html` changed → just refresh the browser (F5)
7. Document what/why was changed in the code with a `G-<number>` comment.
8. Verify on the running system (e.g. reload the affected Cockpit page, check `/docs` for new/changed endpoints).

---

## 12. Further Documents in the Project

- `README.md` (project root): the original architectural concept (4-robot skeleton) — partly outdated by now, but the "Security" and "Implementation order" sections remain relevant as a target picture.
- `START_HIER.txt` (project root): quick start for the 3 processes.
- `https://localhost:8000/docs`: live, always-current API reference for the Orchestrator (Swagger UI) — while the Orchestrator is running, always the most reliable source for endpoint details.
