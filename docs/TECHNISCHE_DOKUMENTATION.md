# YCONN Cockpit – Technische Dokumentation

**Stand:** 19.11.2026 · **Zielgruppe:** Entwickler:innen, die dieses Projekt übernehmen oder weiterentwickeln
**Projektordner:** `C:\WF\sap-robots` (Windows-Rechner, CATENSYS Germany GmbH)

Dieses Dokument ist eine Bestandsaufnahme des *tatsächlichen* aktuellen Systems, nicht der ursprünglichen Projektidee. Es ersetzt die veraltete `README.md`/`START_HIER.txt` im Projektordner nicht, ergänzt sie aber um den heutigen Stand – das System ist seit der ursprünglichen Skelett-Idee (4 SAP-Robots: AP/AR/GL/AA) zu einer vollständigen Finance-/Controlling-Plattform mit über 30 Fachmodulen gewachsen.

---

## 1. Systemüberblick

YCONN ist eine selbst entwickelte, auf SAP ECC/S4-HANA aufsetzende Automatisierungs- und Reporting-Plattform für die Finance-/Controlling-Prozesse der CATENSYS-Gruppe (mehrere Buchungskreise/Gesellschaften weltweit, u. a. Deutschland 0435, USA 0440, Indien 0439/0449, Korea, Slowakei, China). Sie deckt u. a. ab: US-Zoll-/HTS-Reporting (CBP Form 7501), IFRS16-Leasing, Gewährleistungsrückstellungen, Anlagenbuchhaltung/AfA, Intercompany-Abgleich, Personal-/Lohnkalkulation, Reisekosten, Mahnwesen (Customer Overdue), Zinsbuchungen, F110-Zahlläufe u. v. m.

Es läuft **lokal auf einem einzelnen Windows-Rechner** (kein Cloud-Hosting), bestehend aus drei eigenständigen Prozessen plus einer SAP-Verbindung:

```
┌─────────────────────┐   HTTP (fetch)    ┌───────────────────────────┐
│  Cockpit (Browser)  │ ─────────────────►│  Orchestrator (FastAPI)   │
│  statisches HTML/JS │ ◄─────────────────│  Port 8000, SQLite-DBs    │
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

Wichtig für das Verständnis: **Orchestrator** und **Worker/Bridge** sind zwei getrennte Python-Prozesse mit getrennten `.venv`, getrennten `.env`-Dateien und getrennten Restart-Mechanismen. Nur der Worker-Prozess hat `pyrfc` installiert und darf direkt mit SAP sprechen; der Orchestrator bedient das Cockpit und die meisten Fachmodule direkt aus eigenen SQLite-Datenbanken, ruft für SAP-Zugriffe aber ebenfalls über eigene RFC-Verbindungsfunktionen (nicht über den Worker) zu – siehe Abschnitt 5.2.

---

## 2. Verzeichnisstruktur (Auszug, live relevant)

```
C:\WF\sap-robots\
├── orchestrator\              FastAPI-Backend (Port 8000)
│   ├── main.py                 Haupt-App, ~725 KB, 382 Endpunkte (siehe 5.1)
│   ├── us_tariff_extractor.py  US-Zoll/HTS-Modul: PDF-Extraktion, Report-Gesamt, Stammdaten
│   ├── orchestrator.db         Haupt-SQLite-DB, ~820 MB, WAL-Modus (robots/tasks/runs + Fachtabellen)
│   ├── us_tariff.db            Separate SQLite-DB nur für das US-Tariff-Modul
│   ├── ic_pricing.db           Intercompany-Pricing-Modul
│   ├── requirements.txt
│   ├── .env / .env.dev / .env.test / .env.prod
│   └── main.py.bak-G###-*      Backups vor jeder Code-Änderung (siehe Abschnitt 9)
├── worker\                     SAP-Bridge (eigener Prozess, läuft NUR auf einem Rechner mit SAP GUI/RFC SDK)
│   ├── bridge.py                Polling-/Ausführungs-Loop
│   ├── handlers.py              ~514 KB, alle konkreten SAP-RFC-/BAPI-Handler
│   ├── sap_secrets.py, crypto.py  Verschlüsselung der SAP-Zugangsdaten
│   ├── requirements.txt
│   └── .env / .env.dev / .env.test / .env.prod
├── cockpit\                    Statisches Frontend – reines HTML/CSS/Vanilla-JS, kein Build-Schritt
│   ├── startseite.html          Einstiegspunkt / Modul-Übersicht
│   ├── <modul>.html             Ein HTML-File pro Fachmodul (siehe Abschnitt 5.3)
│   ├── i18n.js, i18n-1.js        Mehrsprachigkeit (sehr groß, >200 KB je Datei)
│   └── <datei>.html.bak-G###-*  Backups analog zum Backend
├── docs\                       (dieses Dokument)
├── 0439-India\, esra\, server-setup\, invoices\, pdf_archive\, backups\, data\  Daten-/Hilfsordner
├── *.bat                       Start-/Stop-/Deploy-Skripte (siehe Abschnitt 8)
└── fix_*.py, migrate_*.py, insert_*.py   Historische Einmal-Skripte für Datenkorrekturen –
                                            NICHT Teil der Laufzeit-Anwendung, nur zur Nachvollziehbarkeit
                                            vergangener manueller Korrekturen im Repo belassen.
```

**Hinweis:** Es liegen am Projekt-Root auch `main.py`, `orchestrator_main.py`, `orchestrator_main_patched.py` – das sind **alte Stand-Kopien, nicht die Live-Anwendung**. Die Live-Anwendung ist ausschließlich `orchestrator\main.py` (das `Orchestrator starten.bat` macht `cd orchestrator` und startet dort `uvicorn main:app`). Bei Unsicherheit: `Orchestrator starten.bat` / `SERVER - Neustart und Verifikation.bat` ansehen, dort steht der tatsächliche Startpfad.

---

## 3. Orchestrator (`orchestrator/main.py`)

- FastAPI-App, Start: `uvicorn main:app --host 0.0.0.0 --port 8000`
- API-Dokumentation (Swagger/OpenAPI) ist **live und immer aktuell** unter `https://localhost:8000/docs` – das ist die verlässlichste Quelle für den exakten Endpunkt-Katalog, nicht dieses Dokument.
- Persistenz: SQLAlchemy (laut `requirements.txt`) + mehrere separate SQLite-Dateien (siehe Abschnitt 6).
- Scheduling: `apscheduler` für zeitgesteuerte Läufe.
- 382 Endpunkte, gruppiert über FastAPI-`tags`. Verteilung (Anzahl Endpunkte je Modul-Tag, Stand dieser Dokumentation):

| Tag | Endpunkte | Fachbereich |
|---|---|---|
| U.S. Tariff | 66 | CBP Form 7501, HTS-Codes, Report-Gesamt, Sales/Purchasing-Data-Import |
| LE-Package | 34 | Logistics-Execution-Paket |
| Reporting | 26 | allgemeine Reports |
| Rückstellung | 24 | Rückstellungsbuchungen |
| Reisekosten | 22 | Reisekosten-Abrechnung |
| IFRS16 | 22 | Leasing-Bilanzierung nach IFRS 16 |
| Gewaehrleistung | 17 | Gewährleistungsrückstellung (IFRS, Kunde, Sales, RD) |
| 3W-Engine | 13 | internes "3W"-Datenbank-Kontrollzentrum |
| SFTP | 10 | SFTP-Sync |
| Fixed-Assets | 10 | Anlagenbuchhaltung |
| Budget | 9 | Budget/Sales-Planning |
| AI-Offline | 8 | lokale KI-Funktionen (RAG, `ai_rag.py`) |
| India Export | 7 | Export-Rechnungen Indien |
| Sales | 6 | Sales-Reports |
| Monatsabschluss | 6 | Monatsabschluss-Checkliste |
| E-Mail | 6 | E-Mail-Versand/-Verarbeitung |
| Decision-Engine | 6 | Regelwerk/Entscheidungslogik |
| AfA-Lauf | 6 | Abschreibungslauf |
| Versionierung | 5 | Modul-Versionsstand/Backup-Übersicht |
| USt-Firmenwagen | 5 | Umsatzsteuer Firmenwagen |
| Personal-RST | 5 | Personal-Rückstellungskalkulation |
| Knowledge-Universe | 5 | internes Wissens-/Doku-Modul |
| Management Invoice | 4 | interne Management-Rechnungen |
| KI-Konfiguration | 4 | KI-Einstellungen |
| DB-Konfiguration | 4 | Datenbank-Konfiguration |
| Backup | 3 | Backup-Steuerung |
| System / Protokoll / PayRoll / Global / Bridge-Proxy | 2 je / 1 | Querschnittsfunktionen |

> Diese Tabelle ist ein **struktureller Überblick**, kein API-Referenz-Ersatz. Für konkrete Request-/Response-Schemas immer `/docs` am laufenden Orchestrator öffnen.

---

## 4. Worker / Bridge (`worker/`)

Der Worker ist ein **eigener Prozess**, der (im Gegensatz zum ursprünglichen README-Konzept "ein Worker pro Robot auf separater VM") in der Praxis als eine zentrale **Bridge** läuft, die direkte RFC-Verbindungen zu SAP hält.

- `bridge.py` (~56 KB): Haupt-Loop/Ausführungslogik.
- `handlers.py` (~514 KB, 85 Top-Level-Funktionen): enthält sämtliche konkreten SAP-Handler (RFC_READ_TABLE-Aufrufe, BAPIs, GUI-Scripting-Routinen) für alle Fachmodule.
- **Zwei unterschiedliche RFC-Verbindungsfunktionen** – das ist ein zentrales, nicht offensichtliches Architekturdetail:
  - `_rfc_connection_service_account()` (Zeile ~842): nutzt den Service-User `RFC_COFACE`. Eingeschränkte Berechtigungen – funktioniert für CO-PA/CE1-Lesezugriffe, **nicht** für Tabellen, die `S_TABU_DIS` voraussetzen (z. B. VBRK/VBRP-Lesezugriffe für SD-Fakturen).
  - `_rfc_connection_with_auth()` (Zeile ~761): nutzt einen Named-User mit weiteren Berechtigungen, für die o. g. Fälle nötig.
  - `_rfc_connection()` (Zeile ~80): ältere/allgemeine Verbindungsfunktion, in Teilen des Codes noch in Verwendung.
  - **Faustregel beim Erweitern:** Wenn eine neue RFC_READ_TABLE-Abfrage mit "FEHLER: Berechtigung fehlt" o. ä. abbricht, zuerst prüfen, welche der drei Connection-Funktionen verwendet wird, und ggf. auf `_rfc_connection_with_auth()` wechseln.
- `_rfc_read(conn, table, fields, options, maxrows, rowskips)` (Zeile ~4677): dünner Wrapper um `RFC_READ_TABLE`. `maxrows=0` bedeutet laut SAP-Konvention **unlimitiert** (kein Zeilen-Cap) – wichtig, da der naive Reflex "Cap erhöhen" bei großen Ergebnismengen (z. B. >5000 Fakturen für einen Buchungskreis) zu stillschweigend abgeschnittenen Daten führt, wenn `maxrows` zu niedrig gewählt ist.
- `_rfc_read_all(conn, table, fields, options, page_size, max_total)` (Zeile ~4692): seitenweises Lesen über `ROWSKIPS` als Alternative zu `maxrows=0`, aktuell nur punktuell genutzt.
- SAP-Umgebungen: `SAP_ASHOST` in `.env` steuert, ob gegen SEQ (QAS, `172.28.189.11`) oder SEP (Produktiv, `172.28.189.8`) gearbeitet wird. Umschalten über `python env_switch.py dev|test|prod` (kopiert die passende `.env.<env>` auf `.env` für **beide** Prozesse, Orchestrator und Worker).
- Secrets (`SAP_PASSWORD`, `ANTHROPIC_API_KEY` etc.) liegen in der Praxis **im Klartext** in den `.env`-Dateien auf der VM – das README warnt ausdrücklich davor und empfiehlt einen Vault, dies ist aber (Stand dieser Dokumentation) noch nicht umgesetzt. Bei Weiterentwicklung mit Sicherheitsanspruch zuerst hier ansetzen.

---

## 5. Cockpit (`cockpit/`)

Rein statisches HTML/CSS/Vanilla-JS, **kein Build-Schritt, kein Framework, kein `package.json`**. Jede Seite ist eine eigenständige `.html`-Datei, die per `fetch()` direkt gegen den Orchestrator (`https://localhost:8000/...`) spricht. Einstiegspunkt: `startseite.html`.

Modul-Übersicht (Linkziel → Zweck, aus `startseite.html` übernommen):

| Datei | Modul |
|---|---|
| `cockpit.html` / `cockpit-v2.html` | ARAP-Buchungen (zwei Versionsstände, v2 ist aktueller) |
| `us-tariff.html` + `us-tariff-report-gesamt.html`, `us-tariff-details-*.html`, `us-tariff-verrechnung.html` | US-Zoll/HTS-Modul (Tariff-Database, CBP Form 7501) |
| `rechnung.html` | Rechnungserstellung |
| `ar-invoice.html` | Internal AR Invoices (BuKr 0440) |
| `mgmt-invoice.html` | Interne Eingangsrechnungen (Management Invoice) |
| `payroll.html` / `payroll-1.html` | PayRoll-Buchungen |
| `personal-kalkulation.html`, `personal-resturlaub.html`, `personal-stammdaten.html`, `personal-ueberstunden.html` | Personal-Kalkulation/Rückstellung (Resturlaub, Überstunden, Stammdaten) |
| `rueckstellung.html` | Rückstellungsbuchungen |
| `afa.html` | AfA-Lauf (Abschreibungen) |
| `fixed-assets.html` | Anlagenbuchhaltung (Fixed Assets) |
| `ifrs16.html` | IFRS 16 Leasing |
| `gewaehrleistung.html` + `gewaehrleistung-ifrs.html`, `-kunde.html`, `-rd.html`, `-sales.html` | Gewährleistungsrückstellung |
| `reisekosten.html` | Reisekosten |
| `customer-overdue.html` | Mahnwesen / AR-Overdue |
| `ap_aging.html` | AP-Aging (Kreditoren-Fälligkeiten) |
| `india-export.html` | India Export Invoice |
| `sales.html` | Sales Report |
| `budget.html` | Sales-Planung (ruft `sales-planning.html`-Logik) |
| `monatsabschluss.html` | Monatsabschluss-Checkliste |
| `le-package.html` | Logistics-Execution-Paket |
| `ic-pricing.html` | Intercompany-Pricing (`orchestrator/ic_pricing.py`) |
| `zinsen.html` | Zinsbuchungen |
| `kundenstamm.html` | Kundenstammdaten / Zahlungsbedingungen |
| `lieferanten.html` | Lieferantenstammdaten |
| `stammdaten.html` | SAP-Stammdaten (allgemein) |
| `db-kontrollzentrum.html` / `db-admin.html` / `db-config.html` | "3W"-Datenbank-Kontrollzentrum/-Details/-Konfiguration |
| `verbindungen.html` | SAP-Verbindungseditor |
| `server-info.html` | Netzwerk-Zugang |
| `sftp-sync.html` | SFTP-Sync |
| `cockpit-bridge.html` | Bridge-Status/-Steuerung |
| `backup.html` / `versions.html` | Backup-Steuerung / Modul-Versionen |
| `benutzer.html` | Benutzerverwaltung |
| `regeln.html` | App-Regeln (Decision-Engine) |
| `voice.html` / `brain.html` | Sprachassistentin "Esra" / "Digitales Gehirn" (KI-Funktionen) |
| `login.html`, `auth.js` | Anmeldung |
| `einstellungen.html` | Allgemeine Einstellungen |

Gemeinsame JS-Dateien: `i18n.js`/`i18n-1.js` (Mehrsprachigkeit, sehr groß), `cockpit-bar.js` (gemeinsame Navigationsleiste), `auth.js`, `env-banner.js`, `bukrs.js`, `booking-history.js`, `sv-faktor.js`, `bonus-daten.js`.

**Export-Muster (für neue Excel-Exports):** clientseitig mit SheetJS (`xlsx.full.min.js` von cdnjs), siehe z. B. `exportReportGesamtExcel()` in `us-tariff-report-gesamt.html` oder `exportStammdatenHtsusExcel()` in `us-tariff.html`: Daten per `fetch()` vom bestehenden GET-Endpunkt holen, Array-of-Arrays bauen, `XLSX.utils.aoa_to_sheet()` → `XLSX.writeFile()`. Kein eigener Backend-Endpunkt nötig.

---

## 6. Datenhaltung

Mehrere **getrennte SQLite-Dateien**, kein einheitliches zentrales Schema:

| Datei | Ort | Inhalt |
|---|---|---|
| `orchestrator.db` | `orchestrator/` | Haupt-DB, ~820 MB, WAL-Modus (`-wal`/`-shm`-Dateien vorhanden – **live, hohe Schreiblast**). Enthält die ursprünglichen Robot/Task/Run-Tabellen plus im Lauf der Zeit ergänzte Fachtabellen für die meisten Module. |
| `us_tariff.db` | `orchestrator/` | Eigene DB nur für das US-Tariff-Modul: `entries`, `entry_lines`, `sales_data`, `purchasing_data`, `goods_receipts`, `htsus_claim_config`, `stammdaten_zuord_mat_kd` (Kundenstamm Material-Zuordnung), `stammdaten_zuord_mat_lief` (Lieferantenstamm), u. a. |
| `ic_pricing.db` | `orchestrator/` | Intercompany-Pricing-Modul |
| `warranty.db` | Root | Gewährleistungs-Daten, ~42 MB |
| `yconn.db` | mehrfach, Root/worker/orchestrator | **jeweils 0 Byte** – offenbar nicht genutzte Platzhalter/Altlasten |

**Kein ORM-Migrationswerkzeug (z. B. Alembic) im Einsatz.** Schema-Änderungen passieren über direkte `ALTER TABLE`/`CREATE TABLE IF NOT EXISTS`-Statements im Python-Code (z. B. in `us_tariff_extractor.py`, am Dateianfang die `CREATE TABLE IF NOT EXISTS`-Blöcke). Wer ein neues Feld braucht: analoges Muster suchen, `ALTER TABLE ... ADD COLUMN` ergänzen, migrieren.

### ⚠️ Wichtiger Fallstrick: Schreibzugriff auf eine DB, während der Orchestrator läuft

Direkte Schreibzugriffe (z. B. `ALTER TABLE`) auf `us_tariff.db` *von außen* (z. B. per Skript, während der Orchestrator-Prozess dieselbe Datei offen hält) können mit `sqlite3.OperationalError: disk I/O error` fehlschlagen und einen hängenden Rollback-Journal (`<db>-journal`) hinterlassen, der *weitere* Zugriffe (auch lesende!) blockiert, bis er bereinigt ist. Beobachtet am 18./19.11.2026 bei einem Schema-Update an `htsus_claim_config`.

**Sicheres Vorgehen:**
1. Vor jeder Schema-Änderung: `cp <db> <db>.bak-<Kürzel>-<Datum>` (reine Dateikopie, kein SQLite-Write).
2. Schema-Änderung **nur bei gestopptem Orchestrator** durchführen, oder zumindest in dem Wissen, dass ein Konflikt möglich ist.
3. Bei `disk I/O error`: **nicht** blind erneut versuchen. Prüfen, ob eine `<db>-journal`-Datei existiert; falls ja, per `open(path, 'wb').close()` (Truncate, kein `rm` nötig – `rm` ist im verbundenen Ordner ohnehin standardmäßig gesperrt) entwerten, dann `PRAGMA integrity_check` fahren. Bei Zweifel: aus dem zuvor erstellten Backup wiederherstellen (`cp <db>.bak-... <db>`), danach `integrity_check` erneut bestätigen.
4. Erst danach den eigentlichen Schreibzugriff wiederholen.

---

## 7. Start, Stopp, Deploy

Alle Steuerung läuft über `.bat`-Dateien im Projekt-Root (Windows):

| Skript | Zweck |
|---|---|
| `Orchestrator starten.bat` | Startet den Orchestrator. **Prüft vorher**, ob Port 8000 schon belegt ist (z. B. durch Autostart) und bricht dann kontrolliert ab, statt doppelt zu starten. Legt `.venv` an und installiert `requirements.txt`, falls nötig. |
| `SERVER - Neustart und Verifikation.bat` | **Einziges Skript, das den laufenden Orchestrator-Prozess aktiv beendet** (`taskkill` auf den Port-8000-Prozess) und danach neu startet, inkl. Firewall-Regeln und Bindung auf `0.0.0.0` statt `127.0.0.1`. Nach jeder Code-Änderung an `orchestrator/*.py` ist **dieses** Skript zu verwenden, nicht `Orchestrator starten.bat` (das würde den alten, veralteten Prozess weiterlaufen lassen, falls er noch aktiv ist). |
| `Bridge starten.bat` | Startet den Worker/Bridge-Prozess. Löscht vorher `__pycache__/handlers.cpython-*.pyc`, um veralteten Bytecode zu vermeiden. Nach Änderungen an `worker/*.py` ist **dieses** Skript erneut auszuführen – unabhängig vom Orchestrator-Neustart. |
| `Cockpit oeffnen.bat` | Öffnet das Cockpit im Standardbrowser. Nach Änderungen an `cockpit/*.html` genügt ein normaler Browser-Refresh (F5), kein Skript nötig. |
| `Autostart einrichten.bat` / `Autostart entfernen.bat` | Windows-Task-Scheduler-Eintrag "YCONN_Orchestrator" für automatischen Start beim Login. |
| `Backup erstellen.bat` / `backup.py` | Projekt-Backup. |
| `GitHub sync.bat` / `GitHub Auto-Sync starten.bat` / `git_autosync.py` | Git-Synchronisation. |
| `env_switch.py dev|test|prod|status` | Umgebung umschalten (siehe Abschnitt 4). |

**Merkregel:** Python-Backend-Code ändern → passendes `*.bat`-Neustart-Skript ausführen (Orchestrator: das **Neustart-und-Verifikation**-Skript, nicht das einfache Start-Skript; Worker: **Bridge starten.bat**). HTML/JS im Cockpit ändern → nur Browser-Refresh.

---

## 8. Entwicklungs-Konventionen (in diesem Projekt etabliert, bitte fortführen)

1. **Ticket-Referenzen in Kommentaren:** Jede nicht-triviale Änderung bekommt einen fortlaufenden Kürzel-Kommentar im Code, Form `G-<Nummer>` (z. B. `G-195-Nachtrag`), meist mit Datum und kurzer Begründung aus Nutzersicht ("Nutzer-Wunsch: ..."). Das dient als Changelog direkt im Code, da es kein separates CHANGELOG führt und **kein Git-Repo im klassischen Sinn durchgängig genutzt wird** (`.git`-Ordner existiert, aber Backups erfolgen primär über Datei-Kopien, s. u.).
2. **Backup-vor-Änderung-Pflicht:** Vor jeder Code-Änderung an einer Datei wird eine Kopie mit Suffix `.bak-<Kürzel>-<Datum>` (z. T. mit Uhrzeit) im selben Ordner angelegt, z. B. `main.py.bak-G195-20261118`. Diese Backups werden **nicht gelöscht** (Dutzende liegen pro Datei vor) – sie dienen als Audit-Trail und Rollback-Option.
3. **Deploy-Disziplin für Dateien, die lokal zwischengespeichert bearbeitet werden** (`orchestrator/us_tariff_extractor.py`, `cockpit/*.html`): lokale Syntax-Prüfung (`ast.parse` bzw. `node --check` für eingebettetes `<script>`) → MD5-Abgleich gegen den Live-Stand vor dem Schreiben (Drift-Erkennung) → Backup auf dem Gerät → Datei übertragen → MD5 danach erneut verglichen → Syntax erneut direkt auf dem Gerät geprüft.
4. **`worker/handlers.py`** wird **nicht** lokal zwischengespeichert bearbeitet (zu groß/zu volatil), sondern direkt auf dem Gerät per Python-Skript mit exaktem `str.replace()` und einer Zählungs-Assertion (`count == 1`, bevor geschrieben wird) verändert, danach `ast.parse` direkt auf dem Gerät.
5. Kommentare und Variablennamen sind überwiegend **Deutsch**, mit englischen Fachbegriffen dort, wo sie aus SAP/Zollrecht stammen (VBRK, HTSUS, PSC usw.).

---

## 9. Bekannte Fallstricke / Besonderheiten

- **SQLite-Lock-Konflikt bei Live-Schreibzugriff** – siehe Abschnitt 6. Der schmerzhafteste und am wenigsten offensichtliche Fallstrick.
- **`htsus_claim_config.erstattungsfaehig`** hat ein `CHECK`-Constraint auf `('ja','nein')` – eine feinere Klassifizierung (wer erstattet: Kunde/CBP/Supplier) muss in einer **zusätzlichen Spalte** (`erstattung_partei`) abgelegt werden, nicht im bestehenden Feld.
- **Zwei RFC-Connection-Funktionen** mit unterschiedlichen Berechtigungen (`_rfc_connection_service_account` vs. `_rfc_connection_with_auth`) – siehe Abschnitt 4. Falsche Wahl führt zu kryptischen SAP-Berechtigungsfehlern.
- **`RFC_READ_TABLE`-Zeilenlimit:** `maxrows` deckelt die Ergebnismenge серverseitig **vor** jeder client-seitigen Filterung. Bei großen Buchungskreisen (z. B. >5000 Fakturen) kann das zu scheinbar "hängenden" Importständen führen, obwohl der Import technisch "erfolgreich" durchläuft. Lösung: serverseitige `WHERE`-Vorfilterung (z. B. über `VKORG`) und/oder `maxrows=0` (unlimitiert) statt eines festen Caps.
- **Device-Bridge-Einschränkung:** Dateien in verbundenen Ordnern können nicht per `rm`/`del` gelöscht werden, ohne vorher eine Nutzer-Freigabe einzuholen – wichtig bei Aufräum-/Migrationsskripten.
- **Root-Level-Kopien von `main.py`** (siehe Abschnitt 2) sind **nicht live** – Verwechslungsgefahr für neue Entwickler, die reflexhaft die größte/neueste Datei im Root bearbeiten würden.
- **`us_tariff_extractor.py.OLD-unused-shadowed-stale-copy`** (Root-Ordner): wie der Name sagt, nicht verwenden.

---

## 10. Offene Sicherheitshinweise (unbedingt vor Weiterentwicklung lesen)

- Die Importhistorie-Ansicht (Sales-Data-Import-Tab) rendert nach bisherigem Kenntnisstand ein gespeichertes Session-/Benutzerobjekt als Seitentext in der Spalte "Benutzer" – **inklusive des SAP-Anmeldepassworts im Klartext**. Dieses Problem ist bekannt, aber **noch nicht behoben** (Stand dieser Dokumentation) und erfordert vor einer Behebung eine ausdrückliche Bestätigung durch den fachlichen Owner, da es ggf. weitere Stellen im Code betrifft, an denen das Session-Objekt ähnlich verarbeitet wird.
- `.env`-Dateien mit Klartext-Zugangsdaten (SAP-Passwort, API-Keys) liegen direkt im Projektordner, obwohl die ursprüngliche `README.md` ausdrücklich einen Vault (Azure Key Vault/HashiCorp Vault/DPAPI) fordert. Für produktiven Einsatz nachzurüsten.
- Kein durchgängiges TLS/Auth zwischen den drei Laufzeit-Komponenten (bewusst im Skelett weggelassen, siehe `README.md` Abschnitt "Sicherheit").

---

## 11. Kurzanleitung: Eine sichere Code-Änderung vornehmen

1. Betroffene(s) File(s) identifizieren (`orchestrator/*.py`, `worker/handlers.py` oder `cockpit/*.html`).
2. Backup anlegen: `cp <datei> <datei>.bak-G<neue-oder-fortlaufende-Nummer>-<Datum>`.
3. Änderung vornehmen (bei Backend-Python: möglichst per gezieltem `str.replace()`/Edit, nicht per Neuschreiben ganzer Dateien).
4. Syntax lokal/auf dem Gerät prüfen (`python3 -c "import ast; ast.parse(open('<datei>').read())"` bzw. `node --check` für eingebettetes JS in `.html`).
5. Bei Datenbank-Schema-Änderungen: Abschnitt 6 beachten (Backup, möglichst bei gestopptem Orchestrator, Journal-Handling bei Fehlern).
6. Deployen und neu starten:
   - `orchestrator/*.py` geändert → `SERVER - Neustart und Verifikation.bat`
   - `worker/*.py` geändert → `Bridge starten.bat`
   - `cockpit/*.html` geändert → nur Browser-Refresh (F5)
7. Im Code mit einem `G-<Nummer>`-Kommentar dokumentieren, was/warum geändert wurde.
8. Am laufenden System verifizieren (z. B. betroffene Cockpit-Seite neu laden, `/docs` für neue/geänderte Endpunkte prüfen).

---

## 12. Weiterführende Dokumente im Projekt

- `README.md` (Projekt-Root): ursprüngliches Architektur-Konzept (4-Robot-Skelett) – inzwischen teilweise überholt, aber die Abschnitte "Sicherheit" und "Implementierungs-Reihenfolge" sind weiterhin relevant als Zielbild.
- `START_HIER.txt` (Projekt-Root): Schnellstart für die 3 Prozesse.
- `https://localhost:8000/docs`: live-aktuelle API-Referenz des Orchestrators (Swagger UI), bei laufendem Orchestrator immer die verlässlichste Quelle für Endpunkt-Details.
