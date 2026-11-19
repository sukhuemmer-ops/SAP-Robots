"""
India Export – ZSD_DOC_DATA Excel-Import
=========================================
Dieses Skript liest den SAP ZSD_DOC_DATA-Excel-Export und speichert alle
Rechnungen direkt in die Orchestrator-Datenbank (sales_runs).

Ausführen:
    python import_zsd_excel.py EXPORT_20260818_174030.XLSX

Oder ohne Argument: Öffnet einen Datei-Dialog.
"""
import sys, os, json, sqlite3, pathlib
from datetime import datetime

# ── Abhängigkeiten prüfen ─────────────────────────────────────────────────────
try:
    import openpyxl
except ImportError:
    print("FEHLER: openpyxl nicht installiert. Bitte ausführen: pip install openpyxl")
    sys.exit(1)

# ── DB-Pfad ermitteln ─────────────────────────────────────────────────────────
_SCRIPT_DIR = pathlib.Path(__file__).parent
_CONFIG_FILE = _SCRIPT_DIR / "orchestrator" / "db_config.json"

def _find_db() -> str:
    if _CONFIG_FILE.exists():
        cfg = json.loads(_CONFIG_FILE.read_text(encoding="utf-8"))
        p = cfg.get("db_path", "").strip()
        if p and pathlib.Path(p).exists():
            return p
    default = str(_SCRIPT_DIR / "orchestrator" / "orchestrator.db")
    if pathlib.Path(default).exists():
        return default
    raise FileNotFoundError(f"Datenbank nicht gefunden. db_config.json: {_CONFIG_FILE}")

# ── Excel-Datei ermitteln ─────────────────────────────────────────────────────
def _find_excel() -> str:
    if len(sys.argv) > 1:
        p = sys.argv[1]
        if not pathlib.Path(p).exists():
            # Relativ zum Skript suchen
            p2 = str(_SCRIPT_DIR / p)
            if pathlib.Path(p2).exists():
                return p2
        return p
    # Kein Argument → Datei-Dialog
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        p = filedialog.askopenfilename(
            title="ZSD_DOC_DATA Excel-Export auswählen",
            filetypes=[("Excel-Dateien", "*.xlsx *.xls")],
        )
        root.destroy()
        if not p:
            print("Keine Datei ausgewählt. Abbruch.")
            sys.exit(0)
        return p
    except Exception:
        print("Bitte Excel-Datei als Argument übergeben: python import_zsd_excel.py <datei.xlsx>")
        sys.exit(1)

# ── Import-Logik ──────────────────────────────────────────────────────────────
_CREDIT_FKARTS = {"RE","RK","G2","L2","S1","S2","ZREC","ZCRE"}

def _import(xlsx_path: str, db_path: str) -> None:
    print(f"Lese Excel: {xlsx_path}")
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active
    raw_rows = list(ws.iter_rows(values_only=True))
    if not raw_rows:
        print("FEHLER: Excel-Datei ist leer."); sys.exit(1)

    hdrs = [str(h).strip() if h is not None else "" for h in raw_rows[0]]
    col  = {h: i for i, h in enumerate(hdrs) if h}

    required = ["Billing Document", "Billing Type", "Net value"]
    missing  = [c for c in required if c not in col]
    if missing:
        print(f"FEHLER: Spalten fehlen: {missing}")
        print(f"Gefundene Spalten: {list(col.keys())[:10]}...")
        sys.exit(1)

    def _g(row, name, default=""):
        idx = col.get(name)
        if idx is None or idx >= len(row): return default
        v = row[idx]; return v if v is not None else default

    def _s(row, name, default=""):
        return str(_g(row, name, default) or "").strip()

    rows_json = []
    date_min = ""
    date_max = ""
    skipped  = 0

    for r in raw_rows[1:]:
        bdoc = _s(r, "Billing Document")
        if not bdoc or not bdoc.isdigit():
            skipped += 1
            continue

        bdate_raw = _g(r, "Billing Date", "")
        if hasattr(bdate_raw, "strftime"):
            budat = bdate_raw.strftime("%Y%m%d")
        else:
            budat = str(bdate_raw).replace("-","")[:8]

        bukrs  = _s(r, "Company Code").zfill(4) if _s(r, "Company Code") else "0439"
        waers  = _s(r, "Currency") or "INR"
        fkart  = _s(r, "Billing Type")

        try: netwr = float(_g(r, "Net value", 0) or 0)
        except: netwr = 0.0
        try: fkimg = float(_g(r, "Billed Quantity", 0) or 0)
        except: fkimg = 0.0

        posnr_raw = _s(r, "Item") or "10"
        try: posnr = str(int(posnr_raw)).zfill(6)
        except: posnr = posnr_raw.zfill(6)

        vgbel_raw = _s(r, "Reference Document")
        vgbel = vgbel_raw.lstrip("0") if vgbel_raw.isdigit() else vgbel_raw

        rows_json.append({
            "vbeln":  bdoc.zfill(10),
            "posnr":  posnr,
            "bukrs":  bukrs,
            "kunnr":  _s(r, "Sold-To Party").zfill(10) if _s(r, "Sold-To Party") else "",
            "kname":  _s(r, "Name"),
            "matnr":  _s(r, "Material"),
            "mtext":  _s(r, "Description"),
            "budat":  budat,
            "netwr":  netwr,
            "waers":  waers,
            "fkart":  fkart,
            "fkimg":  fkimg,
            "vrkme":  _s(r, "Base Unit of Measure") or "PC",
            "source": "excel_zsd",
            "vgbel":  vgbel,
            "xblnr":  "",
            "land1":  "",
            "ort01":  "",
        })
        if budat:
            if not date_min or budat < date_min: date_min = budat
            if not date_max or budat > date_max: date_max = budat

    print(f"  {len(rows_json)} Zeilen geparst ({skipped} übersprungen)")
    found_target = [x for x in rows_json if x["vbeln"] == "0092078736"]
    if found_target:
        r0 = found_target[0]
        print(f"  92078736: GEFUNDEN ✓  ({r0['fkart']}, {r0['waers']}, {r0['netwr']}, vgbel={r0['vgbel']})")
    else:
        print("  92078736: nicht in Excel-Daten gefunden!")

    def _fd(d): return f"{d[:4]}-{d[4:6]}-{d[6:]}" if len(d) == 8 else d
    now   = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%S")
    fname = pathlib.Path(xlsx_path).name
    label = f"Excel-Import ZSD {_fd(date_min)} – {_fd(date_max)} ({fname})"
    total_rev = sum(r["netwr"] for r in rows_json
                    if r.get("waers") not in ("INR","")
                    and r.get("fkart") not in _CREDIT_FKARTS)
    export_docs = len({r["vbeln"] for r in rows_json
                       if r.get("waers") not in ("INR","")
                       and r.get("fkart") not in _CREDIT_FKARTS})

    print(f"Schreibe in DB: {db_path}")
    con = sqlite3.connect(db_path, timeout=30)
    con.execute("PRAGMA journal_mode=WAL")
    cur = con.cursor()
    cur.execute("""
        INSERT INTO sales_runs
            (label, date_from, date_to, comp_codes, source, row_count,
             total_revenue, currency, sap_system, created_by, created_at,
             rows_json, meta_json)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)
    """, (
        label, _fd(date_min), _fd(date_max), "0439", "excel_zsd",
        len(rows_json), round(total_rev, 2), "USD", "excel", "excel_import",
        now, json.dumps(rows_json, ensure_ascii=False),
        json.dumps({"filename": fname, "imported_at": now}),
    ))
    run_id = cur.lastrowid
    con.commit()
    con.close()

    print()
    print("=" * 60)
    print(f"IMPORT ERFOLGREICH")
    print(f"  Run-ID       : #{run_id}")
    print(f"  Zeilen       : {len(rows_json)}")
    print(f"  Export-Belege: {export_docs}  (non-INR/non-Gutschrift)")
    print(f"  Zeitraum     : {_fd(date_min)} – {_fd(date_max)}")
    print()
    print("Bitte jetzt in der App auf 'DB' klicken – alle Rechnungen erscheinen.")
    print("=" * 60)


if __name__ == "__main__":
    try:
        db_path   = _find_db()
        xlsx_path = _find_excel()
        _import(xlsx_path, db_path)
    except Exception as e:
        print(f"\nFEHLER: {e}")
        import traceback; traceback.print_exc()
        sys.exit(1)
    input("\nEnter drücken zum Beenden...")
