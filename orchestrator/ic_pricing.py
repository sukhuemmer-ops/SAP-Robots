# -*- coding: utf-8 -*-
"""
IC-Pricing Modul fuer YCONN (sap-robots)
=========================================

G-26 (2026-10-12): Nutzer-Wunsch - "erstelle mir einen Report, der mir den
Export von VK13 und einen Export zu Excel ermoeglichen" (Inter-Company-
Preiskonditionen, SAP-Transaktion VK13 / Konditionsart PI01).

Workflow:
  1. Nutzer exportiert die VK13-Konditionsliste in SAP ueber
     "Liste -> Exportieren -> Tabellenkalkulation" (oder "Lokale Datei").
  2. Die Export-Datei (.xlsx/.xls ODER .txt/.csv, Tab- oder Semikolon-
     getrennt) wird hier hochgeladen und spaltennamen-basiert eingelesen
     (robust gegenueber Spaltenreihenfolge/kleineren Layout-Unterschieden
     zwischen SAP-GUI-Exportvarianten - gleiches Muster wie der Excel-
     Stammdaten-Import im U.S.-Tariff-Modul, siehe us_tariff_extractor.py
     G-22/import_mat_kunde_from_excel).
  3. "Export als Excel" erzeugt eine formatierte .xlsx-Datei im selben
     Stil wie die anderen YCONN-Reports (vgl. ap_aging_export_excel in
     main.py: navy Kopfzeile, duenne Zellrahmen, #,##0.00-Zahlenformat).

Ein VK13-Export ist eine Zeitpunkt-Momentaufnahme der aktuell gueltigen
Konditionen (kein kumulierender Beleg-Log wie Reisekosten/US-Tariff) -
ein erneuter Import ERSETZT daher bewusst den kompletten Datenbestand,
anstatt ihn zu ergaenzen. Der letzte Import (Datei/Zeitpunkt/Zeilenzahl)
bleibt in ic_pricing_imports nachvollziehbar.
"""

import csv
import io
import os
import re
import sqlite3
from datetime import datetime

DEFAULT_DB_PATH = os.path.join(os.path.dirname(__file__), "ic_pricing.db")

SCHEMA = """
CREATE TABLE IF NOT EXISTS ic_pricing_entries (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    sales_org     TEXT,
    plant         TEXT,
    material      TEXT,
    description   TEXT,
    amount        TEXT,
    currency      TEXT,
    per_qty       TEXT,
    uom           TEXT,
    valid_from    TEXT,
    valid_to      TEXT,
    source_file   TEXT,
    imported_at   TEXT
);

CREATE TABLE IF NOT EXISTS ic_pricing_imports (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name     TEXT NOT NULL,
    imported_at   TEXT NOT NULL,
    row_count     INTEGER DEFAULT 0,
    sales_org     TEXT,
    plant         TEXT,
    valid_on      TEXT,
    uploaded_by   TEXT DEFAULT ''
);
"""


def get_connection(db_path=None):
    conn = sqlite3.connect(db_path or DEFAULT_DB_PATH)
    conn.executescript(SCHEMA)
    return conn


def _norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


# Spalten-Erkennung anhand des Namens (nicht der Position) - englische UND
# deutsche SAP-GUI-Beschriftungen, je nach Anmeldesprache des Nutzers.
FIELD_ALIASES = {
    "material":    ["material", "matnr", "materialno", "materialnummer"],
    "description": ["description", "bezeichnung", "materialbezeichnung",
                     "materialdescription", "kurztext"],
    "amount":      ["amount", "betrag"],
    "currency":    ["unit", "currency", "waehrung", "wrg"],
    "per_qty":     ["per", "perunit", "jeleinheit", "proleinheit"],
    "uom":         ["uom", "unitofmeasure", "me", "mengeneinheit", "baseuom"],
    "valid_from":  ["validfrom", "gueltigab", "guiltigvon", "gueltigvon"],
    "valid_to":    ["validto", "gueltigbis"],
    "sales_org":   ["salesorgoforder", "salesorg", "vkorg",
                     "verkaufsorganisation", "salesorganization"],
    "plant":       ["plant", "werk"],
}


def _decode_text(file_bytes):
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return file_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return file_bytes.decode("utf-8", errors="replace")


def parse_import_file(file_bytes, filename, max_header_scan_rows=10):
    """Liest eine SAP-VK13-Exportdatei ein (Excel .xlsx/.xlsm/.xls ODER Text
    .txt/.csv, Tab- oder Semikolon-getrennt). Gibt ein Dict mit den erkannten
    Zeilen sowie Diagnose-Infos (welche Spalten gefunden wurden) zurueck.
    Wirft ValueError mit verstaendlicher Meldung, wenn die Kernspalten
    (mindestens 'Material') nicht gefunden werden konnten."""
    name_lower = (filename or "").lower()
    rows_raw = []

    if name_lower.endswith((".xlsx", ".xlsm", ".xls")):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        for row in ws.iter_rows(values_only=True):
            rows_raw.append(list(row))
    else:
        text = _decode_text(file_bytes)
        lines = [l for l in text.splitlines() if l.strip()]
        if not lines:
            raise ValueError("Datei ist leer.")
        delim = "\t" if lines[0].count("\t") >= lines[0].count(";") else ";"
        reader = csv.reader(lines, delimiter=delim)
        for row in reader:
            rows_raw.append(row)

    if not rows_raw:
        raise ValueError("Datei enthaelt keine Zeilen.")

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(rows_raw[:max_header_scan_rows]):
        candidate = {}
        for col_idx, val in enumerate(row or []):
            if not val:
                continue
            nv = _norm(val)
            for field, aliases in FIELD_ALIASES.items():
                if field in candidate:
                    continue
                if nv in aliases:
                    candidate[field] = col_idx
        if "material" in candidate and ("amount" in candidate or "valid_from" in candidate):
            header_row_idx = row_idx
            col_map = candidate
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die benoetigten Spalten (u.a. 'Material') in den ersten "
            f"{max_header_scan_rows} Zeilen nicht finden. Bitte pruefen: "
            "VK13 -> Liste -> Exportieren -> Tabellenkalkulation (oder Lokale "
            "Datei), ohne vorherige manuelle Umbenennung der Spaltenkoepfe."
        )

    def _cell(row, field):
        idx = col_map.get(field)
        if idx is None or idx >= len(row):
            return ""
        v = row[idx]
        return "" if v is None else str(v).strip()

    entries = []
    for row in rows_raw[header_row_idx + 1:]:
        if row is None or all(v in (None, "") for v in row):
            continue
        material = _cell(row, "material")
        if not material:
            continue
        entries.append({
            "material":    material,
            "description": _cell(row, "description"),
            "amount":      _cell(row, "amount"),
            "currency":    _cell(row, "currency"),
            "per_qty":     _cell(row, "per_qty"),
            "uom":         _cell(row, "uom"),
            "valid_from":  _cell(row, "valid_from"),
            "valid_to":    _cell(row, "valid_to"),
            "sales_org":   _cell(row, "sales_org"),
            "plant":       _cell(row, "plant"),
        })

    return {
        "header_row": header_row_idx,
        "columns_found": sorted(col_map.keys()),
        "rows_total": len(rows_raw) - header_row_idx - 1,
        "entries": entries,
    }


def import_entries(conn, entries, file_name, sales_org_hint="", plant_hint="",
                    valid_on_hint="", uploaded_by=""):
    """Ersetzt den kompletten Datenbestand durch die neu importierten Zeilen.
    Begruendung: ein VK13-Export ist eine Zeitpunkt-Momentaufnahme der
    aktuell gueltigen Konditionen, kein kumulierender Beleg-Log - ein
    erneuter Import soll den veralteten Stand ablösen, nicht doppeln."""
    now = datetime.utcnow().isoformat()
    conn.execute("DELETE FROM ic_pricing_entries")
    for e in entries:
        conn.execute(
            "INSERT INTO ic_pricing_entries "
            "(sales_org, plant, material, description, amount, currency, "
            " per_qty, uom, valid_from, valid_to, source_file, imported_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (e.get("sales_org") or sales_org_hint, e.get("plant") or plant_hint,
             e["material"], e.get("description", ""), e.get("amount", ""),
             e.get("currency", ""), e.get("per_qty", ""), e.get("uom", ""),
             e.get("valid_from", ""), e.get("valid_to", ""), file_name, now)
        )
    conn.execute(
        "INSERT INTO ic_pricing_imports "
        "(file_name, imported_at, row_count, sales_org, plant, valid_on, uploaded_by) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (file_name, now, len(entries), sales_org_hint, plant_hint, valid_on_hint, uploaded_by)
    )
    conn.commit()
    return len(entries)


def list_entries(conn, limit=500, offset=0, search=""):
    where = ""
    params = []
    if search:
        where = ("WHERE material LIKE ? OR description LIKE ? OR sales_org LIKE ? "
                 "OR plant LIKE ?")
        like = f"%{search}%"
        params = [like, like, like, like]
    cur = conn.execute(
        f"SELECT id, sales_org, plant, material, description, amount, currency, "
        f"per_qty, uom, valid_from, valid_to, source_file, imported_at "
        f"FROM ic_pricing_entries {where} ORDER BY material LIMIT ? OFFSET ?",
        params + [limit, offset]
    )
    cols = [d[0] for d in cur.description]
    rows = [dict(zip(cols, r)) for r in cur.fetchall()]
    total = conn.execute(
        f"SELECT COUNT(*) FROM ic_pricing_entries {where}", params
    ).fetchone()[0]
    return {"total": total, "rows": rows}


def get_last_import(conn):
    cur = conn.execute(
        "SELECT file_name, imported_at, row_count, sales_org, plant, valid_on "
        "FROM ic_pricing_imports ORDER BY id DESC LIMIT 1"
    )
    r = cur.fetchone()
    if not r:
        return None
    cols = [d[0] for d in cur.description]
    return dict(zip(cols, r))


def clear_all(conn):
    conn.execute("DELETE FROM ic_pricing_entries")
    conn.commit()


def _parse_sap_amount(s):
    """Parst SAP-Betragsformate robust: sowohl deutsches Format
    ("25.200,00" -> 25200.00) als auch englisches Format
    ("25,200.00" -> 25200.00). Bei nur einem Trennzeichen wird anhand der
    Nachkommastellen-Laenge entschieden. Gibt None zurueck wenn nicht
    parsebar (Zelle bleibt dann als Text im Export erhalten)."""
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    neg = False
    if s.endswith("-"):
        neg, s = True, s[:-1].strip()
    if s.startswith("-"):
        neg, s = True, s[1:].strip()
    s = s.replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        tail = s.split(",")[-1]
        if len(tail) == 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        v = float(s)
        return -v if neg else v
    except ValueError:
        return None


def export_to_excel(conn, sales_org="", plant="", valid_on=""):
    """Erzeugt eine formatierte Excel-Datei (openpyxl) mit den aktuell
    gespeicherten IC-Pricing-Konditionen, im selben visuellen Stil wie die
    uebrigen YCONN-Reports (vgl. ap_aging_export_excel in main.py)."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    HDR_FILL = PatternFill("solid", fgColor="1F4E79")
    HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
    TITLE_FONT = Font(bold=True, size=12)
    SUB_FONT = Font(size=10, color="555555")
    THIN = Side(style="thin", color="B0B0B0")
    CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    NUM_FMT = "#,##0.00"

    data = list_entries(conn, limit=100000)
    rows = data["rows"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IC-Pricing"

    ws.append(["Inter-Company Pricing (VK13 / PI01)"])
    ws.cell(1, 1).font = TITLE_FONT
    meta = []
    if sales_org:
        meta.append(f"Sales Org of Order: {sales_org}")
    if plant:
        meta.append(f"Plant: {plant}")
    if valid_on:
        meta.append(f"Valid On: {valid_on}")
    if meta:
        ws.append([" | ".join(meta)])
        ws.cell(ws.max_row, 1).font = SUB_FONT
    ws.append([f"Exportiert am {datetime.utcnow().strftime('%d.%m.%Y %H:%M')} UTC "
               f"- {len(rows)} Position(en)"])
    ws.cell(ws.max_row, 1).font = SUB_FONT
    ws.append([])

    header = ["Material", "Description", "Amount", "Currency", "per", "UoM",
               "Valid From", "Valid to", "Sales Org of Order", "Plant"]
    hdr_row = ws.max_row + 1
    for ci, h in enumerate(header, 1):
        c = ws.cell(hdr_row, ci, h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER

    for r in rows:
        dr = ws.max_row + 1
        ws.cell(dr, 1, r["material"]).border = CELL_BORDER
        ws.cell(dr, 2, r["description"]).border = CELL_BORDER
        amt_cell = ws.cell(dr, 3)
        amt_cell.border = CELL_BORDER
        amt_cell.alignment = Alignment(horizontal="right")
        parsed = _parse_sap_amount(r["amount"])
        if parsed is not None:
            amt_cell.value = parsed
            amt_cell.number_format = NUM_FMT
        else:
            amt_cell.value = r["amount"]
        ws.cell(dr, 4, r["currency"]).border = CELL_BORDER
        ws.cell(dr, 5, r["per_qty"]).border = CELL_BORDER
        ws.cell(dr, 6, r["uom"]).border = CELL_BORDER
        ws.cell(dr, 7, r["valid_from"]).border = CELL_BORDER
        ws.cell(dr, 8, r["valid_to"]).border = CELL_BORDER
        ws.cell(dr, 9, r["sales_org"]).border = CELL_BORDER
        ws.cell(dr, 10, r["plant"]).border = CELL_BORDER

    widths = [20, 42, 14, 10, 8, 8, 12, 12, 16, 10]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = f"A{hdr_row + 1}"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()
