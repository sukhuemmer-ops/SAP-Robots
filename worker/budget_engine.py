"""
YCONN Budget Engine — FC 6+6 2026
Liest die Quelldaten aus data/, berechnet EUR-Aggregationen,
generiert LucaNet DataBook (Excel) und stellt einen Upload-Client bereit.
"""

import os, json, logging
from pathlib import Path
from datetime import datetime, date
from typing import Optional
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

log = logging.getLogger("budget_engine")

# ─── Pfade ────────────────────────────────────────────────────────────────────
DATA_PATH = Path(os.getenv("LUCANET_DATA_PATH", r"C:\WF\sap-robots\data\Budget"))

# ─── Entity-Mapping ───────────────────────────────────────────────────────────
ENTITY_MAP = {
    "0334 - France":             {"code": "334", "name": "334 FRA", "currency": "EUR", "ln_oid": "2503860"},
    "C199 - China":              {"code": "436", "name": "436 CHN", "currency": "CNY", "ln_oid": "2503858"},
    "C095 - Slovakia":           {"code": "437", "name": "437 SVK", "currency": "EUR", "ln_oid": "2503859"},
    "C060 - Slovakia":           {"code": "437", "name": "437 SVK", "currency": "EUR", "ln_oid": "2503859"},
    "C042 - India":              {"code": "439", "name": "439 IND", "currency": "INR", "ln_oid": "2503861"},
    "C074 - Korea":              {"code": "438", "name": "438 KOR", "currency": "KRW", "ln_oid": "2503862"},
    "C051 - US":                 {"code": "440", "name": "440 USA", "currency": "USD", "ln_oid": "2503863"},
    "CATENSYS Germany /co SVK":  {"code": "435", "name": "435 DE",  "currency": "EUR", "ln_oid": "2407661"},
    "D181 - Germany":            {"code": "435", "name": "435 DE",  "currency": "EUR", "ln_oid": "2407661"},
}

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

MONTH_ENDS = ["2026-01-31", "2026-02-28", "2026-03-31", "2026-04-30",
              "2026-05-31", "2026-06-30", "2026-07-31", "2026-08-31",
              "2026-09-30", "2026-10-31", "2026-11-30", "2026-12-31"]

# Column indices in Sales Master DATA sheet (0-based, row 3 = header at i=2)
COL = {
    "index":      1,
    "source":     2,
    "sales_org":  3,
    "mat_sap":    4,
    "mat_max":    5,
    "type":       6,
    "customer_nr":11,
    "cust_country":13,
    "cust_name":  14,
    "currency":   16,
    "amount_lc":  17,
    "price":      20,
    "manager":    21,
    "ic_index":   28,
    # Monthly volumes: 29-40  (Jan-Dec Y'26V)
    # Monthly prices:  43-54  (Jan-Dec Y'26P)
    "vol_start":  29,
    "prc_start":  43,
    "total_vol":  41,
}

# ─── FX Rates ─────────────────────────────────────────────────────────────────
def load_fx_rates() -> dict:
    """Gibt FX-Raten zurück: {SourceCurrency: avg_rate_to_EUR}"""
    fx_file = DATA_PATH / "00_Premisses_Timeline_Lucanet Setup" / \
              "2026_05_27_FX Rates for Forecast 6+6_2026.xlsx"
    rates = {"EUR": 1.0}
    if not fx_file.exists():
        log.warning("FX-Datei nicht gefunden: %s", fx_file)
        return rates
    try:
        wb = openpyxl.load_workbook(str(fx_file), read_only=True, data_only=True)
        ws = wb["Wechselkurse"]
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0: continue  # header
            if not row[3]: continue
            src = str(row[3]).strip()
            tgt = str(row[4]).strip() if row[4] else ""
            avg = row[6]
            if tgt == "EUR" and avg:
                try:
                    rates[src] = float(avg)
                except (ValueError, TypeError):
                    pass
        wb.close()
    except Exception as e:
        log.error("FX-Fehler: %s", e)
    return rates


# ─── Sales Master ─────────────────────────────────────────────────────────────
def load_sales_data(fx: dict) -> dict:
    """
    Liest das Sales Master Excel.
    Gibt zurück: {
        'rows': [...],           # alle Detailzeilen als dict
        'by_entity': {...},      # Aggregat je Entität
        'by_customer': {...},    # Aggregat je Kunde
        'by_material': {...},    # Aggregat je Material
        'totals': {...},         # Gesamttotale
        'kpis': {...}
    }
    """
    sales_file = DATA_PATH / "01_Sales" / "2026 Forecast 6+6 Master v1  input.xlsx"
    if not sales_file.exists():
        # Fallback: freezed version
        sales_file = DATA_PATH / "01_Sales" / "2026 Forecast 6+6 Master v1  input_freezed19062026.xlsx"
    if not sales_file.exists():
        return {"error": f"Sales-Datei nicht gefunden in {DATA_PATH / '01_Sales'}"}

    rows = []
    by_entity = {}
    by_customer = {}
    by_material = {}
    currencies = set()

    try:
        wb = openpyxl.load_workbook(str(sales_file), read_only=True, data_only=True)
        ws = wb["DATA"]

        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i < 3: continue  # skip rows 0-2 (junk + check headers + col names)
            if not row[COL["sales_org"]]: continue

            sales_org  = str(row[COL["sales_org"]]).strip()
            mat_sap    = str(row[COL["mat_sap"]] or "").strip()
            cust_nr    = str(row[COL["customer_nr"]] or "").strip()
            cust_name  = str(row[COL["cust_name"]] or "").strip()
            cust_cc    = str(row[COL["cust_country"]] or "").strip()
            currency   = str(row[COL["currency"]] or "EUR").strip()
            price      = float(row[COL["price"]] or 0) if row[COL["price"]] else 0
            ic_index   = row[COL["ic_index"]]

            # Monthly volumes
            monthly_vol = []
            for m in range(12):
                v = row[COL["vol_start"] + m]
                try:
                    monthly_vol.append(float(v) if v else 0)
                except (ValueError, TypeError):
                    monthly_vol.append(0)

            # Monthly prices (if available, otherwise use static price)
            monthly_prc = []
            for m in range(12):
                p = row[COL["prc_start"] + m] if len(row) > COL["prc_start"] + m else None
                try:
                    monthly_prc.append(float(p) if p else price)
                except (ValueError, TypeError):
                    monthly_prc.append(price)  # Fallback bei #N/A

            # Revenue in local currency per month
            rev_lc  = [monthly_vol[m] * monthly_prc[m] for m in range(12)]
            total_lc = sum(rev_lc)

            # Convert to EUR
            fx_rate = fx.get(currency, 1.0)
            rev_eur = [v * fx_rate for v in rev_lc]
            total_eur = sum(rev_eur)

            entity = ENTITY_MAP.get(sales_org, {"code": "???", "name": sales_org, "currency": currency})
            entity_code = entity["code"]
            is_ic = bool(ic_index and ic_index != 0)
            currencies.add(currency)

            row_data = {
                "sales_org": sales_org,
                "entity": entity_code,
                "entity_name": entity["name"],
                "mat_sap": mat_sap,
                "cust_nr": cust_nr,
                "cust_name": cust_name,
                "cust_country": cust_cc,
                "currency": currency,
                "fx_rate": fx_rate,
                "price": price,
                "is_ic": is_ic,
                "monthly_vol": monthly_vol,
                "monthly_rev_lc": rev_lc,
                "monthly_rev_eur": rev_eur,
                "total_lc": total_lc,
                "total_eur": total_eur,
                "total_vol": sum(monthly_vol),
            }
            rows.append(row_data)

            # Aggregate by entity
            if entity_code not in by_entity:
                by_entity[entity_code] = {
                    "name": entity["name"], "currency": currency,
                    "total_eur": 0, "ic_eur": 0, "ext_eur": 0,
                    "monthly_eur": [0]*12, "rows": 0
                }
            be = by_entity[entity_code]
            be["total_eur"] += total_eur
            be["rows"] += 1
            if is_ic:
                be["ic_eur"] += total_eur
            else:
                be["ext_eur"] += total_eur
            for m in range(12):
                be["monthly_eur"][m] += rev_eur[m]

            # Aggregate by customer
            ck = f"{cust_nr}|{cust_name[:30]}"
            if ck not in by_customer:
                by_customer[ck] = {"nr": cust_nr, "name": cust_name, "country": cust_cc,
                                   "total_eur": 0, "currency": currency}
            by_customer[ck]["total_eur"] += total_eur

            # Aggregate by material
            if mat_sap not in by_material:
                by_material[mat_sap] = {"mat": mat_sap, "total_eur": 0, "total_vol": 0}
            by_material[mat_sap]["total_eur"] += total_eur
            by_material[mat_sap]["total_vol"] += sum(monthly_vol)

        wb.close()
    except Exception as e:
        log.error("Sales-Ladefehler: %s", e, exc_info=True)
        return {"error": str(e)}

    total_eur = sum(r["total_eur"] for r in rows)
    ic_eur    = sum(r["total_eur"] for r in rows if r["is_ic"])
    ext_eur   = total_eur - ic_eur

    # Top customers / materials for KPI
    top_cust = sorted(by_customer.values(), key=lambda x: -x["total_eur"])[:10]
    top_mat  = sorted(by_material.values(), key=lambda x: -x["total_eur"])[:10]

    monthly_total = [0]*12
    for r in rows:
        for m in range(12):
            monthly_total[m] += r["monthly_rev_eur"][m]

    # Volume-Lookup je Material × Sales Org (für korrekte Material-Cost-Zuordnung)
    by_mat_org: dict = {}
    for r in rows:
        key = (r["mat_sap"], r["sales_org"])
        by_mat_org[key] = by_mat_org.get(key, 0) + r["total_vol"]

    return {
        "rows": rows,
        "by_entity": by_entity,
        "by_customer": by_customer,
        "by_material": by_material,
        "by_mat_org": by_mat_org,     # (mat_sap, sales_org) -> annual_volume
        "top_customers": top_cust,
        "top_materials": top_mat,
        "totals": {
            "total_eur": total_eur,
            "ic_eur": ic_eur,
            "ext_eur": ext_eur,
            "row_count": len(rows),
        },
        "monthly_total_eur": monthly_total,
        "currencies": sorted(currencies),
        "kpis": {
            "total_eur":  round(total_eur, 0),
            "ic_eur":     round(ic_eur, 0),
            "ext_eur":    round(ext_eur, 0),
            "ic_pct":     round(ic_eur / total_eur * 100, 1) if total_eur else 0,
            "n_customers": len(by_customer),
            "n_materials": len(by_material),
            "n_entities":  len(by_entity),
            "n_rows":      len(rows),
        },
    }


# ─── Material Cost ─────────────────────────────────────────────────────────────
def load_material_cost(fx: dict, sales_vol_by_mat: dict | None = None) -> dict:
    """
    Liest das konsolidierte Material-Cost-File.
    Volumina werden aus sales_vol_by_mat (Sales Master) genommen —
    das ist zuverlässiger als die "No plan"-Spalte im Material-File.
    Falls keine Sales-Volumina übergeben werden, fällt die Funktion
    auf die "No plan"-Spalte zurück.
    """
    mat_file = DATA_PATH / "02_IC-Sales_and_Material" / \
               "2026 6+6-MaterialCost-CONSOLIDATED.xlsx"
    if not mat_file.exists():
        return {"error": "Material-Consolidated nicht gefunden"}

    rows = []
    by_entity = {}
    try:
        wb = openpyxl.load_workbook(str(mat_file), read_only=True, data_only=True)
        ws = wb["DATA"]
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i < 2: continue          # Zeile 0 = Leerzeile, Zeile 1 = Header
            if not row[0]: continue

            # col[0]=Index, col[1]=IC Index, col[2]=Sales Org, col[3]=No plan (Volumen)
            # col[4]=SAP Mat, col[5]=MAX Mat, col[6]=Type, col[7]=Planner
            # col[8]=Dir MatTotal (cost/unit in local FX), col[9]=local Fx
            # col[10]=Dir Mat Schaeffler (Schaeffler-share/unit)
            try:
                sales_org   = str(row[2] or "").strip()
                mat_sap     = str(row[4] or "").strip()
                if not mat_sap:   # Zeilen ohne SAP-Materialnummer überspringen
                    continue
                try:
                    mat_total   = float(row[8]) if row[8] else 0
                except (ValueError, TypeError):
                    mat_total = 0
                local_fx    = str(row[9] or "EUR").strip()
                try:
                    mat_schaefl = float(row[10]) if row[10] else 0
                except (ValueError, TypeError):
                    mat_schaefl = 0

                # Volumen: bevorzuge Sales-Master-Volumina (korrekte FC-Grundlage)
                # Lookup: erst (mat, sales_org), dann nur mat, dann "No plan"-Spalte
                if sales_vol_by_mat:
                    volume = (sales_vol_by_mat.get((mat_sap, sales_org), 0) or
                              sales_vol_by_mat.get(mat_sap, 0))
                else:
                    # Fallback: "No plan"-Spalte
                    try:
                        volume = float(row[3]) if row[3] else 0
                    except (ValueError, TypeError):
                        volume = 0

                fx_rate = fx.get(local_fx, 1.0)
                mat_eur = mat_total * volume * fx_rate
                sch_eur = mat_schaefl * volume * fx_rate

                entity = ENTITY_MAP.get(sales_org, {"code": "???", "name": sales_org})
                entity_code = entity["code"]

                rows.append({
                    "entity": entity_code,
                    "entity_name": entity["name"],
                    "mat_sap": mat_sap,
                    "local_currency": local_fx,
                    "mat_total_pu": mat_total,
                    "mat_schaeffler_pu": mat_schaefl,
                    "volume": volume,
                    "mat_eur_total": mat_eur,
                    "schaeffler_eur": sch_eur,
                    "schaeffler_pct": (mat_schaefl / mat_total * 100) if mat_total else 0,
                })

                if entity_code not in by_entity:
                    by_entity[entity_code] = {"total_eur": 0, "schaeffler_eur": 0, "rows": 0}
                by_entity[entity_code]["total_eur"]     += mat_eur
                by_entity[entity_code]["schaeffler_eur"] += sch_eur
                by_entity[entity_code]["rows"]           += 1
            except (TypeError, ValueError):
                continue
        wb.close()
    except Exception as e:
        log.error("Material-Ladefehler: %s", e, exc_info=True)
        return {"error": str(e)}

    total_mat = sum(r["mat_eur_total"] for r in rows)
    total_sch = sum(r["schaeffler_eur"] for r in rows)
    return {
        "rows": rows,
        "by_entity": by_entity,
        "totals": {
            "mat_eur": round(total_mat, 0),
            "schaeffler_eur": round(total_sch, 0),
            "schaeffler_pct": round(total_sch / total_mat * 100, 1) if total_mat else 0,
            "n_materials": len(set(r["mat_sap"] for r in rows)),
        }
    }


# ─── Budget Summary (API-Einstiegspunkt) ─────────────────────────────────────
def get_budget_summary() -> dict:
    """Hauptfunktion: Alle Daten laden, KPIs berechnen, zurückgeben."""
    fx = load_fx_rates()
    sales = load_sales_data(fx)
    # Volumina aus Sales Master an Material-Engine übergeben (korrekte FC-Basis)
    sales_vol_by_mat = {m: d["total_vol"] for m, d in sales.get("by_material", {}).items()}                        if "by_material" in sales else None
    material = load_material_cost(fx, sales_vol_by_mat)

    if "error" in sales:
        return {"ok": False, "error": sales["error"]}

    sales_eur = sales["kpis"]["total_eur"]
    mat_eur   = material.get("totals", {}).get("mat_eur", 0)
    ic_eur    = sales["kpis"]["ic_eur"]

    # Material-Quote (Umsatz-Kostenquote)
    mat_pct = round(mat_eur / sales_eur * 100, 1) if sales_eur else 0
    # Schaeffler-Anteil
    sch_pct = material.get("totals", {}).get("schaeffler_pct", 0)

    return {
        "ok": True,
        "datenebene": "2026 FC 6+6",
        "generated_at": datetime.now().isoformat(),
        "fx_rates": fx,
        "kpis": {
            **sales["kpis"],
            "mat_eur":     round(mat_eur, 0),
            "mat_pct":     mat_pct,
            "sch_pct":     sch_pct,
            "gross_profit_eur": round(sales_eur - mat_eur, 0),
        },
        "sales": {
            "by_entity":  sales["by_entity"],
            "by_customer": {k: v for k, v in list(sales["by_customer"].items())[:50]},
            "top_customers": sales["top_customers"],
            "top_materials": sales["top_materials"],
            "monthly_total_eur": sales["monthly_total_eur"],
            "currencies": sales["currencies"],
        },
        "material": {
            "by_entity": material.get("by_entity", {}),
            "totals":    material.get("totals", {}),
        },
        "entities": {k: v for k, v in sales["by_entity"].items()},
    }


# ─── LucaNet DataBook Generator ──────────────────────────────────────────────
LN_ENTITY_OIDS = {
    "334": "2503860", "435": "2407661", "436": "2503858",
    "437": "2503859", "438": "2503862", "439": "2503861",
    "440": "2503863",
}

def _ln_url(oid: str) -> str:
    db = os.getenv("LUCANET_DB", "catensys")
    return f"ln:goto/LNFC/{db}?oid={oid}"


def generate_lucanet_databook(sales_data: dict, material_data: dict,
                               datenebene: str = "2026 FC 6+6") -> bytes:
    """
    Generiert ein LucaNet DataBook Excel mit:
      - Blatt 'FX Rates'
      - Blatt '1_Sales_Extern' (Umsatz je Entität + Kunde)
      - Blatt '2_IC_Sales' (IC-Umsatz intern)
      - Blatt '3_Material' (Materialverbrauch-Struktur)
      - Blatt 'Summary'
    """
    wb = Workbook()
    wb.remove(wb.active)

    # ── Styles ──
    hdr_font   = Font(bold=True, size=10, name="Arial")
    ln_font    = Font(bold=True, size=10, name="Arial", color="FFFFFF")
    ln_fill    = PatternFill("solid", fgColor="1F4E79")
    amber_fill = PatternFill("solid", fgColor="FFC000")
    grey_fill  = PatternFill("solid", fgColor="D9D9D9")
    green_fill = PatternFill("solid", fgColor="E2EFDA")
    center     = Alignment(horizontal="center", vertical="center")
    right      = Alignment(horizontal="right")
    thin       = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    def write_ln_header(ws, name: str, entity_code: str, entity_name: str,
                         bewertungsebene: str = "SAP"):
        """Schreibt den Standard-LucaNet-DataBook-Header."""
        oid = LN_ENTITY_OIDS.get(entity_code, "2503853")
        ws["A1"] = "LucaNet"
        ws["A1"].font = ln_font; ws["A1"].fill = ln_fill

        data = [
            ("Name",               name),
            ("Datenebene",         datenebene),
            ("Bewertungsebene",    bewertungsebene),
            ("Transaktionswährung","EUR"),
            ("Buchungskreis",      _ln_url(oid)),
            ("Faktor",             "1"),
            ("Spaltendefinition",  "Konto"),
        ]
        for r, (label, val) in enumerate(data, start=2):
            ws.cell(r, 1).value = label
            ws.cell(r, 2).value = val
            ws.cell(r, 1).font  = hdr_font
        # Spaltendefinition extras
        ws.cell(9, 3).value = "Partner"
        ws.cell(9, 5).value = "Kostenstelle"
        ws.cell(9, 9).value = "Transaktionswährung"

        # Buchungsdatum row (row 10)
        ws.cell(10, 1).value = "Buchungsdatum"
        for m, d in enumerate(MONTH_ENDS, start=12):
            ws.cell(10, m).value = d

        # Periodizität row (row 11)
        ws.cell(11, 1).value = "Periodizität"
        for m in range(12):
            ws.cell(11, 12 + m).value = "M"

        # Column headers
        hdrs = ["", "Konto", "Partner", "Gruppe.KST", "Entität.KST",
                "", "Plantyp", "", "Bezeichnung", "Währung", "", ""] + MONTHS
        for c, h in enumerate(hdrs, start=1):
            cell = ws.cell(12, c)
            cell.value = h; cell.font = hdr_font
            cell.fill  = grey_fill; cell.alignment = center
        return 13  # next data row

    # ── 1. Sales Extern ──────────────────────────────────────────────────────
    ws1 = wb.create_sheet("1_Sales_Extern")
    write_ln_header(ws1, f"{datenebene} – Umsatz extern", "435",
                    "Catensys Group", "SAP")

    # Aggregate external (non-IC) by entity × customer
    row_idx = 13
    by_ent_cust: dict = {}
    for r in (sales_data.get("rows") or []):
        if r["is_ic"]: continue
        key = (r["entity"], r["cust_nr"], r["cust_name"][:30], r["currency"])
        if key not in by_ent_cust:
            by_ent_cust[key] = {"monthly": [0]*12, "total": 0, "entity_name": r["entity_name"]}
        for m in range(12):
            by_ent_cust[key]["monthly"][m] += r["monthly_rev_eur"][m]
        by_ent_cust[key]["total"] += r["total_eur"]

    for (ent, cust_nr, cust_name, curr), vals in sorted(
            by_ent_cust.items(), key=lambda x: -x[1]["total"]):
        oid = LN_ENTITY_OIDS.get(ent, "2503853")
        entity_kst = f"{ent} – {cust_name}"
        ws1.cell(row_idx, 2).value  = "P-Net Sales extern"
        ws1.cell(row_idx, 3).value  = ""
        ws1.cell(row_idx, 4).value  = f"{ent}.{cust_nr}"
        ws1.cell(row_idx, 5).value  = entity_kst
        ws1.cell(row_idx, 7).value  = "GuV"
        ws1.cell(row_idx, 9).value  = cust_name
        ws1.cell(row_idx, 10).value = "EUR"
        for m, v in enumerate(vals["monthly"]):
            ws1.cell(row_idx, 12 + m).value = round(v, 2)
        if vals["total"] > 0:
            ws1.cell(row_idx, 10).fill = green_fill
        row_idx += 1

    # Totals row
    ws1.cell(row_idx, 9).value = "TOTAL EXTERN"
    ws1.cell(row_idx, 9).font  = Font(bold=True)
    for m in range(12):
        col = 12 + m
        ws1.cell(row_idx, col).value = \
            sum(ws1.cell(r, col).value or 0 for r in range(13, row_idx))
        ws1.cell(row_idx, col).font  = Font(bold=True)
        ws1.cell(row_idx, col).fill  = amber_fill
    ws1.column_dimensions["B"].width = 22
    ws1.column_dimensions["E"].width = 35

    # ── 2. IC Sales ───────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("2_IC_Sales")
    write_ln_header(ws2, f"{datenebene} – IC-Umsatz intern", "435", "Catensys Group", "SAP")
    row_idx2 = 13
    ic_by_ent: dict = {}
    for r in (sales_data.get("rows") or []):
        if not r["is_ic"]: continue
        key = (r["entity"], r["cust_nr"], r["cust_name"][:25])
        if key not in ic_by_ent:
            ic_by_ent[key] = {"monthly": [0]*12}
        for m in range(12):
            ic_by_ent[key]["monthly"][m] += r["monthly_rev_eur"][m]

    for (ent, cust_nr, cust_name), vals in ic_by_ent.items():
        ws2.cell(row_idx2, 2).value  = "P-Net Sales intern"
        ws2.cell(row_idx2, 3).value  = cust_name
        ws2.cell(row_idx2, 4).value  = f"{ent}.{cust_nr}"
        ws2.cell(row_idx2, 5).value  = f"{ent} – IC"
        ws2.cell(row_idx2, 7).value  = "GuV"
        ws2.cell(row_idx2, 9).value  = f"IC → {cust_name}"
        ws2.cell(row_idx2, 10).value = "EUR"
        for m, v in enumerate(vals["monthly"]):
            ws2.cell(row_idx2, 12 + m).value = round(v, 2)
        row_idx2 += 1
    ws2.column_dimensions["E"].width = 30

    # ── 3. Material ───────────────────────────────────────────────────────────
    ws3 = wb.create_sheet("3_Material")
    write_ln_header(ws3, f"{datenebene} – Materialverbrauch", "435", "Catensys Group", "SAP")
    row_idx3 = 13
    mat_rows = (material_data.get("rows") or [])
    # Group by entity (distribute annual total evenly across FC months 7-12, IST 1-6 = 0)
    mat_by_ent: dict = {}
    for r in mat_rows:
        ent = r["entity"]
        if ent not in mat_by_ent:
            mat_by_ent[ent] = {"eur": 0}
        mat_by_ent[ent]["eur"] += r["mat_eur_total"]

    for ent, vals in mat_by_ent.items():
        annual = vals["eur"]
        # 6+6: Jan-Jun = IST (0 for plan), Jul-Dec = Forecast (annual/2 / 6 each month)
        monthly = [0]*6 + [round(annual / 12, 2)]*6
        ws3.cell(row_idx3, 2).value  = "P-Material costs"
        ws3.cell(row_idx3, 4).value  = f"{ent}.0"
        ws3.cell(row_idx3, 5).value  = f"{ent} – Material"
        ws3.cell(row_idx3, 7).value  = "GuV"
        ws3.cell(row_idx3, 9).value  = f"Materialverbrauch {ent}"
        ws3.cell(row_idx3, 10).value = "EUR"
        for m, v in enumerate(monthly):
            ws3.cell(row_idx3, 12 + m).value = v
        row_idx3 += 1

    # ── 4. Summary ────────────────────────────────────────────────────────────
    ws4 = wb.create_sheet("Summary")
    ws4["A1"] = "Budget Summary — FC 6+6 2026"
    ws4["A1"].font = Font(bold=True, size=14, name="Arial")

    kpi_rows = [
        ("Datenebene", datenebene),
        ("Generiert am", datetime.now().strftime("%d.%m.%Y %H:%M")),
        ("", ""),
        ("KPI", "Wert (EUR)"),
    ]
    # Add entity data
    for ent_code, ent_data in (sales_data.get("by_entity") or {}).items():
        kpi_rows.append((f"Umsatz {ent_data['name']}", f"{round(ent_data['total_eur'],0):,.0f}"))

    kpi_rows.append(("", ""))
    kpi_rows.append(("TOTAL Umsatz EUR",
        f"{round(sum(e['total_eur'] for e in (sales_data.get('by_entity') or {}).values()),0):,.0f}"))

    for r, (label, val) in enumerate(kpi_rows, start=2):
        ws4.cell(r, 1).value = label
        ws4.cell(r, 2).value = val
        if label.startswith("KPI") or label.startswith("TOTAL"):
            ws4.cell(r, 1).font = Font(bold=True)
            ws4.cell(r, 2).font = Font(bold=True)
            ws4.cell(r, 1).fill = amber_fill
            ws4.cell(r, 2).fill = amber_fill

    ws4.column_dimensions["A"].width = 30
    ws4.column_dimensions["B"].width = 25

    # ── 5. FX Rates ───────────────────────────────────────────────────────────
    ws5 = wb.create_sheet("FX Rates")
    ws5["A1"] = "ExchangeRateTable"; ws5["B1"] = "DataLevel"
    ws5["C1"] = "Period"; ws5["D1"] = "SourceCurrency"
    ws5["E1"] = "TargetCurrency"; ws5["F1"] = "ClosingExchangeRate"
    ws5["G1"] = "AverageExchangeRate"
    for c in ["A","B","C","D","E","F","G"]:
        ws5[f"{c}1"].font = hdr_font; ws5[f"{c}1"].fill = grey_fill

    fx_rates = {
        "CNY": 0.121768567, "INR": 0.00957208, "KRW": 0.000586572,
        "USD": 0.861029792, "CAD": 0.614854894, "JPY": 0.005516937,
        "EUR": 1.0,
    }
    for rx, (src, rate) in enumerate(fx_rates.items(), start=2):
        if src == "EUR": continue
        ws5.cell(rx, 1).value = f"{src} -> EUR"
        ws5.cell(rx, 2).value = datenebene
        ws5.cell(rx, 3).value = "202607"
        ws5.cell(rx, 4).value = src
        ws5.cell(rx, 5).value = "EUR"
        ws5.cell(rx, 6).value = rate
        ws5.cell(rx, 7).value = rate

    # ── Adjust column widths ──
    for ws in [ws1, ws2, ws3]:
        for m, mon in enumerate(MONTHS, start=12):
            ws.column_dimensions[get_column_letter(m)].width = 12

    # ── Save to bytes ──
    import io
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─── LucaNet REST Upload ──────────────────────────────────────────────────────
def lucanet_upload(excel_bytes: bytes, filename: str = "lucanet_databook.xlsx") -> dict:
    """
    Versucht, das DataBook via LucaNet REST API hochzuladen.
    LucaNet Cloud: POST /api/core/databooks/import
    Returns: {ok: bool, message: str, detail: str}
    """
    try:
        import requests
    except ImportError:
        return {"ok": False, "message": "requests nicht installiert",
                "detail": "pip install requests --break-system-packages"}

    base_url  = os.getenv("LUCANET_URL", "").rstrip("/")
    user      = os.getenv("LUCANET_USER", "")
    password  = os.getenv("LUCANET_PASSWORD", "")
    db        = os.getenv("LUCANET_DB", "catensys")

    if not base_url:
        return {"ok": False, "message": "LUCANET_URL nicht konfiguriert"}

    session = requests.Session()
    session.verify = True

    # Step 1: Login
    try:
        login_url = f"{base_url}/api/core/auth/login"
        resp = session.post(login_url, json={"username": user, "password": password,
                                              "database": db}, timeout=15)
        if resp.status_code == 404:
            # Try alternative endpoint
            login_url = f"{base_url}/api/auth/login"
            resp = session.post(login_url, json={"username": user, "password": password}, timeout=15)

        if resp.status_code not in (200, 201):
            return {"ok": False, "message": f"Login fehlgeschlagen (HTTP {resp.status_code})",
                    "detail": resp.text[:300]}
        token = resp.json().get("token") or resp.json().get("access_token", "")
        if token:
            session.headers["Authorization"] = f"Bearer {token}"
    except Exception as e:
        return {"ok": False, "message": f"Login-Verbindungsfehler: {e}",
                "detail": "Prüfen Sie ob der LucaNet-Server erreichbar ist"}

    # Step 2: Upload DataBook
    try:
        upload_url = f"{base_url}/api/core/databooks/import"
        files = {"file": (filename, excel_bytes,
                          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}
        resp2 = session.post(upload_url, files=files, timeout=60)

        if resp2.status_code in (200, 201, 202):
            return {"ok": True, "message": "DataBook erfolgreich hochgeladen",
                    "detail": resp2.text[:200]}
        return {"ok": False, "message": f"Upload fehlgeschlagen (HTTP {resp2.status_code})",
                "detail": resp2.text[:300]}
    except Exception as e:
        return {"ok": False, "message": f"Upload-Fehler: {e}", "detail": str(e)}
