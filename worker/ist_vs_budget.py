"""
ist_vs_budget.py — Ist (FC 6+6) vs Budget Vergleich je Gesellschaft und Monat
===============================================================================
Datenquellen:
  • 12_P&L_Reviews/<entity>/  — Fcst Review Dateien pro Gesellschaft
    Sheet "Forecast Overview (Bridge)": FC 6+6 vs 2026 Budget (FC12+0) annual
    Sheet "Forecast Bridge": EBITDA FC 6+6 und Budget 2026
  • Sales Master Excel  — monatliche Umsätze Jan–Dez
    (Jan–Jun = Ist, Jul–Dez = FC 6+6)

Hinweis:
  FC 6+6 = H1 2026 Ist-Zahlen + H2 2026 Forecast.
  Monatliches Budget = Jahresbudget ÷ 12 (gleichmäßige Verteilung als Näherung).
"""

from __future__ import annotations
import os
from pathlib import Path
from typing import Any

try:
    import openpyxl
except ImportError:
    openpyxl = None

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

def _data_dir() -> Path:
    base = os.getenv("LUCANET_DATA_PATH", r"C:\WF\sap-robots\data\Budget")
    return Path(base)

def _reviews_dir() -> Path:
    return _data_dir() / "12_P&L_Reviews"

def _sales_master_path() -> Path:
    return _data_dir() / "01_Sales" / "2026 Forecast 6+6 Master v1  input.xlsx"

# Entity code → (folder, preferred filename fragment)
ENTITY_MAP = {
    "0334-FRA": ("0334-FRA", "FRA"),
    "0435-GER": ("0435-GER", "GER"),
    "0436-CHN": ("0436-CHN", "CHN"),
    "0437-SKV": ("0437-SKV", "SKV"),
    "0438-KOR": ("0438-KOR", "KOR"),
    "0439-IND": ("0439-IND", "IND"),
    "0440-USA": ("0440-USA", "USA"),
}

ENTITY_LABELS = {
    "0334-FRA": "Frankreich (334)",
    "0435-GER": "Deutschland (435)",
    "0436-CHN": "China (436)",
    "0437-SKV": "Slowakei (437)",
    "0438-KOR": "Korea (438)",
    "0439-IND": "Indien (439)",
    "0440-USA": "USA (440)",
}

ENTITY_SHORT = {
    "0334-FRA": "FRA",
    "0435-GER": "GER",
    "0436-CHN": "CHN",
    "0437-SKV": "SVK",
    "0438-KOR": "KOR",
    "0439-IND": "IND",
    "0440-USA": "USA",
}

# SAP entity code → budget_engine entity key
ENTITY_SAP_TO_CODE = {
    "334": "0334-FRA",
    "435": "0435-GER",
    "436": "0436-CHN",
    "437": "0437-SKV",
    "438": "0438-KOR",
    "439": "0439-IND",
    "440": "0440-USA",
}

MONTHS = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun",
          "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]


# ---------------------------------------------------------------------------
# Entity Review Reader
# ---------------------------------------------------------------------------

def _find_review_file(folder: Path) -> Path | None:
    """Pick the most recent/preferred review file from an entity folder."""
    if not folder.exists():
        return None
    candidates = sorted(folder.glob("*.xlsx"), reverse=True)
    # Prefer PC / freeze / latest
    for c in candidates:
        name = c.name.lower()
        if "check" in name or "material" in name:
            continue
        return c
    return candidates[0] if candidates else None


def _fv(v) -> float:
    try:
        return float(v) if v is not None else 0.0
    except (ValueError, TypeError):
        return 0.0


def _read_entity_review(fpath: Path) -> dict:
    """
    Extract from Forecast Overview (Bridge) sheet:
      - Revenues FC6+6 and Budget (row where P3='Revenues')
      - External revenue total
      - Intercompany total
    Extract from Forecast Bridge sheet:
      - Budget EBITDA (row 5) and FC6+6 EBITDA (row 14)
    Returns dict with fc6p6 and budget sub-dicts.
    """
    result = {
        "fc6p6": {
            "revenues": 0.0, "ext_revenue": 0.0, "ic_revenue": 0.0,
            "ebitda": 0.0, "net_income": 0.0,
        },
        "budget": {
            "revenues": 0.0, "ext_revenue": 0.0, "ic_revenue": 0.0,
            "ebitda": 0.0, "net_income": 0.0,
        },
        "entity_name": "",
        "currency": "EUR",
    }
    if openpyxl is None or not fpath.exists():
        return result

    try:
        wb = openpyxl.load_workbook(str(fpath), data_only=True)
    except Exception:
        return result

    # ── Forecast Overview (Bridge) ──────────────────────────────────────────
    if "Forecast Overview (Bridge)" in wb.sheetnames:
        ws = wb["Forecast Overview (Bridge)"]

        # Read entity name and currency
        result["entity_name"] = str(ws.cell(6, 5).value or "")
        result["currency"] = str(ws.cell(7, 5).value or "EUR")

        # Find FC 6+6 and Budget columns for year 2026
        fc66_col, bud_col = None, None
        for c in range(1, ws.max_column + 1):
            yr = ws.cell(10, c).value
            lvl = ws.cell(11, c).value
            if yr == 2026:
                if lvl == "2026 FC 6+6" and fc66_col is None:
                    fc66_col = c
                elif lvl == "2026 Budget (FC12+0)" and bud_col is None:
                    bud_col = c

        if fc66_col and bud_col:
            rev_done = ic_done = ext_done = False
            for r in range(12, ws.max_row + 1):
                p3 = ws.cell(r, 5).value
                if p3 is None:
                    continue
                p3s = str(p3).strip()

                if p3s == "Revenues" and not rev_done:
                    result["fc6p6"]["revenues"] = _fv(ws.cell(r, fc66_col).value)
                    result["budget"]["revenues"] = _fv(ws.cell(r, bud_col).value)
                    rev_done = True

                elif p3s == "External revenue" and not ext_done:
                    result["fc6p6"]["ext_revenue"] = _fv(ws.cell(r, fc66_col).value)
                    result["budget"]["ext_revenue"] = _fv(ws.cell(r, bud_col).value)
                    ext_done = True

                elif p3s == "Intercompany" and not ic_done:
                    result["fc6p6"]["ic_revenue"] = _fv(ws.cell(r, fc66_col).value)
                    result["budget"]["ic_revenue"] = _fv(ws.cell(r, bud_col).value)
                    ic_done = True

                if rev_done and ext_done and ic_done:
                    break

    # ── Forecast Bridge ─────────────────────────────────────────────────────
    if "Forecast Bridge" in wb.sheetnames:
        ws2 = wb["Forecast Bridge"]
        # Row 5: Budget EBITDA in col 3; Row 14: FC 6+6 EBITDA in col 3
        for r in range(1, min(40, ws2.max_row + 1)):
            label = ws2.cell(r, 1).value
            metric = ws2.cell(r, 2).value
            if label == "2026 Budget (FC12+0)" and str(metric or "").strip() == "EBITDA":
                result["budget"]["ebitda"] = _fv(ws2.cell(r, 3).value)
            elif label == "2026 FC 6+6" and str(metric or "").strip() == "EBITDA":
                result["fc6p6"]["ebitda"] = _fv(ws2.cell(r, 3).value)

    wb.close()
    return result


# ---------------------------------------------------------------------------
# Sales Master monthly reader
# ---------------------------------------------------------------------------

def _read_monthly_sales(entity_col_map: dict[str, int]) -> dict[str, list[float]]:
    """
    Read monthly revenues per entity from Sales Master.
    Returns {entity_code: [m1..m12]} in EUR.
    The Sales Master sheet has:
      Row 1: headers  Col A=entity_code, then monthly cols Jan=3..Dec=14 (approx)
    Returns zeroed lists if file not found.
    """
    result: dict[str, list[float]] = {k: [0.0] * 12 for k in ENTITY_MAP}

    fpath = _sales_master_path()
    if not fpath.exists() or openpyxl is None:
        return result

    try:
        wb = openpyxl.load_workbook(str(fpath), data_only=True, read_only=True)
    except Exception:
        return result

    # Try to find the consolidated sheet
    target_sheet = None
    for name in wb.sheetnames:
        nl = name.lower()
        if "consol" in nl or "summary" in nl or "total" in nl or "consolidation" in nl:
            target_sheet = name
            break
    if not target_sheet:
        target_sheet = wb.sheetnames[0]

    ws = wb[target_sheet]
    try:
        # Detect header row and entity/month columns
        header_row = None
        entity_col = None
        month_cols = {}  # month_index (0-based) -> col_index (1-based)

        for r_idx, row in enumerate(ws.iter_rows(max_row=10, values_only=True), 1):
            for c_idx, val in enumerate(row, 1):
                if val is None:
                    continue
                s = str(val).strip().upper()
                if s in ("ENTITY", "ENTITÄT", "ENTITY CODE", "COMP", "BUKRS"):
                    entity_col = c_idx
                    header_row = r_idx
                # Month detection
                for m_i, m_name in enumerate(["JAN", "FEB", "MAR", "MÄR", "APR", "MAI", "MAY",
                                               "JUN", "JUL", "AUG", "SEP", "OKT", "OCT",
                                               "NOV", "DEZ", "DEC"]):
                    if s.startswith(m_name):
                        canonical = {0: 0, 1: 1, 2: 2, 3: 2, 4: 3, 5: 4, 6: 4,
                                     7: 5, 8: 6, 9: 7, 10: 8, 11: 9, 12: 9, 13: 10,
                                     14: 11, 15: 11}[m_i]
                        if canonical not in month_cols:
                            month_cols[canonical] = c_idx

        if header_row and entity_col and month_cols:
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                ent_val = str(row[entity_col - 1] or "").strip()
                ent_code = ENTITY_SAP_TO_CODE.get(ent_val)
                if not ent_code:
                    continue
                for m_idx, c_idx in month_cols.items():
                    v = _fv(row[c_idx - 1])
                    result[ent_code][m_idx] += v
    except Exception:
        pass

    wb.close()
    return result


# ---------------------------------------------------------------------------
# Main public function
# ---------------------------------------------------------------------------

def get_ist_vs_budget() -> dict[str, Any]:
    """
    Returns structured Ist vs Budget comparison data.

    Schema:
    {
      "entities": [
        {
          "code": "0435-GER",
          "label": "Deutschland (435)",
          "short": "GER",
          "currency": "EUR",
          "entity_name": "435 DE",
          "fc6p6": { revenues, ext_revenue, ic_revenue, ebitda, net_income },
          "budget": { ... },
          "variance": { ... },  # fc6p6 - budget
          "variance_pct": { ... },  # (fc6p6 - budget) / |budget| * 100
          "file_found": true
        }, ...
      ],
      "totals": { "fc6p6": {...}, "budget": {...}, "variance": {...} },
      "monthly": {
        "entity": {
          "0435-GER": [m1..m12],   # FC6+6 monthly revenues (Ist Jan-Jun, FC Jul-Dez)
          ...
        },
        "budget_monthly": {
          "0435-GER": [m1..m12],   # Annual budget / 12
          ...
        },
        "konzern": [m1..m12],      # Sum all entities
        "konzern_budget": [m1..m12]
      },
      "months": ["Jan","Feb",...,"Dez"],
      "note": "..."
    }
    """
    rdir = _reviews_dir()
    entities_out = []
    totals_fc = {k: 0.0 for k in ["revenues", "ext_revenue", "ic_revenue", "ebitda"]}
    totals_bud = {k: 0.0 for k in ["revenues", "ext_revenue", "ic_revenue", "ebitda"]}

    for code, (folder_name, _) in ENTITY_MAP.items():
        folder = rdir / folder_name
        fpath = _find_review_file(folder)
        file_found = fpath is not None and fpath.exists()

        if file_found:
            data = _read_entity_review(fpath)
        else:
            data = {
                "fc6p6": {k: 0.0 for k in ["revenues", "ext_revenue", "ic_revenue", "ebitda"]},
                "budget": {k: 0.0 for k in ["revenues", "ext_revenue", "ic_revenue", "ebitda"]},
                "entity_name": ENTITY_SHORT[code], "currency": "EUR",
            }

        fc = data["fc6p6"]
        bud = data["budget"]

        var = {k: fc.get(k, 0.0) - bud.get(k, 0.0) for k in fc}

        def _pct(fc_v, bud_v):
            if bud_v and abs(bud_v) > 0.01:
                return round((fc_v - bud_v) / abs(bud_v) * 100, 1)
            return None

        var_pct = {k: _pct(fc.get(k, 0.0), bud.get(k, 0.0)) for k in fc}

        for k in totals_fc:
            totals_fc[k] += fc.get(k, 0.0)
            totals_bud[k] += bud.get(k, 0.0)

        entities_out.append({
            "code": code,
            "label": ENTITY_LABELS[code],
            "short": ENTITY_SHORT[code],
            "currency": data["currency"],
            "entity_name": data["entity_name"],
            "fc6p6": fc,
            "budget": bud,
            "variance": var,
            "variance_pct": var_pct,
            "file_found": file_found,
            "file_path": str(fpath) if file_found else None,
        })

    totals_var = {k: totals_fc[k] - totals_bud[k] for k in totals_fc}
    totals_var_pct = {
        k: round((totals_fc[k] - totals_bud[k]) / abs(totals_bud[k]) * 100, 1)
        if totals_bud[k] else None
        for k in totals_fc
    }

    # Monthly sales data
    monthly_entity: dict[str, list[float]] = {k: [0.0] * 12 for k in ENTITY_MAP}
    monthly_budget: dict[str, list[float]] = {}

    # Build monthly budget as annual / 12
    for ent in entities_out:
        code = ent["code"]
        annual_bud = ent["budget"].get("revenues", 0.0)
        monthly_budget[code] = [round(annual_bud / 12, 2)] * 12

    # Try to read actual monthly from Sales Master
    try:
        monthly_entity = _read_monthly_sales({})
    except Exception:
        pass  # Keep zeros if reading fails

    # If monthly entity is all zeros, fall back to annual / 12 for FC6+6 too
    any_nonzero = any(any(v > 0 for v in vals) for vals in monthly_entity.values())
    if not any_nonzero:
        for ent in entities_out:
            code = ent["code"]
            annual_fc = ent["fc6p6"].get("revenues", 0.0)
            monthly_entity[code] = [round(annual_fc / 12, 2)] * 12

    # Konzern monthly sums
    konzern_monthly = [
        sum(monthly_entity[code][m] for code in ENTITY_MAP)
        for m in range(12)
    ]
    konzern_budget_monthly = [
        sum(monthly_budget[code][m] for code in ENTITY_MAP)
        for m in range(12)
    ]

    return {
        "entities": entities_out,
        "totals": {
            "fc6p6": totals_fc,
            "budget": totals_bud,
            "variance": totals_var,
            "variance_pct": totals_var_pct,
        },
        "monthly": {
            "entity": monthly_entity,
            "budget_monthly": monthly_budget,
            "konzern": konzern_monthly,
            "konzern_budget": konzern_budget_monthly,
        },
        "months": MONTHS,
        "note": (
            "FC 6+6 = H1 2026 Ist-Zahlen (Jan–Jun) + H2 2026 Forecast (Jul–Dez). "
            "Budget = 2026 Budget (FC12+0). "
            "Monatliches Budget = Jahresbudget ÷ 12 (gleichmäßige Verteilung)."
        ),
    }
