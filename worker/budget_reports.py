"""
budget_reports.py — LucaNet GuV / Bilanz / Cashflow reader
Reads the 9 exported LucaNet report Excel files and returns structured
financial statement data for display in budget.html.

File paths resolved via LUCANET_DATA_PATH / "12_P+L_Reviews" (see .env).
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

def _reports_dir() -> Path:
    base = os.getenv("LUCANET_DATA_PATH", r"C:\WF\sap-robots\data\Budget")
    return Path(base) / "12_P+L_Reviews"


# Entity column mapping (column index 1-based in the Excel)
ENTITY_COLS = {
    "Holding":  2,   # CATENSYS Holding GmbH
    "DE":       3,   # 435 DE
    "FRA":      4,   # 334 FRA
    "CHN":      5,   # 436 CHN
    "SVK":      6,   # 437 SVK
    "KOR":      7,   # 438 KOR
    "IND":      8,   # 439 IND
    "USA":      9,   # 440 USA
    "JPN":      10,  # 441 JPN
    "Summe":    11,  # Summe vor Konsolidierung
    "Konsol":   12,  # Konsolidierung
    "Konzern":  13,  # Konzernergebnis
}

ENTITY_LABELS = {
    "Holding": "Catensys Holding",
    "DE":      "Deutschland (435)",
    "FRA":     "Frankreich (334)",
    "CHN":     "China (436)",
    "SVK":     "Slowakei (437)",
    "KOR":     "Korea (438)",
    "IND":     "Indien (439)",
    "USA":     "USA (440)",
    "JPN":     "Japan (441)",
    "Summe":   "Summe vor Konsol.",
    "Konsol":  "Konsolidierung",
    "Konzern": "Konzern",
}

# ---------------------------------------------------------------------------
# File name mapping
# ---------------------------------------------------------------------------

REPORT_FILES = {
    ("guv", "2026"): "Budget_P+L_2026.xlsx",
    ("guv", "2027"): "Budget_P+L_2027.xlsx",
    ("guv", "2028"): "Budget_P+L_2028.xlsx",
    ("bs",  "2026"): "Budget_BS_2026.xlsx",
    ("bs",  "2027"): "Budget_BS_2027.xlsx",
    ("bs",  "2028"): "Budget_BS_2028.xlsx",
    ("cf",  "2026"): "budget_CF-2026.xlsx",
    ("cf",  "2027"): "Budget-CF-2027.xlsx",
    ("cf",  "2028"): "Budget-CF-2028.xlsx",
}

# ---------------------------------------------------------------------------
# Key positions to extract per statement type
# ---------------------------------------------------------------------------

GUV_POSITIONS = [
    # (key, label, indent_level)
    ("revenues",          "Revenues (extern)",          0),
    ("cogs",              "Cost of goods sold",          1),
    ("gross_profit",      "Gross profit",               0),
    ("ebitda",            "EBITDA",                     0),
    ("depreciation",      "Depreciation & Amortization",1),
    ("net_income",        "Net income",                 0),
]

GUV_ROW_KEYS = {
    "Revenues":              "revenues",
    "Cost of goods sold":    "cogs",
    "Gross profit on sale":  "gross_profit",
    "EBITDA (UKV)":         "ebitda",
    "Depreciation":          "depreciation",
    "Net income (UKV)":      "net_income",
}

BS_POSITIONS = [
    ("assets",              "Assets (total)",            0),
    ("noncurrent_assets",   "Non-current assets",        1),
    ("current_assets",      "Current assets",            1),
    ("inventories",         "Inventories",               2),
    ("receivables",         "Trade receivables",         2),
    ("cash",                "Cash & cash equivalents",   2),
    ("equity_liabilities",  "Equity & Liabilities",      0),
    ("equity",              "Shareholders' equity",      1),
    ("noncurrent_liab",     "Non-current liabilities",   1),
    ("current_liab",        "Current liabilities",       1),
]

BS_ROW_KEYS = {
    "Assets":                           "assets",
    "Non-current assets":               "noncurrent_assets",
    "Current assets":                   "current_assets",
    "Inventories":                      "inventories",
    "Trade accounts receivable":        "receivables",
    "Cash and cash equivalents":        "cash",
    "Equity and liabilities":           "equity_liabilities",
    "Shareholders' equity":             "equity",
    "Non-current liabilities":          "noncurrent_liab",
    "Current liabilities":              "current_liab",
}

CF_POSITIONS = [
    ("net_income",        "Net income",                  0),
    ("da",                "Depreciation & Amortization", 1),
    ("change_wc",         "Changes in working capital",  1),
    ("cf_operations",     "CF from operations",          0),
    ("cf_investing",      "CF from investing",           0),
    ("capex",             "  thereof CAPEX",             1),
    ("cf_financing",      "CF from financing",           0),
    ("change_cash",       "Net change in cash",          0),
    ("cash_begin",        "Cash at beginning",           1),
    ("cash_end",          "Cash at end",                 1),
    ("ebitda",            "EBITDA",                      0),
]

CF_ROW_KEYS = {
    "Net income (UKV)":                                          "net_income",
    "Depeciation and Amortization":                              "da",
    "Change in Inventories, Trade Recievables and other current A": "change_wc",
    "Cash flow from operating activities":                       "cf_operations",
    "Cash flow from investing activities":                       "cf_investing",
    "Payments for investing in tangible assets":                 "capex",
    "Cash flow from financing activities":                       "cf_financing",
    "Change in cash and cash equivalents":                       "change_cash",
    "Cash and cash equivalents beginning of the periode":        "cash_begin",
    "Cash and cash equivalents end of the periode":              "cash_end",
    "EBITDA":                                                    "ebitda",
}

# ---------------------------------------------------------------------------
# Core reader
# ---------------------------------------------------------------------------

def _fv(v) -> float:
    try:
        return float(v) if v else 0.0
    except (ValueError, TypeError):
        return 0.0


def _load_report(rdir: Path, report_type: str, year: str) -> dict[str, dict[str, float]]:
    """Load one LucaNet report file and return {row_label: {entity_key: value}}."""
    fname = REPORT_FILES.get((report_type, year))
    if not fname:
        return {}
    fpath = rdir / fname
    if not fpath.exists():
        return {}
    if openpyxl is None:
        return {}

    wb = openpyxl.load_workbook(str(fpath), data_only=True)
    ws = wb[wb.sheetnames[0]]
    result: dict[str, dict[str, float]] = {}
    for i in range(2, ws.max_row + 1):
        lbl = ws.cell(i, 1).value
        if not lbl:
            continue
        lbl_s = str(lbl).strip()
        row_vals: dict[str, float] = {}
        for ek, col in ENTITY_COLS.items():
            row_vals[ek] = _fv(ws.cell(i, col).value)
        result[lbl_s] = row_vals
    wb.close()
    return result


def _extract(raw: dict[str, dict[str, float]], row_keys: dict[str, str]) -> dict[str, dict[str, float]]:
    """Map raw LucaNet row labels to canonical keys."""
    out: dict[str, dict[str, float]] = {}
    for lbl, canonical in row_keys.items():
        if lbl in raw:
            out[canonical] = raw[lbl]
    return out


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def get_reports() -> dict[str, Any]:
    """
    Returns structured financial statement data from all 9 LucaNet report files.

    Schema:
    {
      "years": ["2026", "2027", "2028"],
      "entities": {code: label, ...},
      "guv": {
        "positions": [...],
        "data": {"2026": {key: {entity: value}}, "2027": ..., "2028": ...}
      },
      "bs":  { same structure },
      "cf":  { same structure },
      "available_files": {(type, year): bool}
    }
    """
    rdir = _reports_dir()
    years = ["2026", "2027", "2028"]

    available: dict[str, bool] = {}
    for (rt, yr), fname in REPORT_FILES.items():
        available[f"{rt}_{yr}"] = (rdir / fname).exists()

    def _build(rtype: str, row_keys: dict, positions: list) -> dict:
        data: dict[str, dict] = {}
        for yr in years:
            raw = _load_report(rdir, rtype, yr)
            data[yr] = _extract(raw, row_keys)
        return {"positions": positions, "data": data}

    return {
        "years": years,
        "entities": ENTITY_LABELS,
        "guv": _build("guv", GUV_ROW_KEYS, [
            {"key": k, "label": l, "indent": i, "highlight": i == 0}
            for k, l, i in GUV_POSITIONS
        ]),
        "bs": _build("bs", BS_ROW_KEYS, [
            {"key": k, "label": l, "indent": i, "highlight": i == 0}
            for k, l, i in BS_POSITIONS
        ]),
        "cf": _build("cf", CF_ROW_KEYS, [
            {"key": k, "label": l, "indent": i, "highlight": i == 0}
            for k, l, i in CF_POSITIONS
        ]),
        "available_files": available,
    }
