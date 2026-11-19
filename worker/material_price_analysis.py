"""
material_price_analysis.py — Material-Preisanalyse: Budget vs Ist
=================================================================
Budget-Quelle : Sales Master Excel (price, volume, revenue je Material × Entität)
Ist-Quelle    : sales_runs DB (neuester gespeicherter COPA/VBRK-Run → revenue je MATNR × BUKRS)

Kennzahlen je Material × Gesellschaft:
  Budget : Preis (EUR/unit), Menge (units), Umsatz (EUR), monatl. Verteilung
  Ist    : Umsatz (EUR) aus COPA — kein Stückpreis, da Menge nicht in VBRK gespeichert
  Delta  : Ist − Budget (EUR, %)
"""

from __future__ import annotations
import json
import logging
import os
import sys
from pathlib import Path
from typing import Any

log = logging.getLogger(__name__)

try:
    import openpyxl
except ImportError:
    openpyxl = None

# ─── Pfade ────────────────────────────────────────────────────────────────────

def _data_dir() -> Path:
    return Path(os.getenv("LUCANET_DATA_PATH", r"C:\WF\sap-robots\data\Budget"))

def _sales_master_path() -> Path:
    base = _data_dir() / "01_Sales"
    for name in [
        "2026 Forecast 6+6 Master v1  input.xlsx",
        "2026 Forecast 6+6 Master v1  input_freezed19062026.xlsx",
    ]:
        p = base / name
        if p.exists():
            return p
    return base / "2026 Forecast 6+6 Master v1  input.xlsx"

# ─── Mapping ──────────────────────────────────────────────────────────────────

# Sales-Org → entity info
SALES_ORG_MAP: dict[str, dict] = {
    "0334 - France":           {"code": "0334-FRA", "name": "Frankreich (334)",  "short": "FRA", "bukrs": "0334"},
    "CATENSYS Germany /co SVK":{"code": "0435-GER", "name": "Deutschland (435)", "short": "GER", "bukrs": "0435"},
    "C199 - China":            {"code": "0436-CHN", "name": "China (436)",       "short": "CHN", "bukrs": "0436"},
    "C060 - Slovakia":         {"code": "0437-SVK", "name": "Slowakei (437)",    "short": "SVK", "bukrs": "0437"},
    "C095 - Slovakia":         {"code": "0437-SVK", "name": "Slowakei (437)",    "short": "SVK", "bukrs": "0437"},
    "C074 - Korea":            {"code": "0438-KOR", "name": "Korea (438)",       "short": "KOR", "bukrs": "0438"},
    "C042 - India":            {"code": "0439-IND", "name": "Indien (439)",      "short": "IND", "bukrs": "0439"},
    "C051 - US":               {"code": "0440-USA", "name": "USA (440)",         "short": "USA", "bukrs": "0440"},
}

# Buchungskreis → entity code (für Ist-Mapping)
BUKRS_TO_CODE: dict[str, str] = {v["bukrs"]: v["code"] for v in SALES_ORG_MAP.values()}

# Sales-Master column indices (0-based)
COL = {
    "sales_org":   3,
    "mat_sap":     4,
    "customer_nr": 11,
    "cust_country":13,
    "cust_name":   14,
    "currency":    16,
    "amount_lc":   17,
    "price":       20,
    "manager":     21,
    "ic_index":    28,
    "vol_start":   29,   # Jan–Dec volumes  (cols 29–40)
    "prc_start":   43,   # Jan–Dec prices   (cols 43–54)
    "total_vol":   41,
}

MONTHS = ["Jan","Feb","Mär","Apr","Mai","Jun","Jul","Aug","Sep","Okt","Nov","Dez"]

# ─── FX Rates ─────────────────────────────────────────────────────────────────

def _load_fx() -> dict[str, float]:
    """Lädt EUR-Wechselkurse aus Premissen-Datei."""
    fx_file = (_data_dir()
               / "00_Premisses_Timeline_Lucanet Setup"
               / "2026_05_27_FX Rates for Forecast 6+6_2026.xlsx")
    rates: dict[str, float] = {"EUR": 1.0}
    if not fx_file.exists() or openpyxl is None:
        return rates
    try:
        wb = openpyxl.load_workbook(str(fx_file), read_only=True, data_only=True)
        ws = wb["Wechselkurse"]
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                continue
            if not row or not row[3]:
                continue
            src = str(row[3]).strip()
            tgt = str(row[4]).strip() if len(row) > 4 and row[4] else ""
            avg = row[6] if len(row) > 6 else None
            if tgt == "EUR" and avg:
                try:
                    rates[src] = float(avg)
                except (ValueError, TypeError):
                    pass
        wb.close()
    except Exception as e:
        log.warning("FX-Ladefehler: %s", e)
    return rates


# ─── Budget (Sales Master) lesen ──────────────────────────────────────────────

def _load_budget_materials(fx: dict[str, float]) -> list[dict]:
    """
    Liest alle Materialzeilen aus dem Sales Master.
    Gibt eine flache Liste zurück, eine Zeile pro (Material × Entität × Zeile).
    """
    path = _sales_master_path()
    if not path.exists() or openpyxl is None:
        log.warning("Sales Master nicht gefunden: %s", path)
        return []

    rows_out: list[dict] = []
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        ws = wb["DATA"]

        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i < 3:
                continue
            if not row or not row[COL["sales_org"]]:
                continue

            sales_org = str(row[COL["sales_org"]]).strip()
            if sales_org not in SALES_ORG_MAP:
                continue

            mat_sap  = str(row[COL["mat_sap"]] or "").strip()
            if not mat_sap:
                continue

            currency = str(row[COL["currency"]] or "EUR").strip()
            fx_rate  = fx.get(currency, 1.0)
            price_lc = float(row[COL["price"]] or 0) if row[COL["price"]] else 0.0
            price_eur = price_lc * fx_rate
            ic_index = row[COL["ic_index"]]
            is_ic    = bool(ic_index and ic_index != 0)

            # Monthly volumes (Jan–Dec)
            monthly_vol: list[float] = []
            for m in range(12):
                idx = COL["vol_start"] + m
                v = row[idx] if len(row) > idx else None
                try:
                    monthly_vol.append(float(v) if v else 0.0)
                except (ValueError, TypeError):
                    monthly_vol.append(0.0)

            # Monthly prices (Jan–Dec), fallback to static price
            monthly_prc: list[float] = []
            for m in range(12):
                idx = COL["prc_start"] + m
                p = row[idx] if len(row) > idx else None
                try:
                    monthly_prc.append(float(p) * fx_rate if p else price_eur)
                except (ValueError, TypeError):
                    monthly_prc.append(price_eur)

            monthly_rev_eur = [monthly_vol[m] * monthly_prc[m] for m in range(12)]
            total_vol = sum(monthly_vol)
            total_rev = sum(monthly_rev_eur)
            avg_price_eur = total_rev / total_vol if total_vol else price_eur

            ent = SALES_ORG_MAP[sales_org]

            rows_out.append({
                "sales_org":    sales_org,
                "entity_code":  ent["code"],
                "entity_name":  ent["name"],
                "entity_short": ent["short"],
                "bukrs":        ent["bukrs"],
                "matnr":        mat_sap,
                "currency":     currency,
                "fx_rate":      fx_rate,
                "is_ic":        is_ic,
                "price_lc":     round(price_lc, 4),
                "price_eur":    round(price_eur, 4),
                "avg_price_eur": round(avg_price_eur, 4),
                "total_vol":    round(total_vol, 3),
                "total_rev_eur": round(total_rev, 2),
                "monthly_vol":   [round(v, 2) for v in monthly_vol],
                "monthly_prc_eur": [round(p, 4) for p in monthly_prc],
                "monthly_rev_eur": [round(r, 2) for r in monthly_rev_eur],
            })

        wb.close()
    except Exception as e:
        log.error("Sales Master Ladefehler: %s", e, exc_info=True)

    return rows_out


# ─── Ist-Daten aus DB (sales_runs) ────────────────────────────────────────────

def _load_ist_from_db() -> tuple[list[dict], dict | None]:
    """
    Liest den neuesten/besten Sales-Run aus der DB.
    Aggregiert Umsatz je (matnr × bukrs).
    Gibt zurück: (rows_aggregated, run_meta_or_None)
    """
    try:
        # DB-Pfad aus db_config.json lesen (wie main.py)
        import json as _json
        _cfg_path = Path(__file__).parent.parent / "orchestrator" / "db_config.json"
        if _cfg_path.exists():
            _cfg = _json.loads(_cfg_path.read_text(encoding="utf-8"))
            db_path = Path(_cfg.get("db_path", str(Path(__file__).parent.parent / "orchestrator" / "orchestrator.db")))
        else:
            db_path = Path(__file__).parent.parent / "orchestrator" / "orchestrator.db"
        if not db_path.exists():
            return [], None

        import sqlite3
        conn = sqlite3.connect(str(db_path))
        cur  = conn.cursor()

        # Neuester Run
        cur.execute(
            "SELECT id, label, date_from, date_to, comp_codes, row_count, "
            "total_revenue, source, created_at, rows_json "
            "FROM sales_runs ORDER BY id DESC LIMIT 1"
        )
        row = cur.fetchone()
        conn.close()

        if not row:
            return [], None

        run_id, label, date_from, date_to, comp_codes, rc, total_rev, source, created_at, rows_json = row
        run_meta = {
            "id":           run_id,
            "label":        label,
            "date_from":    date_from,
            "date_to":      date_to,
            "comp_codes":   comp_codes,
            "row_count":    rc,
            "total_revenue": total_rev,
            "source":       source,
            "created_at":   created_at,
        }

        all_rows: list[dict] = json.loads(rows_json or "[]")

        # Aggregiere je matnr × bukrs
        agg: dict[tuple, dict] = {}
        for r in all_rows:
            matnr = str(r.get("matnr") or "").strip()
            bukrs = str(r.get("bukrs") or "").strip()
            if not matnr or not bukrs:
                continue
            key = (matnr, bukrs)
            netwr = float(r.get("netwr") or r.get("revenue") or 0)
            qty   = float(r.get("fkimg") or 0)  # Abrechnungsmenge aus VBRP/CE4
            vrkme = str(r.get("vrkme") or "").strip()
            if key not in agg:
                agg[key] = {
                    "matnr":       matnr,
                    "bukrs":       bukrs,
                    "mtext":       str(r.get("mtext") or "").strip(),
                    "waers":       str(r.get("waers") or "EUR").strip(),
                    "vrkme":       vrkme,
                    "revenue_eur": 0.0,
                    "qty":         0.0,
                    "n_docs":      0,
                }
            a = agg[key]
            a["revenue_eur"] += netwr
            a["qty"]         += qty
            a["n_docs"]      += 1
            if not a["mtext"] and r.get("mtext"):
                a["mtext"] = str(r["mtext"]).strip()
            if not a["vrkme"] and vrkme:
                a["vrkme"] = vrkme

        # Ist-Stückpreis berechnen
        for a in agg.values():
            a["price_eur"] = round(a["revenue_eur"] / a["qty"], 4) if a["qty"] > 0 else None

        return list(agg.values()), run_meta

    except Exception as e:
        log.error("Ist-DB-Ladefehler: %s", e, exc_info=True)
        return [], None


# ─── Zusammenführen ───────────────────────────────────────────────────────────

def _merge(budget_rows: list[dict], ist_rows: list[dict]) -> list[dict]:
    """
    Fasst Budget-Zeilen je (matnr × entity_code) zusammen
    und ergänzt Ist-Umsatz aus der COPA-Aggregation.
    """
    # Schritt 1: Budget aggregieren je (matnr, entity_code)
    bud_agg: dict[tuple, dict] = {}
    for r in budget_rows:
        key = (r["matnr"], r["entity_code"])
        if key not in bud_agg:
            bud_agg[key] = {
                "matnr":        r["matnr"],
                "entity_code":  r["entity_code"],
                "entity_name":  r["entity_name"],
                "entity_short": r["entity_short"],
                "bukrs":        r["bukrs"],
                "currency":     r["currency"],
                "fx_rate":      r["fx_rate"],
                "is_ic":        r["is_ic"],
                "budget_vol":   0.0,
                "budget_rev":   0.0,
                "budget_price": None,  # weighted avg later
                "monthly_vol":  [0.0] * 12,
                "monthly_rev":  [0.0] * 12,
                "_wsum_price":  0.0,  # vol-weighted sum for avg price
                "_mtext_bud":   "",
            }
        a = bud_agg[key]
        a["budget_vol"] += r["total_vol"]
        a["budget_rev"] += r["total_rev_eur"]
        a["_wsum_price"] += r["avg_price_eur"] * r["total_vol"]
        for m in range(12):
            a["monthly_vol"][m] += r["monthly_vol"][m]
            a["monthly_rev"][m] += r["monthly_rev_eur"][m]

    # Berechne gewichteten Durchschnittspreis
    for a in bud_agg.values():
        if a["budget_vol"] > 0:
            a["budget_price"] = round(a["_wsum_price"] / a["budget_vol"], 4)
        else:
            a["budget_price"] = None
        del a["_wsum_price"]

    # Schritt 2: Ist-Lookup je (matnr, bukrs → entity_code)
    # Speichert revenue, qty, price, mtext, vrkme
    ist_lookup: dict[tuple, dict] = {}
    for r in ist_rows:
        entity_code = BUKRS_TO_CODE.get(r["bukrs"])
        if not entity_code:
            continue
        key = (r["matnr"], entity_code)
        if key not in ist_lookup:
            ist_lookup[key] = {
                "revenue_eur": 0.0,
                "qty":         0.0,
                "mtext":       r.get("mtext", ""),
                "vrkme":       r.get("vrkme", ""),
            }
        ist_lookup[key]["revenue_eur"] += r["revenue_eur"]
        ist_lookup[key]["qty"]         += r.get("qty", 0.0)

    # Ist-Preis je Lookup-Eintrag
    for v in ist_lookup.values():
        v["price_eur"] = round(v["revenue_eur"] / v["qty"], 4) if v["qty"] > 0 else None

    # Schritt 3: Zusammenführen
    result = []
    for key, a in bud_agg.items():
        ist = ist_lookup.get(key, {})
        ist_rev   = ist.get("revenue_eur", 0.0)
        ist_qty   = ist.get("qty", 0.0)
        ist_price = ist.get("price_eur")
        ist_vrkme = ist.get("vrkme", "")
        ist_mtext = ist.get("mtext", "")
        has_data  = ist_rev != 0.0 or ist_qty != 0.0

        var_rev_eur = ist_rev - a["budget_rev"]
        var_rev_pct = (var_rev_eur / a["budget_rev"] * 100) if a["budget_rev"] else None

        # Preis-Abweichung nur wenn beide Preise vorhanden
        var_price_eur = None
        var_price_pct = None
        if ist_price is not None and a["budget_price"] is not None:
            var_price_eur = round(ist_price - a["budget_price"], 4)
            var_price_pct = round(var_price_eur / a["budget_price"] * 100, 1) if a["budget_price"] else None

        result.append({
            "matnr":        a["matnr"],
            "mtext":        ist_mtext or "",
            "entity_code":  a["entity_code"],
            "entity_name":  a["entity_name"],
            "entity_short": a["entity_short"],
            "currency":     a["currency"],
            "is_ic":        a["is_ic"],
            "budget": {
                "revenue_eur":  round(a["budget_rev"], 2),
                "volume":       round(a["budget_vol"], 3),
                "price_eur":    a["budget_price"],
                "monthly_vol":  [round(v, 2) for v in a["monthly_vol"]],
                "monthly_rev":  [round(r, 2) for r in a["monthly_rev"]],
            },
            "ist": {
                "revenue_eur": round(ist_rev, 2),
                "qty":         round(ist_qty, 3),
                "price_eur":   ist_price,
                "vrkme":       ist_vrkme,
                "has_data":    has_data,
                "has_qty":     ist_qty > 0,
            },
            "variance": {
                "revenue_eur":  round(var_rev_eur, 2),
                "revenue_pct":  round(var_rev_pct, 1) if var_rev_pct is not None else None,
                "price_eur":    var_price_eur,
                "price_pct":    var_price_pct,
            },
        })

    # Sortierung: Budget-Umsatz absteigend
    result.sort(key=lambda x: -x["budget"]["revenue_eur"])
    return result


def _aggregate_by_material(rows: list[dict]) -> list[dict]:
    """Aggregiert Kennzahlen je Material (über alle Entitäten)."""
    agg: dict[str, dict] = {}
    for r in rows:
        m = r["matnr"]
        if m not in agg:
            agg[m] = {
                "matnr":      m,
                "mtext":      r.get("mtext", ""),
                "budget_rev": 0.0,
                "budget_vol": 0.0,
                "ist_rev":    0.0,
                "ist_qty":    0.0,
                "entities":   [],
            }
        a = agg[m]
        a["budget_rev"] += r["budget"]["revenue_eur"]
        a["budget_vol"] += r["budget"]["volume"]
        a["ist_rev"]    += r["ist"]["revenue_eur"]
        a["ist_qty"]    += r["ist"].get("qty", 0.0)
        a["entities"].append(r["entity_short"])
        if not a["mtext"] and r.get("mtext"):
            a["mtext"] = r["mtext"]

    result = []
    for m, a in agg.items():
        var_eur = a["ist_rev"] - a["budget_rev"]
        var_pct = (var_eur / a["budget_rev"] * 100) if a["budget_rev"] else None
        bud_price = (a["budget_rev"] / a["budget_vol"]) if a["budget_vol"] else None
        ist_price = (a["ist_rev"]    / a["ist_qty"])    if a["ist_qty"]    else None
        var_price = (ist_price - bud_price) if (ist_price and bud_price) else None
        var_price_pct = (var_price / bud_price * 100) if (var_price and bud_price) else None
        result.append({
            "matnr":        m,
            "mtext":        a["mtext"],
            "budget_rev":   round(a["budget_rev"], 2),
            "budget_vol":   round(a["budget_vol"], 3),
            "budget_price": round(bud_price, 4) if bud_price else None,
            "ist_rev":      round(a["ist_rev"], 2),
            "ist_qty":      round(a["ist_qty"], 3),
            "ist_price":    round(ist_price, 4) if ist_price else None,
            "var_eur":      round(var_eur, 2),
            "var_pct":      round(var_pct, 1) if var_pct is not None else None,
            "var_price":    round(var_price, 4) if var_price else None,
            "var_price_pct":round(var_price_pct, 1) if var_price_pct else None,
            "n_entities":   len(set(a["entities"])),
        })

    result.sort(key=lambda x: -x["budget_rev"])
    return result


# ─── Öffentliche Funktion ─────────────────────────────────────────────────────

def get_material_price_analysis() -> dict[str, Any]:
    """
    Hauptfunktion — gibt vollständige Materialpreisanalyse zurück.

    Schema:
    {
      "rows": [{matnr, entity_code, entity_name, entity_short, currency, is_ic,
                budget:{revenue_eur, volume, price_eur, monthly_vol, monthly_rev},
                ist:{revenue_eur, has_data},
                variance:{revenue_eur, revenue_pct}}, ...],
      "by_material": [{matnr, budget_rev, budget_vol, budget_price,
                       ist_rev, var_eur, var_pct, n_entities}, ...],
      "ist_run":  {id, label, date_from, date_to, ...} | null,
      "has_ist":  bool,
      "entities": [{code, name, short}],
      "months":   ["Jan"..,"Dez"],
      "totals": {budget_rev, budget_vol, ist_rev, var_eur, var_pct},
      "note":     str
    }
    """
    fx = _load_fx()

    budget_rows = _load_budget_materials(fx)
    ist_rows, ist_run = _load_ist_from_db()

    merged = _merge(budget_rows, ist_rows)
    by_material = _aggregate_by_material(merged)

    total_bud     = sum(r["budget"]["revenue_eur"] for r in merged)
    total_ist     = sum(r["ist"]["revenue_eur"]    for r in merged)
    total_ist_qty = sum(r["ist"].get("qty", 0.0)   for r in merged)
    total_var     = total_ist - total_bud
    total_var_pct = (total_var / total_bud * 100) if total_bud else None
    total_vol     = sum(r["budget"]["volume"] for r in merged)
    bud_avg_price = (total_bud / total_vol)     if total_vol     else None
    ist_avg_price = (total_ist / total_ist_qty) if total_ist_qty else None

    # Distinct entities in budget data
    seen: set = set()
    entities = []
    for r in merged:
        if r["entity_code"] not in seen:
            seen.add(r["entity_code"])
            entities.append({
                "code":  r["entity_code"],
                "name":  r["entity_name"],
                "short": r["entity_short"],
            })
    entities.sort(key=lambda x: x["code"])

    return {
        "rows":       merged,
        "by_material": by_material,
        "ist_run":    ist_run,
        "has_ist":    bool(ist_rows),
        "entities":   entities,
        "months":     MONTHS,
        "totals": {
            "budget_rev":   round(total_bud, 2),
            "budget_vol":   round(total_vol, 3),
            "budget_price": round(bud_avg_price, 4) if bud_avg_price else None,
            "ist_rev":      round(total_ist, 2),
            "ist_qty":      round(total_ist_qty, 3),
            "ist_price":    round(ist_avg_price, 4) if ist_avg_price else None,
            "var_eur":      round(total_var, 2),
            "var_pct":      round(total_var_pct, 1) if total_var_pct is not None else None,
        },
        "note": (
            "Budget = Sales Master FC 6+6 2026 (Jan–Dez). "
            "Ist = neuester gespeicherter COPA/VBRK-Lauf aus der DB (FKIMG aus VBRP). "
            "Preis = Erlös ÷ Menge (gewichteter Durchschnitt). "
            "Ist-Stückpreis nur verfügbar wenn FKIMG im Sales-Run gespeichert wurde."
        ),
    }
