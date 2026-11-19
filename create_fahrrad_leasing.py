#!/usr/bin/env python3
"""
create_fahrrad_leasing.py
=========================
Legt 4 neue Fahrrad-Leasingverträge (IFRS16) in der Datenbank an und
erzeugt vollständige Buchungspläne (Zugangsbuchung + Zinsen + Tilgung).

Quellen:
  - IFRS 16 Calculating B185482L_0435-4022.xlsx  →  Anlage 10000313 (Fahrrad Sales)
  - IFRS 16 Calculating B186002L_0435-3116.xlsx  →  Anlage 10000314 (Fahrrad R&D Development)
  - IFRS 16 Calculating B181773L_0435-3121.xlsx  →  Anlage 10000315 (Fahrrad R&D)
  - IFRS 16 Calculating B181455L_0435-3013.xlsx  →  Anlage 10000316 (Fahrrad R&D Testing)

Ausführen (Orchestrator muss auf Port 8000 laufen):
  python create_fahrrad_leasing.py
"""

import requests
import math
import calendar
import sys
from datetime import date

BASE = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm)
import os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
VERIFY = _cert if _os_mod.path.isfile(_cert) else True

# ── Hilfsfunktionen (identische Logik wie JS-Frontend) ──────────────────────

def period_end_date(lease_start: str, period_num: int) -> str:
    """Letzter Tag des Monats (analog zu JS periodEndDate)."""
    start = date.fromisoformat(lease_start)
    # JS: d.setMonth(d.getMonth() + period_num); d.setDate(0)
    # → letzter Tag von (start.month + period_num - 1)
    target_month_1 = start.month + period_num - 1          # 1-indexed
    years_add      = (target_month_1 - 1) // 12
    month_in_year  = ((target_month_1 - 1) % 12) + 1
    year           = start.year + years_add
    last_day       = calendar.monthrange(year, month_in_year)[1]
    return date(year, month_in_year, last_day).isoformat()


def calc_schedule(lease_start, monthly_payment, annual_rate, fixed_periods, pv):
    """
    Amortisierungsplan: Zinsen + Tilgung je Periode.
    Ausgangssaldo = pv (aus Excel-Berechnung).
    """
    r        = annual_rate / 12
    liab_bal = pv
    rows     = []
    for i in range(1, fixed_periods + 1):
        pd       = period_end_date(lease_start, i)
        interest = liab_bal * r
        closing  = max(0.0, liab_bal + interest - monthly_payment)
        rows.append({
            "period":      i,
            "period_date": pd,
            "interest":    round(interest, 4),
            "repayment":   round(monthly_payment, 4),
        })
        liab_bal = closing
    return rows


# ── Vertragsdaten (aus Excel-Kalkulationen extrahiert) ───────────────────────

CONTRACTS = [
    # ① Fahrrad-Sales  ·  B185482L  ·  KST 0435-4022
    {
        "name":                "Fahrrad-Sales",
        "entity":              "0435",
        "country":             "Germany",
        "status":              "active",
        "asset_type":          "OTHER",
        "sap_asset_no":        "10000313",
        "sap_asset_sub":       "0",
        "lease_start":         "2026-08-01",
        "fixed_periods":       36,
        "monthly_payment":     289.00,
        "residual_value":      0.0,
        "annual_rate":         0.072,
        "currency":            "EUR",
        "initial_pv":          9332.03,   # laut Excel B185482L
        "cost_center":         "0435-4022",
        "gl_interest_expense": "756000",
        "gl_lease_liability":  "489001",
        "gl_rou_asset":        "84100",
        "gl_repayment":        "159900",
        "notes":               "Fahrrad Lease · Ref B185482L · Anlage 10000313",
    },
    # ② Fahrrad-R&D Development  ·  B186002L  ·  KST 0435-3116
    {
        "name":                "Fahrrad-R&D Development",
        "entity":              "0435",
        "country":             "Germany",
        "status":              "active",
        "asset_type":          "OTHER",
        "sap_asset_no":        "10000314",
        "sap_asset_sub":       "0",
        "lease_start":         "2026-08-01",
        "fixed_periods":       36,
        "monthly_payment":     72.75,
        "residual_value":      0.0,
        "annual_rate":         0.072,
        "currency":            "EUR",
        "initial_pv":          2349.15,   # laut Excel B186002L
        "cost_center":         "0435-3116",
        "gl_interest_expense": "756000",
        "gl_lease_liability":  "489001",
        "gl_rou_asset":        "84100",
        "gl_repayment":        "159900",
        "notes":               "Fahrrad Lease · Ref B186002L · Anlage 10000314",
    },
    # ③ Fahrrad-R&D  ·  B181773L  ·  KST 0435-3121
    {
        "name":                "Fahrrad-R&D",
        "entity":              "0435",
        "country":             "Germany",
        "status":              "active",
        "asset_type":          "OTHER",
        "sap_asset_no":        "10000315",
        "sap_asset_sub":       "0",
        "lease_start":         "2026-08-01",
        "fixed_periods":       36,
        "monthly_payment":     104.73,
        "residual_value":      0.0,
        "annual_rate":         0.072,
        "currency":            "EUR",
        "initial_pv":          3381.81,   # laut Excel B181773L
        "cost_center":         "0435-3121",
        "gl_interest_expense": "756000",
        "gl_lease_liability":  "489001",
        "gl_rou_asset":        "84100",
        "gl_repayment":        "159900",
        "notes":               "Fahrrad Lease · Ref B181773L · Anlage 10000315",
    },
    # ④ Fahrrad-R&D Testing  ·  B181455L  ·  KST 0435-3013
    {
        "name":                "Fahrrad-R&D Testing",
        "entity":              "0435",
        "country":             "Germany",
        "status":              "active",
        "asset_type":          "OTHER",
        "sap_asset_no":        "10000316",
        "sap_asset_sub":       "0",
        "lease_start":         "2026-08-01",
        "fixed_periods":       36,
        "monthly_payment":     251.02,
        "residual_value":      0.0,
        "annual_rate":         0.072,
        "currency":            "EUR",
        "initial_pv":          8105.62,   # laut Excel B181455L
        "cost_center":         "0435-3013",
        "gl_interest_expense": "756000",
        "gl_lease_liability":  "489001",
        "gl_rou_asset":        "84100",
        "gl_repayment":        "159900",
        "notes":               "Fahrrad Lease · Ref B181455L · Anlage 10000316",
    },
]


# ── API-Helfer ────────────────────────────────────────────────────────────────

def api_post(path, body):
    r = requests.post(f"{BASE}{path}", json=body, timeout=15, verify=VERIFY)
    r.raise_for_status()
    return r.json()


def check_existing(asset_no):
    """Prüft, ob Vertrag mit dieser Anlagennummer bereits existiert."""
    try:
        r = requests.get(f"{BASE}/ifrs16/contracts", timeout=10, verify=VERIFY)
        if r.ok:
            for c in r.json():
                if str(c.get("sap_asset_no", "")) == str(asset_no):
                    return c["id"]
    except Exception:
        pass
    return None


# ── Hauptprogramm ─────────────────────────────────────────────────────────────

def main():
    print("=" * 65)
    print("  IFRS16 Fahrrad-Leasing: Verträge + Buchungspläne anlegen")
    print("=" * 65)

    # Verbindungstest
    try:
        requests.get(f"{BASE}/health", timeout=5, verify=VERIFY)
    except Exception:
        try:
            requests.get(f"{BASE}/", timeout=5, verify=VERIFY)
        except Exception as e:
            print(f"\n✗ Orchestrator unter {BASE} nicht erreichbar: {e}")
            print("  → Bitte stellen Sie sicher, dass der Orchestrator läuft.")
            sys.exit(1)

    created   = 0
    skipped   = 0
    errors    = 0

    for c in CONTRACTS:
        print(f"\n▶ {c['name']}")
        print(f"  Anlage {c['sap_asset_no']} · KST {c['cost_center']} · "
              f"PV {c['initial_pv']:.2f} EUR · Laufzeit {c['fixed_periods']} Mon.")

        # Duplikat-Prüfung
        existing_id = check_existing(c["sap_asset_no"])
        if existing_id:
            print(f"  ⚠ Vertrag mit Anlage {c['sap_asset_no']} bereits vorhanden "
                  f"(ID={existing_id}) — übersprungen.")
            skipped += 1
            continue

        # 1. Vertrag anlegen
        try:
            contract = api_post("/ifrs16/contracts", c)
            cid      = contract["id"]
            print(f"  ✓ Vertrag angelegt (ID={cid})")
        except Exception as e:
            print(f"  ✗ Vertrag-Anlage fehlgeschlagen: {e}")
            errors += 1
            continue

        pv = c["initial_pv"]

        # 2. Zugangsbuchung (period=0 · Betrag = PV aus Excel)
        try:
            api_post("/ifrs16/postings", {
                "contract_id":  cid,
                "period":       0,
                "period_date":  c["lease_start"],
                "posting_type": "initial",
                "amount":       pv,
                "status":       "open",
            })
            print(f"  ✓ Zugangsbuchung: {pv:.2f} EUR (Dr 84100 / Cr 489001)")
        except Exception as e:
            print(f"  ✗ Zugangsbuchung Fehler: {e}")

        # 3. Tilgungsplan: Zinsen + Tilgung je Periode
        sched     = calc_schedule(c["lease_start"], c["monthly_payment"],
                                  c["annual_rate"], c["fixed_periods"], pv)
        ok_int    = 0
        ok_rep    = 0
        err_cnt   = 0

        for row in sched:
            try:
                api_post("/ifrs16/postings", {
                    "contract_id":  cid,
                    "period":       row["period"],
                    "period_date":  row["period_date"],
                    "posting_type": "interest",
                    "amount":       row["interest"],
                    "status":       "open",
                })
                ok_int += 1
            except Exception as e:
                err_cnt += 1
                if row["period"] == 1:
                    print(f"  ✗ Zinsen P{row['period']}: {e}")

            try:
                api_post("/ifrs16/postings", {
                    "contract_id":  cid,
                    "period":       row["period"],
                    "period_date":  row["period_date"],
                    "posting_type": "repayment",
                    "amount":       row["repayment"],
                    "status":       "open",
                })
                ok_rep += 1
            except Exception as e:
                err_cnt += 1
                if row["period"] == 1:
                    print(f"  ✗ Tilgung P{row['period']}: {e}")

        n = c["fixed_periods"]
        if err_cnt == 0:
            print(f"  ✓ Buchungsplan: {ok_int}/{n} Zinsen · {ok_rep}/{n} Tilgungen")
        else:
            print(f"  ⚠ Buchungsplan: {err_cnt} Fehler · "
                  f"{ok_int}/{n} Zinsen · {ok_rep}/{n} Tilgungen")

        created += 1

    # Zusammenfassung
    print("\n" + "=" * 65)
    print(f"  Ergebnis: {created} Verträge angelegt, "
          f"{skipped} übersprungen, {errors} Fehler")
    print("=" * 65)
    if created > 0:
        print("\n→ Bitte IFRS16 Cockpit im Browser neu laden (F5).")
        print("  Die neuen Verträge erscheinen dann unter:")
        print("  • Verträge → 0435 Deutschland")
        print("  • Buchungen → Filter: 0435, Jahr 2026/2027/2028/2029")
        print("  • Aktivierung ROU → Filter: 0435, Status: Offen")


if __name__ == "__main__":
    main()
