"""
IFRS16 Leasingverträge – Massenimport aus IFRS16_Group_Berechnung.xlsx
======================================================================
Legt alle Leasingverträge in die orchestrator.db ein.
Bestehende Verträge (gleicher Name) werden ÜBERSPRUNGEN.

Datenquelle:
  - Finanzdaten:   IFRS16_Group_Berechnung.xlsx
  - SAP-Stamm:     fixed-asset-leasing-07-2026.XLSX

Buchungskreise:
  0435 = Deutschland (EUR) · 0436 = China (CNY) · 0437 = Slowakei (EUR)
  0438 = Korea (KRW)       · 0439 = Indien (INR) · 0440 = USA (USD)

Aufruf:
    python import_ifrs16_contracts.py
"""

import sqlite3
import os
from datetime import datetime

HERE    = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(HERE, "orchestrator", "orchestrator.db")

# ── Hilfsfunktionen ──────────────────────────────────────────────────────────

def de(entity, gl_rou, **kw):
    """Deutschen Firmenwagen-Standard ergänzen."""
    return dict(
        entity=entity, country="Germany", asset_type="OTHER",
        non_lease_component=0.0, annual_rate=0.072, currency="EUR",
        sap_asset_subnumber="0", residual_value=0.0,
        purchase_option="no", purchase_option_price=0.0, rou_asset=0.0,
        gl_interest_expense="756000", gl_lease_liability="489001",
        gl_rou_asset=gl_rou, gl_repayment="",
        cost_center="0435-5019", status="active",
        notes="Import IFRS16_Group_Berechnung.xlsx",
        **kw,
    )

def intl(entity, country, currency, sap_asset_no, gl_rou, ann_rate, **kw):
    """International-Vertrag ohne GL-Buchungskonten (bitte in App ergänzen)."""
    return dict(
        entity=entity, country=country, asset_type="OTHER",
        non_lease_component=0.0, annual_rate=ann_rate, currency=currency,
        sap_asset_no=sap_asset_no, sap_asset_subnumber="0",
        residual_value=0.0, purchase_option="no", purchase_option_price=0.0,
        rou_asset=0.0, gl_interest_expense="", gl_lease_liability="",
        gl_rou_asset=gl_rou, gl_repayment="", cost_center="",
        status="active",
        notes="Import IFRS16_Group_Berechnung.xlsx – GL-Konten und Kostenstelle bitte ergänzen",
        **kw,
    )


# ── Vertragsliste ─────────────────────────────────────────────────────────────

CONTRACTS = [

    # ══ DEUTSCHLAND 0435 – Firmenwagen (GL-ROU: 84100) ═══════════════════════
    # sap_asset_no: aus fixed-asset-leasing-07-2026.XLSX – bitte prüfen und ggf.
    # in der App nachpflegen. Die 2026-Fahrzeuge wurden in SAP möglicherweise noch
    # nicht angelegt (nicht im Report sichtbar).
    #
    # Zuordnung (Kapitalisierungsdatum ≈ Leasingbeginn – 1 Monat):
    #   10000206 → von Bauer (2023-02-15)       10000197 → Bodenstein (2023-08-17)
    #   10000202 → Steininger (2023-04-20)       10000204 → Baume (2023-12-20)
    #   Weitere: 10000195/196/199/201/202/203/205 – bitte manuell zuordnen.

    de("0435", "0000084100",
       name="Firmenwagen-Fellmann", sap_asset_no="",
       lease_start="2023-04-29", fixed_periods=36,
       monthly_payment=922.00,  initial_pv=29772.07),

    de("0435", "0000084100",
       name="Firmenwagen-Janik", sap_asset_no="",
       lease_start="2025-12-31", fixed_periods=36,
       monthly_payment=603.00,  initial_pv=19471.32),

    # Calculator_von Bauer_2026 → bereits in DB (ID 1) → wird übersprungen
    de("0435", "0000084100",
       name="Firmenwagen-Ullein 2026", sap_asset_no="",
       lease_start="2026-04-16", fixed_periods=36,
       monthly_payment=628.00,  initial_pv=20278.59),

    de("0435", "0000084100",
       name="Firmenwagen-Steininger 2026", sap_asset_no="",
       lease_start="2026-04-16", fixed_periods=36,
       monthly_payment=805.29,  initial_pv=26003.42),

    de("0435", "0000084100",
       name="Firmenwagen-Grillmeier 2026", sap_asset_no="",
       lease_start="2026-02-01", fixed_periods=36,
       monthly_payment=789.00,  initial_pv=25477.40),

    de("0435", "0000084100",
       name="Firmenwagen-Grillmeier", sap_asset_no="",
       lease_start="2023-02-22", fixed_periods=36,
       monthly_payment=635.00,  initial_pv=20504.63),

    de("0435", "0000084100",
       name="Firmenwagen-Haberkorn", sap_asset_no="",
       lease_start="2025-12-01", fixed_periods=36,
       monthly_payment=788.41,  initial_pv=25458.35),

    de("0435", "0000084100",
       name="Firmenwagen-Sass 2026", sap_asset_no="",
       lease_start="2026-02-01", fixed_periods=36,
       monthly_payment=872.00,  initial_pv=28157.53),

    de("0435", "0000084100",
       name="Firmenwagen-Baume", sap_asset_no="10000204",
       lease_start="2023-12-20", fixed_periods=36,
       monthly_payment=549.00,  initial_pv=17727.62),

    de("0435", "0000084100",
       name="Firmenwagen-Uwe Audi", sap_asset_no="",
       lease_start="2023-04-29", fixed_periods=36,
       monthly_payment=922.00,  initial_pv=29772.07),

    de("0435", "0000084100",
       name="Firmenwagen-Steininger", sap_asset_no="10000202",
       lease_start="2023-04-20", fixed_periods=36,
       monthly_payment=652.00,  initial_pv=21053.57),

    de("0435", "0000084100",
       name="Firmenwagen-von Bauer", sap_asset_no="10000206",
       lease_start="2023-02-15", fixed_periods=36,
       monthly_payment=1016.50, initial_pv=32823.55),

    de("0435", "0000084100",
       name="Firmenwagen-Thiam", sap_asset_no="",
       lease_start="2023-11-24", fixed_periods=36,
       monthly_payment=555.00,  initial_pv=17921.37),

    de("0435", "0000084100",
       name="Firmenwagen-Sass", sap_asset_no="",
       lease_start="2023-02-22", fixed_periods=36,
       monthly_payment=672.00,  initial_pv=21699.38),

    de("0435", "0000084100",
       name="Firmenwagen-Bodenstein", sap_asset_no="10000197",
       lease_start="2023-08-17", fixed_periods=36,
       monthly_payment=922.00,  initial_pv=29772.07),

    # ══ SLOWAKEI 0437 (EUR, 7,2%) ════════════════════════════════════════════
    intl("0437","Slovakia","EUR","10000240","0000050100", 0.072,
         name="Leasing-SK-10000240",
         lease_start="2025-05-01", fixed_periods=36,
         monthly_payment=1451.22, initial_pv=46999.88),

    intl("0437","Slovakia","EUR","10000234","0000050100", 0.072,
         name="Leasing-SK-10000234",
         lease_start="2025-01-01", fixed_periods=36,
         monthly_payment=1316.00, initial_pv=42620.59),

    intl("0437","Slovakia","EUR","10000206","0000084100", 0.072,
         name="Leasing-SK-10000206",
         lease_start="2023-01-01", fixed_periods=48,
         monthly_payment=587.45,  initial_pv=24437.23),

    intl("0437","Slovakia","EUR","10000199","0000084100", 0.072,
         name="Leasing-SK-10000199",
         lease_start="2022-09-01", fixed_periods=48,
         monthly_payment=699.38,  initial_pv=29093.38),

    intl("0437","Slovakia","EUR","10000198","0000084100", 0.072,
         name="Leasing-SK-10000198",
         lease_start="2022-12-01", fixed_periods=48,
         monthly_payment=497.49,  initial_pv=20695.00),

    intl("0437","Slovakia","EUR","10000197","0000050100", 0.060,
         name="Leasing-SK-10000197",
         lease_start="2022-07-01", fixed_periods=60,
         monthly_payment=4917.00, initial_pv=254334.58),

    # ══ KOREA 0438 (KRW, 3,47%) ══════════════════════════════════════════════
    intl("0438","Korea","KRW","10000065","0000050100", 0.0347,
         name="Leasing-KR-10000065",
         lease_start="2025-02-05", fixed_periods=24,
         monthly_payment=1900000.00, initial_pv=43992263.59),

    intl("0438","Korea","KRW","10000062","0000084100", 0.0347,
         name="Leasing-KR-10000062",
         lease_start="2022-07-18", fixed_periods=60,
         monthly_payment=1221000.00, initial_pv=67167948.59),

    # ══ INDIEN 0439 (INR, 8,4%) ══════════════════════════════════════════════
    intl("0439","India","INR","10000113","0000050100", 0.084,
         name="Leasing-IN-10000113",
         lease_start="2022-06-01", fixed_periods=51,
         monthly_payment=170311.00, initial_pv=7283390.16),

    # ══ CHINA 0436 (CNY) ══════════════════════════════════════════════════════
    intl("0436","China","CNY","10000971","0000050100", 0.0345,
         name="Leasing-CN-10000971",
         lease_start="2025-11-15", fixed_periods=36,
         monthly_payment=8096.52,  initial_pv=276521.00),

    intl("0436","China","CNY","10000865","0000050100", 0.036,
         name="Leasing-CN-10000865",
         lease_start="2022-01-01", fixed_periods=85,
         monthly_payment=40510.39, initial_pv=3035411.54),

    intl("0436","China","CNY","10000794","0000050100", 0.0345,
         name="Leasing-CN-10000794",
         lease_start="2023-09-15", fixed_periods=36,
         monthly_payment=30291.21, initial_pv=1034537.76),

    intl("0436","China","CNY","10000793","0000050100", 0.0345,
         name="Leasing-CN-10000793",
         lease_start="2023-07-31", fixed_periods=36,
         monthly_payment=50859.03, initial_pv=1736991.93),

    # ══ USA 0440 (USD, 4,67%) ════════════════════════════════════════════════
    intl("0440","United States","USD","10000008","0000050100", 0.0467,
         name="Leasing-US-10000008",
         lease_start="2022-08-01", fixed_periods=65,
         monthly_payment=3055.58,  initial_pv=175183.63),
]

# ── SQL ───────────────────────────────────────────────────────────────────────

INSERT_SQL = """
INSERT INTO ifrs16_contracts (
    name, entity, country, asset_type, lease_start, fixed_periods,
    monthly_payment, non_lease_component, annual_rate, currency,
    sap_asset_no, sap_asset_subnumber, residual_value,
    purchase_option, purchase_option_price, initial_pv, rou_asset,
    gl_interest_expense, gl_lease_liability, gl_rou_asset, gl_repayment,
    cost_center, status, notes, created_at, updated_at
) VALUES (
    :name, :entity, :country, :asset_type, :lease_start, :fixed_periods,
    :monthly_payment, :non_lease_component, :annual_rate, :currency,
    :sap_asset_no, :sap_asset_subnumber, :residual_value,
    :purchase_option, :purchase_option_price, :initial_pv, :rou_asset,
    :gl_interest_expense, :gl_lease_liability, :gl_rou_asset, :gl_repayment,
    :cost_center, :status, :notes, :created_at, :updated_at
)
"""

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(DB_PATH):
        print(f"FEHLER: Datenbank nicht gefunden: {DB_PATH}")
        return

    now  = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%S")
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.row_factory = sqlite3.Row

    existing = {r["name"] for r in conn.execute("SELECT name FROM ifrs16_contracts")}
    print(f"Bestehende Verträge:    {len(existing)}")
    print(f"Zu importieren:         {len(CONTRACTS)}")
    print()

    inserted = skipped = 0

    for c in CONTRACTS:
        if c["name"] in existing:
            print(f"  SKIP  {c['name']}")
            skipped += 1
            continue

        conn.execute(INSERT_SQL, dict(c, created_at=now, updated_at=now))
        tag = f"{c['entity']:4s}  {c['country']:14s}  {c['currency']:3s}"
        print(f"  OK    {c['name']:<45s}  {tag}  {c['monthly_payment']:>12,.2f}/Mon")
        inserted += 1

    conn.commit()
    conn.close()

    print()
    print(f"Ergebnis: {inserted} eingefügt, {skipped} übersprungen.")
    print()
    print("Nächste Schritte:")
    print("  1. Orchestrator neu starten (Verträge werden dann in der App sichtbar).")
    print("  2. Deutsche Firmenwagen: SAP-Anlagenummer in der App nachtragen.")
    print("     Zuordnung aus fixed-asset-leasing-07-2026.XLSX (BuKrs 0435):")
    print("       Baume      → 10000204   Steininger → 10000202")
    print("       von Bauer  → 10000206   Bodenstein → 10000197")
    print("       Weitere: 10000195 / 10000196 / 10000199 / 10000201 / 10000203 / 10000205")
    print("  3. Internationale Verträge: GL-Konten + Kostenstelle je BuKrs ergänzen.")
    print("  4. India 10000113 – im Fixed-Asset-Report nicht gefunden → bitte prüfen.")

if __name__ == "__main__":
    main()
