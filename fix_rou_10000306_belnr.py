"""
Fix-Skript: Anlage 10000306 (Firmenwagen-Axel von Bauer) als gebucht markieren.
SAP-Beleg: 8200000034 | Buchungskreis: 0435 | BUDAT: 01.07.2026

Ausführen mit:  python fix_rou_10000306_belnr.py
"""
import sqlite3, sys, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")

conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# ── 1. Vertrag finden ─────────────────────────────────────────────────────────
c = conn.execute(
    "SELECT id, name, sap_asset_no FROM ifrs16_contracts WHERE sap_asset_no='10000306'"
).fetchone()
if not c:
    print("FEHLER: Kein Vertrag mit sap_asset_no='10000306' gefunden!")
    conn.close(); sys.exit(1)

cid = c["id"]
print(f"Vertrag: id={cid}  name={c['name']}  asset={c['sap_asset_no']}")

# ── 2. Initial-Posting finden (period=0, posting_type='initial') ──────────────
p = conn.execute(
    "SELECT id, status, sap_belnr FROM ifrs16_postings "
    "WHERE contract_id=? AND period=0 AND posting_type='initial'",
    (cid,)
).fetchone()

if p:
    print(f"Posting vorher: id={p['id']}  status={p['status']}  belnr={p['sap_belnr']!r}")
    conn.execute(
        "UPDATE ifrs16_postings "
        "SET sap_belnr='8200000034', sap_bukrs='0435', status='booked', "
        "    sap_msg='Document 8200000034 posted (manuell)', "
        "    booked_at=datetime('now') "
        "WHERE id=?",
        (p["id"],)
    )
else:
    # Kein Posting vorhanden → neu anlegen
    print("Kein Initial-Posting gefunden → lege neu an...")
    conn.execute(
        "INSERT INTO ifrs16_postings "
        "(contract_id, period, period_date, posting_type, amount, "
        " sap_belnr, sap_bukrs, status, sap_msg, booked_at) "
        "VALUES (?, 0, '2026-07-01', 'initial', 51859.27, "
        "        '8200000034', '0435', 'booked', "
        "        'Document 8200000034 posted (manuell)', datetime('now'))",
        (cid,)
    )

conn.commit()

# ── 3. Ergebnis bestätigen ────────────────────────────────────────────────────
row = conn.execute(
    "SELECT id, status, sap_belnr, booked_at FROM ifrs16_postings "
    "WHERE contract_id=? AND period=0 AND posting_type='initial'",
    (cid,)
).fetchone()
print(f"Posting nachher: id={row['id']}  status={row['status']}  "
      f"belnr={row['sap_belnr']}  booked_at={row['booked_at']}")
conn.close()
print("\nOK – Seite neu laden, um die Änderung zu sehen.")
