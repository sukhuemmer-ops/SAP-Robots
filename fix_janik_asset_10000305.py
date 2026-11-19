"""
Fix: Firmenwagen-Janik → sap_asset_no='10000305' setzen.
Ausführen mit:  python fix_janik_asset_10000305.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

row = conn.execute(
    "SELECT id, name, sap_asset_no FROM ifrs16_contracts WHERE id=3"
).fetchone()
if not row:
    print("FEHLER: Vertrag id=3 nicht gefunden!")
    conn.close(); raise SystemExit(1)

print(f"Vorher: id={row['id']}  name={row['name']}  sap_asset_no={row['sap_asset_no']!r}")

conn.execute(
    "UPDATE ifrs16_contracts SET sap_asset_no='10000305', sap_asset_subnumber='0' WHERE id=3"
)
conn.commit()

row2 = conn.execute(
    "SELECT id, name, sap_asset_no, sap_asset_subnumber FROM ifrs16_contracts WHERE id=3"
).fetchone()
print(f"Nachher: id={row2['id']}  name={row2['name']}  sap_asset_no={row2['sap_asset_no']}  sub={row2['sap_asset_subnumber']}")
conn.close()
print("\nOK – Seite neu laden, danach erneut buchen.")
