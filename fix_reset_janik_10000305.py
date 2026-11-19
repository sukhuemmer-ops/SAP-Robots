"""
Reset: Firmenwagen-Janik (Anlage 10000305) → Status 'pending' zurücksetzen.
Die fehlerhafte 'booked'-Markierung (ohne SAP-Beleg) wird entfernt,
damit die Buchung in der App erneut ausgeführt werden kann.

Ausführen mit:  python fix_reset_janik_10000305.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# Vertrag prüfen
c = conn.execute(
    "SELECT id, name, sap_asset_no FROM ifrs16_contracts WHERE id=3"
).fetchone()
if not c:
    print("FEHLER: Vertrag id=3 nicht gefunden!")
    conn.close(); raise SystemExit(1)
print(f"Vertrag: id={c['id']}  name={c['name']}  asset={c['sap_asset_no']!r}")

# Posting suchen
postings = conn.execute(
    "SELECT id, period, posting_type, status, sap_belnr, booked_at "
    "FROM ifrs16_postings WHERE contract_id=3 AND period=0 AND posting_type='initial'"
).fetchall()

if not postings:
    print("Kein Initial-Posting gefunden — nichts zu tun.")
    conn.close(); raise SystemExit(0)

for p in postings:
    print(f"Posting vorher: id={p['id']}  status={p['status']!r}  "
          f"belnr={p['sap_belnr']!r}  booked_at={p['booked_at']}")

# Reset: status='pending', belnr löschen
conn.execute(
    "UPDATE ifrs16_postings "
    "SET status='pending', sap_belnr=NULL, sap_bukrs=NULL, "
    "    sap_msg='Reset – keine SAP-Buchung erfolgt', booked_at=NULL "
    "WHERE contract_id=3 AND period=0 AND posting_type='initial'"
)
conn.commit()

row = conn.execute(
    "SELECT id, status, sap_belnr FROM ifrs16_postings "
    "WHERE contract_id=3 AND period=0 AND posting_type='initial'"
).fetchone()
print(f"Posting nachher: id={row['id']}  status={row['status']!r}  belnr={row['sap_belnr']!r}")
conn.close()
print("\nOK – Seite neu laden → Firmenwagen-Janik zeigt jetzt 'Offen'.")
print("Anschließend BUDAT auf 01.07.2026 setzen und neu buchen.")
