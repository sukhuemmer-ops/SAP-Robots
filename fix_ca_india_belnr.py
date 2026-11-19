"""
Einmaliges Fix-Skript: CA India 07/2026 (id=342)
sap_belnr: 1900008991 → 1900009104
status: gebucht, updated_at: 2026-08-06
"""
import sqlite3, os, sys

DB = os.path.join(os.path.dirname(__file__), 'orchestrator', 'orchestrator.db')

conn = sqlite3.connect(DB, timeout=10)
conn.row_factory = sqlite3.Row

row = conn.execute("SELECT id, invoice_nr, sap_belnr, status FROM invoice_records WHERE id=342").fetchone()
if not row:
    print("FEHLER: Record id=342 nicht gefunden")
    conn.close(); sys.exit(1)

print(f"Vorher: id={row['id']} invoice_nr={row['invoice_nr']} sap_belnr={row['sap_belnr']} status={row['status']}")

conn.execute(
    "UPDATE invoice_records SET sap_belnr='1900009104', status='gebucht', updated_at='2026-08-06 10:32:47' WHERE id=342"
)
conn.commit()

row = conn.execute("SELECT id, invoice_nr, sap_belnr, status, updated_at FROM invoice_records WHERE id=342").fetchone()
print(f"Nachher: id={row['id']} invoice_nr={row['invoice_nr']} sap_belnr={row['sap_belnr']} status={row['status']} updated_at={row['updated_at']}")
conn.close()
print("OK – Seite neu laden um die Änderung zu sehen.")
