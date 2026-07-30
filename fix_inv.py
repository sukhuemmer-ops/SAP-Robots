import sqlite3
conn = sqlite3.connect('orchestrator/orchestrator.db')
cur = conn.cursor()
cur.execute("UPDATE invoice_records SET invoice_nr='90012548' WHERE leistungsart LIKE '%ost%' AND invoice_nr='' AND status='offen'")
conn.commit()
print('Geaenderte Zeilen:', cur.rowcount)
cur.execute("SELECT id, kunden_nr, bukrs, invoice_nr, status FROM invoice_records WHERE leistungsart LIKE '%ost%'")
for r in cur.fetchall():
    print(r)
