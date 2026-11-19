"""
Fix: gl_repayment für Fahrrad-Verträge von '159900' auf '670050' setzen.

Hintergrund: Konto 159900 existiert nicht in Kontenplan ZIKR (BuKrs 0435).
Die Neutralisierungs-Buchung muss auf Konto 670050 (wie alle anderen Verträge).

Ausführen: python fix_fahrrad_gl_repayment.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# Betroffene Verträge anzeigen
rows = conn.execute(
    "SELECT id, name, entity, gl_repayment FROM ifrs16_contracts "
    "WHERE gl_repayment='159900'"
).fetchall()

if not rows:
    print("Keine Verträge mit gl_repayment='159900' gefunden — nichts zu tun.")
    conn.close()
    raise SystemExit(0)

print(f"Verträge mit gl_repayment='159900' ({len(rows)} Stück):")
for r in rows:
    print(f"  id={r['id']}  {r['name']}  BuKrs={r['entity']}")

print(f"\nSetze gl_repayment → '670050' ...")
affected = conn.execute(
    "UPDATE ifrs16_contracts SET gl_repayment='670050' WHERE gl_repayment='159900'"
).rowcount
conn.commit()
conn.close()

print(f"OK – {affected} Verträge aktualisiert.")
print("Cockpit neu laden → Buchungen erneut starten.")
