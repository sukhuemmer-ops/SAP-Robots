"""
Fix: Firmenwagen-Grillmeier Zinsbuchung Periode 36 → sap_belnr='2300013258' setzen.
SAP-Beleg wurde erfolgreich gebucht (Log: BAPI_ACC_DOCUMENT_POST OK: Beleg 2300013258),
aber der App-Code hat doc_number nicht als belnr erkannt → Feld blieb leer.

Ausführen mit:  python fix_grillmeier_zins_belnr.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# Buchung suchen
rows = conn.execute(
    "SELECT id, contract_id, period, posting_type, status, sap_belnr "
    "FROM ifrs16_postings "
    "WHERE posting_type='interest' AND period=36 AND (sap_belnr IS NULL OR sap_belnr='')"
).fetchall()

if not rows:
    print("Keine passende Buchung gefunden (evtl. belnr schon gesetzt).")
    # Zeige was vorhanden ist
    existing = conn.execute(
        "SELECT id, period, posting_type, status, sap_belnr "
        "FROM ifrs16_postings WHERE period=36 AND posting_type='interest'"
    ).fetchall()
    for r in existing:
        print(f"  id={r['id']}  status={r['status']}  sap_belnr={r['sap_belnr']!r}")
    conn.close()
    raise SystemExit(0)

for r in rows:
    print(f"Vorher: id={r['id']}  status={r['status']!r}  sap_belnr={r['sap_belnr']!r}")

conn.execute(
    "UPDATE ifrs16_postings SET sap_belnr='2300013258', status='booked' "
    "WHERE posting_type='interest' AND period=36 AND (sap_belnr IS NULL OR sap_belnr='')"
)
conn.commit()

for r in rows:
    upd = conn.execute("SELECT id, status, sap_belnr FROM ifrs16_postings WHERE id=?", (r['id'],)).fetchone()
    print(f"Nachher: id={upd['id']}  status={upd['status']!r}  sap_belnr={upd['sap_belnr']!r}")

conn.close()
print("\nOK – Seite neu laden, SAP-Beleg 2300013258 wird jetzt angezeigt.")
