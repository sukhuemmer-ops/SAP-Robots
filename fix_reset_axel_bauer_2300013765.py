"""
Reset: Firmenwagen-Axel von Bauer (BuKrs 0435, Periode 1) → Status 'pending' zurücksetzen.

Beleg 2300013765 wurde in SAP storniert. Diese Script setzt den DB-Datensatz zurück,
damit die Buchung in der App wieder als 'offen' angezeigt und neu gebucht werden kann.

Ausführen mit:  python fix_reset_axel_bauer_2300013765.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

SAP_BELNR = "2300013765"

# Posting suchen
rows = conn.execute(
    "SELECT id, contract_id, period, posting_type, status, sap_belnr, sap_bukrs, booked_at "
    "FROM ifrs16_postings WHERE sap_belnr=?",
    (SAP_BELNR,)
).fetchall()

if not rows:
    # Auch mit führenden Nullen versuchen
    rows = conn.execute(
        "SELECT id, contract_id, period, posting_type, status, sap_belnr, sap_bukrs, booked_at "
        "FROM ifrs16_postings WHERE sap_belnr=?",
        (SAP_BELNR.zfill(10),)
    ).fetchall()

if not rows:
    print(f"FEHLER: Kein Posting mit sap_belnr='{SAP_BELNR}' gefunden.")
    conn.close()
    raise SystemExit(1)

for p in rows:
    print(f"Posting vorher: id={p['id']}  contract_id={p['contract_id']}  "
          f"period={p['period']}  type={p['posting_type']}  "
          f"status={p['status']!r}  belnr={p['sap_belnr']!r}  "
          f"bukrs={p['sap_bukrs']!r}  booked_at={p['booked_at']}")

# Reset: status='pending', Beleg löschen → App zeigt 'offen' + Buchung kann neu gestartet werden
conn.execute(
    "UPDATE ifrs16_postings "
    "SET status='pending', sap_belnr=NULL, sap_bukrs=NULL, "
    "    sap_msg='Reset – SAP-Beleg 2300013765 storniert, Neuverbuchung erforderlich', "
    "    booked_at=NULL "
    "WHERE sap_belnr=?",
    (SAP_BELNR,)
)
# Nochmal mit zfill falls andere Schreibweise in DB
conn.execute(
    "UPDATE ifrs16_postings "
    "SET status='pending', sap_belnr=NULL, sap_bukrs=NULL, "
    "    sap_msg='Reset – SAP-Beleg 2300013765 storniert, Neuverbuchung erforderlich', "
    "    booked_at=NULL "
    "WHERE sap_belnr=?",
    (SAP_BELNR.zfill(10),)
)
conn.commit()

# Ergebnis prüfen
for p in rows:
    upd = conn.execute(
        "SELECT id, status, sap_belnr, booked_at FROM ifrs16_postings WHERE id=?",
        (p['id'],)
    ).fetchone()
    print(f"Posting nachher: id={upd['id']}  status={upd['status']!r}  "
          f"belnr={upd['sap_belnr']!r}  booked_at={upd['booked_at']!r}")

conn.close()
print("\nOK – Seite neu laden → Buchung zeigt jetzt 'Offen' und kann neu gebucht werden.")
print("Hinweis: Neue Buchung läuft jetzt via BAPI_ACC_DOCUMENT_POST (LDGRP='IFRS', ACC_PRINCIPLE='IFRS').")
