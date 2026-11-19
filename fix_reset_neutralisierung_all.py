"""
Reset: Alle gebuchten IFRS16-Neutralisierung-Buchungen auf 'pending' zurücksetzen.

Hintergrund: Neutralisierungen wurden ohne ACC_PRINCIPLE='IFRS' gebucht
(in beide Ledger: lokal + IFRS). Die SAP-Belege wurden bereits storniert.
Dieses Script setzt die App-DB-Einträge zurück, damit sie erneut korrekt
(nur IFRS-Ledger, ACC_PRINCIPLE='IFRS') gebucht werden können.

Ausführen mit:  python fix_reset_neutralisierung_all.py

Optional: nur bestimmten Buchungskreis zurücksetzen:
  python fix_reset_neutralisierung_all.py 0435
"""
import sqlite3, os, sys

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")
conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# Optionaler Filter: Buchungskreis aus Kommandozeile
bukrs_filter = sys.argv[1].strip() if len(sys.argv) > 1 else None

# Alle gebuchten Neutralisierungen laden
q = "SELECT id, contract_id, period, status, sap_belnr, sap_bukrs, booked_at FROM ifrs16_postings WHERE posting_type='repayment' AND status='booked'"
params = []
if bukrs_filter:
    q += " AND sap_bukrs=?"
    params.append(bukrs_filter)
q += " ORDER BY sap_bukrs, contract_id, period"

rows = conn.execute(q, params).fetchall()

if not rows:
    print("Keine gebuchten Neutralisierungen gefunden" + (f" (BuKrs={bukrs_filter})" if bukrs_filter else "") + " — nichts zu tun.")
    conn.close()
    raise SystemExit(0)

print(f"Gefundene Neutralisierungen (status='booked'): {len(rows)}")
print("-" * 80)
for r in rows:
    print(f"  id={r['id']}  contract_id={r['contract_id']}  Period={r['period']}  "
          f"BuKrs={r['sap_bukrs']}  belnr={r['sap_belnr']!r}  booked_at={r['booked_at']}")

print("-" * 80)
print(f"\nSetze alle {len(rows)} Neutralisierungen auf 'pending' zurück...")

# Reset
up_q = ("UPDATE ifrs16_postings "
        "SET status='pending', sap_belnr=NULL, sap_bukrs=NULL, "
        "    sap_msg='Reset – in beide Ledger gebucht (vor ACC_PRINCIPLE-Fix), SAP-Beleg storniert', "
        "    booked_at=NULL "
        "WHERE posting_type='repayment' AND status='booked'")
up_params = []
if bukrs_filter:
    up_q += " AND sap_bukrs=?"
    up_params.append(bukrs_filter)

affected = conn.execute(up_q, up_params).rowcount
conn.commit()

print(f"OK – {affected} Neutralisierungen zurückgesetzt.")

# Prüfung
check = conn.execute(
    "SELECT COUNT(*) as n FROM ifrs16_postings WHERE posting_type='repayment' AND status='booked'" +
    (" AND sap_bukrs=?" if bukrs_filter else ""),
    ([bukrs_filter] if bukrs_filter else [])
).fetchone()
print(f"Verbleibende 'booked' Neutralisierungen: {check['n']} (soll 0 sein)")

conn.close()
print("\nSeite neu laden → alle Neutralisierungen zeigen 'Offen'.")
print("Buchung erneut starten → jetzt mit ACC_PRINCIPLE='IFRS' (nur IFRS-Ledger).")
