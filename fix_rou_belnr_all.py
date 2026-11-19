"""
Fix: SAP-Belegnummern für alle IFRS16 ROU-Zugangsbuchungen setzen.

Quelle: G/L Account Line Item Display G/L View, Konto 489001, BuKrs 0435
Mapping: Reference (= sap_asset_no) → DocumentNo (= FI-Beleg)

Ausführen:  python fix_rou_belnr_all.py
"""
import sqlite3, os

DB = os.path.join(os.path.dirname(__file__), "orchestrator", "orchestrator.db")

# SAP-Anlage → FI-Belegnummer (aus G/L Account Line Item Screenshot)
BELNR_MAP = {
    "10000306": "8200000034",   # Firmenwagen-Axel von Bauer
    "10000305": "8200000036",   # Firmenwagen-Janik
    "10000311": "8200000037",   # Firmenwagen-Ullein 2026
    "10000312": "8200000038",   # Firmenwagen-Steininger 2026
    "10000309": "8200000039",   # Firmenwagen-Grillmeier 2026
    "10000304": "8200000040",   # Firmenwagen-Haberkorn
    "10000308": "8200000041",   # Firmenwagen-Sass 2026
    "10000313": "8200000042",   # Fahrrad-Sales
    "10000314": "8200000043",   # Fahrrad-R&D Development
    "10000315": "8200000044",   # Fahrrad-R&D
    "10000316": "8200000045",   # Fahrrad-R&D Testing
}

conn = sqlite3.connect(DB, timeout=30)
conn.row_factory = sqlite3.Row

# Verträge laden (asset_no → contract_id, name)
contracts = conn.execute(
    "SELECT id, name, sap_asset_no FROM ifrs16_contracts WHERE entity='0435'"
).fetchall()

asset_to_contract = {
    str(c["sap_asset_no"]).strip(): {"id": c["id"], "name": c["name"]}
    for c in contracts if c["sap_asset_no"]
}

print(f"Verträge geladen: {len(asset_to_contract)}")
print()

ok = 0
err = 0

for asset_no, belnr in BELNR_MAP.items():
    c = asset_to_contract.get(asset_no)
    if not c:
        print(f"⚠ Anlage {asset_no} → kein Vertrag gefunden")
        err += 1
        continue

    cid  = c["id"]
    name = c["name"]

    # Posting suchen (period=0, posting_type='initial')
    posting = conn.execute(
        "SELECT id, status, sap_belnr FROM ifrs16_postings "
        "WHERE contract_id=? AND period=0 AND posting_type='initial'",
        (cid,)
    ).fetchone()

    if not posting:
        print(f"⚠ {name} (Anlage {asset_no}) → kein Initial-Posting gefunden")
        err += 1
        continue

    old_belnr = posting["sap_belnr"] or ""
    old_status = posting["status"]

    conn.execute(
        "UPDATE ifrs16_postings SET sap_belnr=?, status='booked' "
        "WHERE id=?",
        (belnr, posting["id"])
    )
    print(f"✓ {name:<35} Anlage {asset_no}  Beleg {belnr}  (vorher: status={old_status!r} belnr={old_belnr!r})")
    ok += 1

conn.commit()
conn.close()

print()
print(f"Ergebnis: {ok} aktualisiert · {err} Fehler")
print("→ Seite neu laden, SAP-Belegnummern erscheinen jetzt in 'Buchungen' und 'Aktivierung ROU'.")
