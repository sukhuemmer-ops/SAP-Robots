"""
link_ifrs16_anlage_nr.py
Verknüpft die neuen Fixed-Assets (AnlageNr. 10000304–10000312) mit den
IFRS16-Leasingverträgen über das Feld sap_asset_no.
Ausführen: python link_ifrs16_anlage_nr.py
"""
import json, urllib.request, urllib.error

ORC = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None

def api_get(path):
    with urllib.request.urlopen(ORC + path, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())

def api_patch(path, body):
    data = json.dumps(body).encode()
    req = urllib.request.Request(ORC + path, data=data,
                                 headers={"Content-Type": "application/json"},
                                 method="PATCH")
    with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())

# ── Matching-Regeln: (name_fragment, lease_start_fragment, anlage_nr) ─────────
# Name-Fragment: Substring-Suche (case-insensitive) im Vertragsname
# Lease-Start-Fragment: Substring-Suche im lease_start-Feld (YYYY-MM oder YYYY-MM-DD)
# Reihenfolge: spezifischste Regeln zuerst (2026 vor ohne Jahr)
RULES = [
    # Neue Anlagen 2026 – klar durch Name+Jahr identifizierbar
    ("sass 2026",           "2026-02",  "10000308"),   # Firmenwagen-Sass 2026
    ("grillmeier 2026",     "2026-02",  "10000309"),   # Firmenwagen-Grillmeier 2026
    ("ullein 2026",         "2026-04",  "10000311"),   # Firmenwagen-Ullein 2026
    ("steininger 2026",     "2026-04",  "10000312"),   # Firmenwagen-Steininger 2026
    # Haberkorn – 01.12.2025 (auch 10000304 war in EXISTING_ASSETS)
    ("haberkorn",           "2025-12",  "10000304"),   # Firmenwagen-Haberkorn
    # Fellmann 2025/2026-Neufahrzeug (ER-CA 5, Aktivierung 01.12.2025)
    # Im IFRS16 könnte Beginn abweichen → matchen nur wenn noch kein Anlage-Nr.
    ("fellmann",            "2025-12",  "10000307"),   # Firmenwagen-Fellmann (neu)
    # Fahrrad Leasing – falls Verträge vorhanden
    ("fahrrad.*sales",      "2026-08",  "10000313"),
    ("fahrrad.*r&d dev",    "2026-08",  "10000314"),
    ("fahrrad.*r&d test",   "2026-07",  "10000316"),
    ("fahrrad.*r&d",        "2026-07",  "10000315"),   # nach r&d-dev/-test damit nicht zu früh matcht
]

import re

def matches(rule_name, rule_date, contract_name, contract_date):
    if not re.search(rule_name, contract_name.lower()):
        return False
    if rule_date and rule_date not in (contract_date or ""):
        return False
    return True

if __name__ == "__main__":
    contracts = api_get("/ifrs16/contracts")
    print(f"  {len(contracts)} Verträge geladen.\n")

    updated, skipped, no_match = 0, 0, []

    for rule_name, rule_date, anlage_nr in RULES:
        for c in contracts:
            cname = c.get("name", "")
            cdate = c.get("lease_start", "")
            cid   = c["id"]
            existing = (c.get("sap_asset_no") or "").strip()

            if not matches(rule_name, rule_date, cname, cdate):
                continue
            if existing and existing != "–" and existing != anlage_nr:
                print(f"  SKIP  id={cid:4d}  '{cname}' → bereits {existing} (neu wäre {anlage_nr})")
                skipped += 1
                continue
            if existing == anlage_nr:
                print(f"  OK    id={cid:4d}  '{cname}' → {anlage_nr} (schon gesetzt)")
                continue

            api_patch(f"/ifrs16/contracts/{cid}", {"sap_asset_no": anlage_nr})
            print(f"  SET   id={cid:4d}  '{cname}' ({cdate}) → sap_asset_no={anlage_nr}")
            updated += 1

    # Verträge ohne Anlage-Nr. auflisten
    print("\n  ── Verträge ohne sap_asset_no (kein Auto-Match): ──")
    for c in contracts:
        existing = (c.get("sap_asset_no") or "").strip()
        if not existing or existing == "–":
            print(f"    id={c['id']:4d}  '{c['name']}' Beginn={c.get('lease_start','')} "
                  f"entity={c.get('entity','')}")

    print(f"\n  {updated} Verknüpfungen gesetzt · {skipped} übersprungen.")
