"""
fix_anlage_nr_10000307_316.py
Setzt AnlageNr. + sap_status='angelegt' für die 10 Anlagen,
die am 05.08.2026 via AS01 angelegt wurden (AnlageNr. aus Bridge-Log).
Ausführen: python fix_anlage_nr_10000307_316.py
"""
import json, urllib.request, urllib.error

ORC = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None

ANLAGE_MAP = [
    # (anlage_nr, po_or_bez_match)  — eindeutiges Merkmal zum Matchen
    ("10000307", "100000179021", "L91279"),   # ER-CA 5 Herr Fellmann
    ("10000308", "R208409",      "L91274"),   # ERH-CS 103 Herr Sass
    ("10000309", "R623421",      "L91276"),   # ERH-CS 21E Herr Grillmeier
    ("10000310", "100000191557", "L91272"),   # ER-CS 503 E Herr von Bauer
    ("10000311", "1CNWYRN",      "L91278"),   # ERH-CS28E Herr Ullein
    ("10000312", "854681824287", "L91277"),   # ERH_CS 60 Herr Steininger
    ("10000313", "B185482L",     "L100650"),  # Fahrrad Sales
    ("10000314", "B186002L",     "L100650"),  # Fahrrad R&D Development
    ("10000315", "B181773L",     "L100650"),  # Fahrrad R&D
    ("10000316", "B181455L",     "L100650"),  # Fahrrad R&D Testing
]

def api_get(path):
    with urllib.request.urlopen(ORC + path, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())

def api_put(path, body):
    data = json.dumps(body).encode()
    req  = urllib.request.Request(ORC + path, data=data,
                                  headers={"Content-Type": "application/json"},
                                  method="PUT")
    with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())

if __name__ == "__main__":
    # Alle offen-Einträge holen
    records = api_get("/fixed-assets?sap_status=offen")
    print(f"{len(records)} offene Einträge gefunden.\n")

    updated = 0
    for anlage_nr, po, lifnr in ANLAGE_MAP:
        # Suche nach PO + Lieferant
        match = next(
            (r for r in records
             if r.get("po") == po and r.get("lieferant") == lifnr),
            None
        )
        if not match:
            print(f"  KEIN TREFFER  AnlageNr.={anlage_nr}  PO={po}  Lieferant={lifnr}")
            continue
        rec_id = match["id"]
        # Record aktualisieren
        match["anlage_nr"]  = anlage_nr
        match["sap_status"] = "angelegt"
        match["sap_message"] = "Nachträglich gesetzt via fix_anlage_nr (05.08.2026)"
        api_put(f"/fixed-assets/{rec_id}", match)
        print(f"  OK  id={rec_id}  AnlageNr.={anlage_nr}  {match['anlage_bez'][:45]}")
        updated += 1

    print(f"\n{updated}/{len(ANLAGE_MAP)} Einträge aktualisiert.")
