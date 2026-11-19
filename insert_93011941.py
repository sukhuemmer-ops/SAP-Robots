"""
Einmalig: Rechnung 93011941 (5.310,50 USD, Claims Package 02/2026)
als "Gebucht" in die AR-Invoice-DB eintragen.

Ausführen: python insert_93011941.py
(Orchestrator muss laufen auf Port 8000)
"""
import urllib.request
import urllib.error
import json

ORC = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None

record = {
    "group_key":    "EXT_0440|88425|Claims DocuSign 48ED731A4378|07/2026_2",
    "kunden_nr":    "88425",
    "name":         "Claims DocuSign 48ED731A4378",
    "periode":      "07/2026",
    "waehrung":     "USD",
    "mwst_code":    "0001",
    "leistungsart": "EXTERNAL_AR",
    "total":        5310.50,
    "status":       "erstellt",
    "invoice_nr":   "93011941",
    "order_nr":     "93011941",
    "bukrs":        "0440",
    "positions": [
        {
            "buchungstext": json.dumps({"text": "Claims Package 02/2026", "kdmat": "000000000000000013"}),
            "betrag": 5310.50,
        }
    ],
}

body = json.dumps([record]).encode("utf-8")
req  = urllib.request.Request(
    ORC + "/invoice_records/bulk",
    data=body,
    headers={"Content-Type": "application/json"},
    method="POST",
)

try:
    with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as resp:
        result = json.loads(resp.read())
        print("✓ Eintrag erfolgreich angelegt:", result)
except urllib.error.HTTPError as e:
    print("✗ HTTP-Fehler:", e.code, e.read().decode())
except Exception as e:
    print("✗ Fehler:", e)
