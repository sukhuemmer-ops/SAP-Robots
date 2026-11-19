"""
Einmalig: Rechnung 93011941 (5.310,50 USD, Claims Package 02/2026)
als "Gebucht" in die AR-Invoice-DB eintragen.

Ausführen: python insert_93011941.py
(Orchestrator muss laufen auf Port 8000)
"""
import urllib.request
import urllib.error
import json

ORC = "http://localhost:8000"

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
    with urllib.request.urlopen(req, timeout=10) as resp:
        result = json.loads(resp.read())
        print("✓ Eintrag erfolgreich angelegt:", result)
except urllib.error.HTTPError as e:
    print("✗ HTTP-Fehler:", e.code, e.read().decode())
except Exception as e:
    print("✗ Fehler:", e)
