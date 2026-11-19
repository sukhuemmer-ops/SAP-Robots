"""
AR Invoice DB Fix:
1. Entfernt den Duplikat-Eintrag (93011941 war zweimal in der Liste)
2. Stellt die 562.502,50-USD-Rechnung (Claims Package 05/2026) wieder her

Ausführen: python fix_ar_invoice_db.py
(Orchestrator muss laufen auf Port 8000)
"""
import urllib.request, urllib.error, urllib.parse, json

ORC = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None

def api(method, path, body=None):
    url = ORC + path
    data = json.dumps(body).encode() if body is not None else None
    headers = {"Content-Type": "application/json"} if data else {}
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as r:
            txt = r.read().decode()
            return json.loads(txt) if txt.strip() else None
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code}: {e.read().decode()}")

# ── Schritt 1: Duplikat-Eintrag EXT_0440|...|07/2026_2 (93011941) löschen ──
DUP_KEY = "EXT_0440|88425|Claims DocuSign 48ED731A4378|07/2026_2"
print("Schritt 1: Duplikat-Eintrag suchen ...")

records = api("GET", "/invoice_records?bukrs=0440&status=erstellt")
dup = next((r for r in records if r["group_key"] == DUP_KEY), None)

if not dup:
    print("  ℹ Duplikat-Eintrag nicht gefunden — evtl. schon gelöscht.")
else:
    dup_id = dup["id"]
    print(f"  Gefunden: ID={dup_id}, invoice_nr={dup['invoice_nr']}")
    # Status auf offen setzen, damit der DELETE-Endpoint greift
    api("PATCH", f"/invoice_records/{dup_id}", {"status": "offen"})
    print(f"  Status → offen gesetzt")
    # Jetzt löschen
    encoded = urllib.parse.quote(DUP_KEY, safe="")
    api("DELETE", f"/invoice_records/by-group?group_key={encoded}")
    print(f"  ✓ Duplikat gelöscht: {DUP_KEY}")

# ── Schritt 2: 562.502,50-Draft umbenennen (07/2026 → 07/2026_4) ──
OLD_KEY  = "EXT_0440_DRAFT|88425|Claims DocuSign 48ED731A4378|07/2026"
NEW_KEY  = "EXT_0440_DRAFT|88425|Claims DocuSign 48ED731A4378|07/2026_4"
print("\nSchritt 2: 562.502,50-Draft wiederherstellen ...")

# Neuen Datensatz mit freiem Schlüssel anlegen
new_record = {
    "group_key":    NEW_KEY,
    "kunden_nr":    "88425",
    "name":         "Claims DocuSign 48ED731A4378",
    "periode":      "07/2026",
    "waehrung":     "USD",
    "mwst_code":    "0001",
    "leistungsart": "EXTERNAL_AR_DRAFT",
    "total":        562502.5,
    "status":       "offen",
    "invoice_nr":   "",
    "order_nr":     "",
    "bukrs":        "0440",
    "positions": [
        {
            "buchungstext": json.dumps({"text": "Claims Package 05/2026", "kdmat": "000000000000000013"}),
            "betrag": 562502.5,
        }
    ],
}
result = api("POST", "/invoice_records/bulk", [new_record])
print(f"  Neu angelegt als {NEW_KEY}: {result}")

# Alten Eintrag löschen (status=offen → erlaubt)
encoded_old = urllib.parse.quote(OLD_KEY, safe="")
api("DELETE", f"/invoice_records/by-group?group_key={encoded_old}")
print(f"  ✓ Alter Key gelöscht: {OLD_KEY}")

print("\n✓ Fix abgeschlossen. Bitte Seite im Browser mit Ctrl+Shift+R neu laden.")
