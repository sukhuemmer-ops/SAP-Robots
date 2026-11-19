"""
insert_fixed_assets_neu.py
Fügt die 10 neuen Anlagen aus FirmenwagenNeu.xlsx via API in die
Fixed-Asset-Datenbank ein (Orchestrator muss laufen).
Ausführen: python insert_fixed_assets_neu.py
"""
import json, urllib.request, urllib.error

ORC = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None

def post(path: str, body: dict) -> dict:
    data = json.dumps(body).encode()
    req  = urllib.request.Request(
        ORC + path,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        return {"error": e.code, "detail": e.read().decode()}

# ── 10 neue Anlagen (aus FirmenwagenNeu.xlsx) ────────────────────────────────
ANLAGEN = [
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ER-CA 5",
        "kost_verantw":  "Herr Fellmann",
        "anlage_bez":    "Mercedes C 300 de T-Modell mit EQ Hybrid",
        "aktiv_datum":   "01.12.2025",
        "kostenstelle":  "0435-4022",
        "werk":          "C060",
        "lieferant":     "L91279",
        "po":            "100000179021",
        "innen_auf":     "100000179021",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ERH-CS 103",
        "kost_verantw":  "Herr Sass",
        "anlage_bez":    "VW Tayron elegance 2,0 TDI SCR",
        "aktiv_datum":   "01.02.2026",
        "kostenstelle":  "0435-3121",
        "werk":          "C060",
        "lieferant":     "L91274",
        "po":            "R208409",
        "innen_auf":     "R208409",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ERH-CS 21E",
        "kost_verantw":  "Herr Grillmeier",
        "anlage_bez":    "VW Tayron Elegance 1,5l eHybrid",
        "aktiv_datum":   "01.02.2026",
        "kostenstelle":  "0435-4022",
        "werk":          "C060",
        "lieferant":     "L91276",
        "po":            "R623421",
        "innen_auf":     "R623421",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ER-CS 503 E",
        "kost_verantw":  "Herr von Bauer",
        "anlage_bez":    "Mercedes AMG E 53 Hybrid 4 MaTIC+Tmodell",
        "aktiv_datum":   "02.04.2026",
        "kostenstelle":  "0435-5013",
        "werk":          "C060",
        "lieferant":     "L91272",
        "po":            "100000191557",
        "innen_auf":     "100000191557",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ERH-CS28E",
        "kost_verantw":  "Herr Ullein",
        "anlage_bez":    "Tiguan R-Line 1,5 l eHybrid OPF 130 kW",
        "aktiv_datum":   "16.04.2026",
        "kostenstelle":  "0435-2009",
        "werk":          "C060",
        "lieferant":     "L91278",
        "po":            "1CNWYRN",
        "innen_auf":     "1CNWYRN",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrzeug lease ERH_CS 60",
        "kost_verantw":  "Herr Steininger",
        "anlage_bez":    "Mercedes-Benz Typ GLC 300 de 4MATIC mit EQ Hybrid Tech.",
        "aktiv_datum":   "16.04.2026",
        "kostenstelle":  "0435-4022",
        "werk":          "C060",
        "lieferant":     "L91277",
        "po":            "854681824287",
        "innen_auf":     "100000201667",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrrad Lease",
        "kost_verantw":  "Sales",
        "anlage_bez":    "Fahrrad Sales",
        "aktiv_datum":   "01.08.2026",
        "kostenstelle":  "0435-4022",
        "werk":          "C060",
        "lieferant":     "L100650",
        "po":            "B185482L",
        "innen_auf":     "B185482L",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrrad Lease",
        "kost_verantw":  "R&D Development",
        "anlage_bez":    "Fahrrad R&D Development",
        "aktiv_datum":   "01.08.2026",
        "kostenstelle":  "0435-3116",
        "werk":          "C060",
        "lieferant":     "L100650",
        "po":            "B186002L",
        "innen_auf":     "B186002L",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrrad Lease",
        "kost_verantw":  "R&D",
        "anlage_bez":    "Fahrrad R&D",
        "aktiv_datum":   "01.07.2026",
        "kostenstelle":  "0435-3121",
        "werk":          "C060",
        "lieferant":     "L100650",
        "po":            "B181773L",
        "innen_auf":     "B181773L",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
    {
        "bukrs":         "0435",
        "transaktion":   "AS01",
        "typ":           "Leasing",
        "anlage_klasse": "84100",
        "buchungstext":  "Fahrrad Lease",
        "kost_verantw":  "R&D Testing",
        "anlage_bez":    "Fahrrad R&D Testing",
        "aktiv_datum":   "01.07.2026",
        "kostenstelle":  "0435-3013",
        "werk":          "C060",
        "lieferant":     "L100650",
        "po":            "B181455L",
        "innen_auf":     "B181455L",
        "nd_ifrs":       "3",
        "nd_hgb":        "3",
        "serien_nr":     "99999999",
        "quantity":      "1",
    },
]

if __name__ == "__main__":
    ok = 0
    for i, a in enumerate(ANLAGEN, 1):
        res = post("/fixed-assets", a)
        if "id" in res:
            print(f"  [{i:2d}] OK  id={res['id']:4d}  {a['anlage_bez'][:50]}")
            ok += 1
        else:
            print(f"  [{i:2d}] ERR {res}  {a['anlage_bez'][:50]}")
    print(f"\n{ok}/{len(ANLAGEN)} Anlagen erfolgreich eingefügt.")
