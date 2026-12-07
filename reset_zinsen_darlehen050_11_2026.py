#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Reset: IC-Loan-Zinsen 11/2026 → 'open' (Darlehen 050 Neubuchung)
=================================================================
Sachkonto-Fehler: 759200 (falsch gebucht) → wird storniert
SAP-Storno: Beleg 2300011094 bereits gebucht
Orig.-Buchung: SAP-Beleg 2300000622 (30.11.2026)

Dieser Script ruft den laufenden Orchestrator via REST auf
(kein direkter DB-Zugriff nötig – WAL-safe).
"""

import sys
import json
import urllib.request
import urllib.error

ORCH = "http://localhost:8000"

payload = {
    "entity": "0435",
    "modul":  "IC-Loan-Zinsen",
    "period": "11/2026",
    "status": "open",
    "user":   "HUEMMKMA",
    "notes":  (
        "Reset Darlehen 050: Storno 2300011094 "
        "(Sachkonto 759200 falsch → Neubuchung auf korr. Konto). "
        "Orig: Zinsbuchung 2300000622 (30.11.2026)"
    ),
}

print("=" * 60)
print("Reset: IC-Loan-Zinsen / 11/2026 → 'open'")
print("=" * 60)
print(f"  Modul  : {payload['modul']}")
print(f"  Periode: {payload['period']}")
print(f"  Entity : {payload['entity']}")
print(f"  Notiz  : {payload['notes'][:80]}...")
print()

data = json.dumps(payload).encode("utf-8")
req  = urllib.request.Request(
    f"{ORCH}/monatsabschluss/mark",
    data=data,
    headers={"Content-Type": "application/json"},
    method="POST",
)

try:
    with urllib.request.urlopen(req, timeout=10) as resp:
        body = json.loads(resp.read().decode("utf-8"))
        print(f"✅  Erfolgreich: {body}")
        print()
        print("Nächster Schritt (Browser):")
        print("  1. Zinsen-Seite öffnen: http://localhost:8000/cockpit/zinsen.html")
        print("  2. DevTools öffnen (F12) → Console")
        print("  3. Folgenden Befehl ausführen, um localStorage-Sperre für Darlehen 050 zu löschen:")
        print()
        print("     const st = JSON.parse(localStorage.getItem('yconn_booking_state')||'{}');")
        print("     delete st['2026-11-050'];")
        print("     localStorage.setItem('yconn_booking_state', JSON.stringify(st));")
        print("     console.log('OK – Eintrag gelöscht');")
        print()
        print("  4. Seite neu laden (F5)")
        print("  5. Periode 11/2026 wählen, Darlehen 050 buchen (korrekte Sachkonto-Einstellung prüfen!)")
        sys.exit(0)
except urllib.error.HTTPError as e:
    body = e.read().decode("utf-8", errors="replace")
    print(f"❌  HTTP {e.code}: {body[:300]}")
    sys.exit(1)
except Exception as exc:
    print(f"❌  Verbindungsfehler: {exc}")
    print("   Ist der Orchestrator (Port 8000) gestartet?")
    sys.exit(1)
