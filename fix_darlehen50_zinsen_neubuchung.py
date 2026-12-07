#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
G-LOAN-REBOOK (03.12.2026): Darlehen 50 (11/2026) Zinsen-Neubuchung
====================================================================
Sachkonto-Korrektur: 759200 (falsch) → 751100 (korrekt)
Betrag: 3.508,58 EUR

Workflow:
1. Storno-Beleg wurde bereits in SAP (Beleg 2300011094) gebucht
2. Jetzt: Neues Interest-Posting für Neubuchung in korrektem Sachkonto erstellen
3. SAP-Buchung: Manuell FB50 oder über API
"""

import sqlite3
from datetime import datetime

DB_PATH = "orchestrator/orchestrator.db"

def main():
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    
    print("\n" + "=" * 80)
    print("DARLEHEN 50 (11/2026) - ZINSEN NEUBUCHUNG")
    print("=" * 80 + "\n")
    
    # ─── Schritt 1: Alte Postings prüfen ─────────────────────────────────
    cur.execute('''
    SELECT id, contract_id, period, posting_type, amount, sap_belnr, sap_bukrs, status
    FROM ifrs16_postings
    WHERE contract_id = 50 AND period = 11
    ORDER BY posting_type DESC, id DESC
    ''')
    
    postings = cur.fetchall()
    print("📋 AKTUELLE POSTINGS FÜR DARLEHEN 50 (Periode 11/2026):\n")
    
    if not postings:
        print("   ⚠️  Keine Postings vorhanden!\n")
    else:
        for pid, cid, period, ptype, amt, belnr, bukrs, status in postings:
            print(f"   ID: {pid:3d} | Type: {ptype:10s} | Betrag: {amt:10.2f} EUR")
            print(f"            Status: {status:8s} | Beleg: {belnr:12s} | BuKr: {bukrs}")
            print()
    
    # ─── Schritt 2: Vertrag-Infos abrufen ────────────────────────────────
    cur.execute('''
    SELECT id, name, entity, gl_interest_expense, gl_lease_liability, sap_asset_no
    FROM ifrs16_contracts
    WHERE id = 50
    ''')
    
    contract = cur.fetchone()
    if not contract:
        print("❌ FEHLER: Darlehen 50 nicht gefunden!\n")
        con.close()
        return False
    
    cid, name, entity, gl_interest, gl_liability, asset_no = contract
    
    print("📄 DARLEHEN-DETAILS:\n")
    print(f"   Name:                {name}")
    print(f"   Buchungskreis:       {entity}")
    print(f"   GL-Sachkonto (Zins): {gl_interest}")
    print(f"   GL-Verbindlichkeit:  {gl_liability}")
    print(f"   SAP-Anlage:          {asset_no}\n")
    
    # ─── Schritt 3: Neues Interest-Posting für Neubuchung ─────────────────
    print("=" * 80)
    print("NEUBUCHUNG - INTERESSE-POSTING ERSTELLEN")
    print("=" * 80 + "\n")
    
    # Betrag aus der fehlerhaften Buchung
    interest_amount = 3508.58
    periode_date = "2026-11-30"
    
    # Prüfe ob bereits ein "interest-new" oder ähnliches existiert
    cur.execute('''
    SELECT COUNT(*) FROM ifrs16_postings 
    WHERE contract_id = 50 AND period = 11 AND posting_type IN ('interest', 'interest_new')
    ''')
    
    count = cur.fetchone()[0]
    
    print(f"   Bestehende Interest-Postings: {count}\n")
    print(f"   📌 Zu buchender Betrag: {interest_amount:.2f} EUR")
    print(f"   📌 Periode: 11/2026")
    print(f"   📌 Zieldatum: {periode_date}\n")
    
    # Neues Posting anlegen
    now = datetime.utcnow().isoformat()
    
    cur.execute('''
    INSERT INTO ifrs16_postings 
    (contract_id, period, period_date, posting_type, amount, status, created_at, sap_bukrs)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    ''', (50, 11, periode_date, 'interest', interest_amount, 'open', now, entity))
    
    con.commit()
    new_posting_id = cur.lastrowid
    
    print(f"   ✅ Neues Posting erstellt!")
    print(f"      Posting-ID: {new_posting_id}")
    print(f"      Status: open (bereit zur SAP-Buchung)\n")
    
    # ─── Schritt 4: Anleitung für SAP-Buchung ───────────────────────────
    print("=" * 80)
    print("MANUELLE SAP-BUCHUNG (FB50 in SEP)")
    print("=" * 80 + "\n")
    
    print("""
📝 TRANSAKTION FB50 in SAP SEP öffnen und folgende Daten eingeben:

   KOPFZEILE:
   ──────────
   Buchungskreis:   0334 (Catensys France)
   Belegtyp:        AN (Ausgangsbeleg)
   Belegdatum:      30.11.2026
   Buchungsdatum:   03.12.2026
   Referenznummer:  Darlehen 50 - Zinsen 11/2026 Korrektur
   Belegskonten/Text: 'Zinsberechnung Darlehen 50 (11/2026, Sachkonto-Korr. 759200→751100)'
   
   POSITIONEN:
   ───────────
   Zeile 1 (Soll):
      Sachkonto:    751100  (Korrektes Konto!)
      Betrag:       3.508,58 EUR
      Kostenst./PL: (leer)
      Zuordnungstyp: (leer)
   
   Zeile 2 (Haben):
      Sachkonto:    420200  (Darlehen < 1 year)
      Betrag:       3.508,58 EUR
   
   👉 SPEICHERN
   👉 SAP-BELEGNUMMER NOTIEREN (z.B. 2300011095)

📌 Nach der Buchung:
   1. Öffnen Sie: http://localhost:8000/cockpit/
   2. Suchen: Darlehen 50 → Periode 11/2026
   3. Klick auf "Belegnummer aktualisieren"
   4. Neue SAP-Belegnummer eintragen
   5. SPEICHERN
    """)
    
    con.close()
    
    print("=" * 80)
    print("✅ VORBEREITUNG ABGESCHLOSSEN")
    print("=" * 80 + "\n")
    
    print(f"Nächste Schritte:\n")
    print(f"  1. SAP SEP öffnen → Transaktion FB50")
    print(f"  2. Daten wie oben eingeben und speichern")
    print(f"  3. SAP-Belegnummer notieren")
    print(f"  4. YCONN-Cockpit aktualisieren (Posting ID: {new_posting_id})\n")
    
    return True

if __name__ == "__main__":
    success = main()
    exit(0 if success else 1)
