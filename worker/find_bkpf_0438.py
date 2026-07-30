"""
Sucht den zuletzt gebuchten Beleg fuer BUKRS 0438 in SEQ.
Aufruf: python find_bkpf_0438.py
"""
import os, sys

# Worker-Verzeichnis als Basis (fuer sap_db / sap_secrets Imports)
HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
sys.path.insert(0, HERE)

from dotenv import load_dotenv
load_dotenv(os.path.join(HERE, ".env"))

from sap_db import get_connection

MANDT  = os.getenv("SAP_CLIENT", "600")
BUKRS  = "0438"
DATUM  = "20260723"   # Buchungsdatum heute

print(f"Verbinde mit SAP DB ({os.getenv('SAP_DB_HOST')})...")
conn = get_connection()
try:
    cur = conn.cursor()
    # Letzte 10 Belege fuer 0438 heute (neueste zuerst)
    cur.execute("""
        SELECT TOP 10
            BELNR, GJAHR, BLDAT, BUDAT, BLART,
            BKTXT, XBLNR, USNAM, CPUDT, CPUTM
        FROM BKPF
        WHERE MANDT = ?
          AND BUKRS = ?
          AND BUDAT = ?
        ORDER BY BELNR DESC
    """, MANDT, BUKRS, DATUM)
    rows = cur.fetchall()
    if not rows:
        print(f"\n  ⚠  Keine Belege fuer BUKRS={BUKRS} am {DATUM} gefunden.")
        print("     → Buchungsdatum oder Mandant prüfen.")
    else:
        print(f"\n  ✓  Belege BUKRS={BUKRS} am {DATUM} (SEQ, MANDT {MANDT}):\n")
        print(f"  {'BELNR':<12} {'GJAHR':<6} {'BLART':<6} {'XBLNR':<20} {'BKTXT':<30} {'USER':<15} {'UHRZEIT'}")
        print("  " + "-" * 100)
        for r in rows:
            belnr, gjahr, bldat, budat, blart, bktxt, xblnr, usnam, cpudt, cputm = r
            print(f"  {str(belnr):<12} {str(gjahr):<6} {str(blart):<6} "
                  f"{str(xblnr or ''):<20} {str(bktxt or ''):<30} "
                  f"{str(usnam or ''):<15} {str(cputm or '')}")
finally:
    conn.close()
print()
