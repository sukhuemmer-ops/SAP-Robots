"""
Diagnostik: Kontenplan-Zuordnung und vorhandene GL-Konten in SEQ.
Aufruf: python diag_gl_accounts.py
"""
import os, sys
HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
sys.path.insert(0, HERE)
from dotenv import load_dotenv
load_dotenv(os.path.join(HERE, ".env"))
from sap_db import get_connection

MANDT = os.getenv("SAP_CLIENT", "600")
BUKRS_LIST = ["0334", "0436", "0438", "0439"]
ACCOUNTS   = ["619000", "660000", "640000", "650000", "670000"]

conn = get_connection()
try:
    cur = conn.cursor()

    # 1) T001: Kontenplan pro Buchungskreis
    print("=" * 60)
    print("1) T001 — Kontenplan (KTOPL) pro Buchungskreis")
    print("=" * 60)
    placeholders = ",".join(["?" for _ in BUKRS_LIST])
    cur.execute(f"""
        SELECT BUKRS, BUTXT, KTOPL, WAERS, XMWST
        FROM T001
        WHERE MANDT=? AND BUKRS IN ({placeholders})
        ORDER BY BUKRS
    """, MANDT, *BUKRS_LIST)
    rows = cur.fetchall()
    print(f"  {'BUKRS':<8} {'BUTXT':<30} {'KTOPL':<8} {'WAERS':<6} {'XMWST (TaxByItem)'}")
    print("  " + "-" * 70)
    ktopls = {}
    for r in rows:
        bukrs, butxt, ktopl, waers, xmwst = r
        ktopls[bukrs] = ktopl
        print(f"  {str(bukrs):<8} {str(butxt or ''):<30} {str(ktopl or ''):<8} {str(waers or ''):<6} {str(xmwst or '')}")

    # 2) SKA1: Konten im Kontenplan
    all_ktopls = list(set(ktopls.values()))
    print()
    print("=" * 60)
    print("2) SKA1 — GL-Konten im Kontenplan (nur gesuchte Konten)")
    print("=" * 60)
    ph_k = ",".join(["?" for _ in all_ktopls])
    ph_a = ",".join(["?" for _ in ACCOUNTS])
    cur.execute(f"""
        SELECT KTOPL, SAKNR, TXT20, KTOKS, XBILK
        FROM SKA1
        WHERE MANDT=? AND KTOPL IN ({ph_k}) AND SAKNR IN ({ph_a})
        ORDER BY KTOPL, SAKNR
    """, MANDT, *all_ktopls, *ACCOUNTS)
    rows = cur.fetchall()
    if rows:
        print(f"  {'KTOPL':<8} {'SAKNR':<10} {'TXT20':<30} {'KTOKS':<8} {'XBILK'}")
        print("  " + "-" * 70)
        for r in rows:
            ktopl, saknr, txt20, ktoks, xbilk = r
            print(f"  {str(ktopl):<8} {str(saknr):<10} {str(txt20 or ''):<30} {str(ktoks or ''):<8} {str(xbilk or '')}")
    else:
        print("  ⚠  Keine der gesuchten Konten in diesen Kontenplänen gefunden!")

    # 3) SKB1: Konten auf Buchungskreisebene
    print()
    print("=" * 60)
    print("3) SKB1 — GL-Konten auf Buchungskreisebene (nur gesuchte Konten)")
    print("=" * 60)
    ph_b = ",".join(["?" for _ in BUKRS_LIST])
    ph_a = ",".join(["?" for _ in ACCOUNTS])
    cur.execute(f"""
        SELECT BUKRS, SAKNR, TXT20, XSPEA, XLOEV
        FROM SKB1
        WHERE MANDT=? AND BUKRS IN ({ph_b}) AND SAKNR IN ({ph_a})
        ORDER BY BUKRS, SAKNR
    """, MANDT, *BUKRS_LIST, *ACCOUNTS)
    rows = cur.fetchall()
    if rows:
        print(f"  {'BUKRS':<8} {'SAKNR':<10} {'TXT20':<30} {'XSPEA(Sperr)':<14} {'XLOEV(Lösch)'}")
        print("  " + "-" * 70)
        for r in rows:
            bukrs, saknr, txt20, xspea, xloev = r
            print(f"  {str(bukrs):<8} {str(saknr):<10} {str(txt20 or ''):<30} {str(xspea or ''):<14} {str(xloev or '')}")
    else:
        print("  ⚠  Keine der gesuchten Konten in diesen Buchungskreisen gefunden!")

    # 4) BSEG: Tatsächlich gebuchte Aufwandskonten (PK=40, letzte 20 Belege pro BK)
    print()
    print("=" * 60)
    print("4) BSEG — Zuletzt benutzte Aufwands-GL-Konten (SHKZG=S, KOART=S) pro BK")
    print("=" * 60)
    for bk in BUKRS_LIST:
        ktopl = ktopls.get(bk, "?")
        cur.execute("""
            SELECT TOP 10 SAKNR, COUNT(*) AS CNT, MAX(TXT50) AS BESCHR
            FROM BSEG
            WHERE MANDT=? AND BUKRS=? AND SHKZG='S' AND KOART='S'
            GROUP BY SAKNR
            ORDER BY CNT DESC
        """, MANDT, bk)
        rows = cur.fetchall()
        print(f"\n  BK {bk} (KTOPL={ktopl}) — Top-Aufwandskonten (Soll):")
        if rows:
            for r in rows:
                saknr, cnt, beschr = r
                print(f"    {str(saknr):<10} ({cnt:>4}x)  {str(beschr or '')}")
        else:
            print(f"    Keine Buchungen gefunden")

finally:
    conn.close()
print()
print("Fertig.")
