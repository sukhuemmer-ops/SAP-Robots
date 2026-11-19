"""
update_expired_contracts.py
Setzt abgelaufene IFRS16-Leasingverträge (Endedatum < heute, Status=active)
automatisch auf status='terminated'.

Ausführen: python update_expired_contracts.py
Orchestrator muss laufen: http://localhost:8000
"""
import json, urllib.request, urllib.error
from datetime import date, datetime

ORC  = "https://localhost:8000"

# Self-signiertes Orchestrator-Zertifikat (gen_cert.py, Projektstamm) fuer die
# urllib-SSL-Pruefung. Fehlt es (noch kein TLS aktiv), wird kein Context
# uebergeben - urllib verhaelt sich dann wie bisher.
import ssl as _ssl_mod, os as _os_mod
_cert = _os_mod.path.join(_os_mod.path.dirname(_os_mod.path.abspath(__file__)), "cert.pem")
_SSL_CTX = _ssl_mod.create_default_context(cafile=_cert) if _os_mod.path.isfile(_cert) else None
TODAY = date.today()


def api_get(path):
    with urllib.request.urlopen(ORC + path, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())


def api_patch(path, body):
    data = json.dumps(body).encode()
    req  = urllib.request.Request(
        ORC + path, data=data,
        headers={"Content-Type": "application/json"},
        method="PATCH"
    )
    with urllib.request.urlopen(req, timeout=10, context=_SSL_CTX) as r:
        return json.loads(r.read())


def lease_end_date(c: dict) -> date:
    """Berechnet das Vertragsende: lease_end falls gesetzt, sonst Beginn + Laufzeit."""
    if c.get("lease_end"):
        try:
            return date.fromisoformat(c["lease_end"])
        except ValueError:
            pass
    start  = datetime.strptime(c["lease_start"], "%Y-%m-%d").date()
    n      = int(c.get("fixed_periods") or 0)
    # Letzter Tag des letzten Perioden-Monats
    month  = start.month + n
    year   = start.year + (month - 1) // 12
    month  = (month - 1) % 12 + 1
    # Tag 0 des Folgemonats = letzter Tag dieses Monats
    import calendar
    last = calendar.monthrange(year, month)[1]
    return date(year, month, last)


if __name__ == "__main__":
    print(f"Heute: {TODAY}\n")
    contracts = api_get("/ifrs16/contracts")
    print(f"  {len(contracts)} Verträge geladen.\n")

    to_update = []
    for c in contracts:
        if c.get("status") != "active":
            continue
        ende = lease_end_date(c)
        if ende < TODAY:
            to_update.append((c, ende))

    if not to_update:
        print("  ✓ Keine abgelaufenen Verträge gefunden – alles aktuell.")
    else:
        print(f"  ⚠ {len(to_update)} abgelaufene Verträge mit Status 'active':\n")
        for c, ende in to_update:
            print(f"    id={c['id']:4d}  Ende={ende}  '{c['name']}'")

        print()
        ans = input("  Alle auf 'terminated' setzen? [j/n]: ").strip().lower()
        if ans in ("j", "y", "ja", "yes"):
            ok, fail = 0, 0
            for c, ende in to_update:
                try:
                    api_patch(f"/ifrs16/contracts/{c['id']}", {"status": "terminated"})
                    print(f"    SET  id={c['id']:4d}  '{c['name']}'")
                    ok += 1
                except Exception as e:
                    print(f"    ERR  id={c['id']:4d}  {e}")
                    fail += 1
            print(f"\n  {ok} gesetzt · {fail} Fehler.")
        else:
            print("  Abgebrochen – keine Änderungen vorgenommen.")
