"""
YCONN – SAP Service-Account Passwort aktualisieren
===================================================
Dieses Skript verschlüsselt ein neues SAP-Passwort und trägt es in
worker\.env (und worker\.env.prod) ein.

Aufruf:
    python set_sap_password.py

Das Passwort wird NICHT im Klartext gespeichert.
"""
import sys, os, re
from pathlib import Path

# Projektstamm = Verzeichnis dieser Datei
HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))

try:
    from crypto import encrypt, decrypt
except ImportError:
    print("FEHLER: crypto.py oder secret.key nicht gefunden.")
    sys.exit(1)

import getpass

print("=" * 60)
print("YCONN – Service-Account Passwort setzen")
print("=" * 60)
print()

# Aktuelles Passwort anzeigen (verschleiert)
env_file = HERE / "worker" / ".env"
current_enc = ""
for line in env_file.read_text(encoding="utf-8").splitlines():
    if line.startswith("SAP_PASSWORD="):
        current_enc = line[len("SAP_PASSWORD="):]
        break

if current_enc:
    try:
        current_plain = decrypt(current_enc)
        print(f"Aktuelles SAP_PASSWORD: {current_plain[:3]}{'*' * (len(current_plain)-3)}")
    except Exception:
        print(f"Aktuelles SAP_PASSWORD: (verschlüsselt, kann nicht angezeigt werden)")
else:
    print("Kein SAP_PASSWORD gefunden.")

print()
sap_user = ""
for line in env_file.read_text(encoding="utf-8").splitlines():
    if line.startswith("SAP_USER="):
        sap_user = line[len("SAP_USER="):]
        break
print(f"SAP_USER:    {sap_user}")
print()

new_pw = getpass.getpass(f"Neues SAP-Passwort für {sap_user}: ").strip()
if not new_pw:
    print("Abgebrochen – kein Passwort eingegeben.")
    sys.exit(0)

new_enc = encrypt(new_pw)
print(f"\nVerschlüsselter Wert: {new_enc[:30]}...")

# Beide .env-Dateien aktualisieren
targets = [
    HERE / "worker" / ".env",
    HERE / "worker" / ".env.prod",
]
for target in targets:
    if not target.exists():
        continue
    content = target.read_text(encoding="utf-8")
    new_content = re.sub(
        r"^(SAP_PASSWORD=).*$",
        f"SAP_PASSWORD={new_enc}",
        content,
        flags=re.MULTILINE,
    )
    target.write_text(new_content, encoding="utf-8")
    print(f"✓ {target} aktualisiert")

print()
print("Fertig! Bridge neu starten damit die Änderung wirksam wird.")
print("(Starte: Starte Bridge.bat  oder  python bridge.py  im worker-Ordner)")
