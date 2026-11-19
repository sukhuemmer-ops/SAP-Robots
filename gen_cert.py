"""
YCONN - Selbstsigniertes TLS-Zertifikat fuer Orchestrator + Bridge
===================================================================
Erzeugt cert.pem / key.pem im Projektstamm (neben secret.key, bridge.key).
Beide Dateien sind in .gitignore und werden NIE committed.

Dieses Zertifikat ist fuer einen internen LAN-Dienst gedacht (kein
oeffentliches Internet, keine echte CA) - Browser zeigen beim ersten
Besuch eine Zertifikatswarnung ("selbstsigniert"), das ist erwartet.

Verwendung (einmalig, oder zum Erneuern falls Hostname/IP sich aendern):
    python gen_cert.py

Passe HOSTNAMES / IPS unten an, falls sich der Servername oder die
LAN-IP des Orchestrator-Rechners aendert (aktuell: nb-4520134198 /
10.56.193.11, siehe "CLIENT - Verbindungstest.bat").
"""
import datetime
import ipaddress

from cryptography import x509
from cryptography.x509.oid import NameOID
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa

HOSTNAMES = ["localhost", "nb-4520134198", "yconn-orchestrator.local"]
IPS       = ["127.0.0.1", "10.56.193.11"]
VALID_DAYS = 3650  # 10 Jahre - interner LAN-Dienst, keine oeffentliche CA-Rotation noetig


def main() -> None:
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)

    subject = issuer = x509.Name([
        x509.NameAttribute(NameOID.COUNTRY_NAME, "DE"),
        x509.NameAttribute(NameOID.ORGANIZATION_NAME, "CATENSYS Germany GmbH"),
        x509.NameAttribute(NameOID.COMMON_NAME, "yconn-orchestrator.local"),
    ])

    san = x509.SubjectAlternativeName(
        [x509.DNSName(h) for h in HOSTNAMES]
        + [x509.IPAddress(ipaddress.ip_address(ip)) for ip in IPS]
    )

    now = datetime.datetime.utcnow()
    cert = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(issuer)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - datetime.timedelta(days=1))
        .not_valid_after(now + datetime.timedelta(days=VALID_DAYS))
        .add_extension(san, critical=False)
        .add_extension(x509.BasicConstraints(ca=True, path_length=None), critical=True)
        .sign(key, hashes.SHA256())
    )

    with open("key.pem", "wb") as f:
        f.write(key.private_bytes(
            encoding=serialization.Encoding.PEM,
            format=serialization.PrivateFormat.TraditionalOpenSSL,
            encryption_algorithm=serialization.NoEncryption(),
        ))

    with open("cert.pem", "wb") as f:
        f.write(cert.public_bytes(serialization.Encoding.PEM))

    print("cert.pem / key.pem erzeugt.")
    print("Gueltig fuer:", ", ".join(HOSTNAMES + IPS))


if __name__ == "__main__":
    main()
