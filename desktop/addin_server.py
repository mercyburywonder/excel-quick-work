"""Local HTTPS host for the DataForge Excel task pane prototype.

Run:  python desktop/addin_server.py
Then upload app/static/addin/manifest.xml in Excel's add-in dialog.
"""
from __future__ import annotations

import argparse
import datetime as dt
import ipaddress
import os
import subprocess
import sys
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

WORKSPACE = Path(os.environ.get("DATAFORGE_WORKSPACE") or (ROOT / "workspace"))
CERT_DIR = WORKSPACE / "addin_cert"
CERT_FILE = CERT_DIR / "localhost.pem"
KEY_FILE = CERT_DIR / "localhost-key.pem"


def ensure_cert() -> tuple[Path, Path]:
    CERT_DIR.mkdir(parents=True, exist_ok=True)
    if CERT_FILE.exists() and KEY_FILE.exists():
        return CERT_FILE, KEY_FILE
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID

    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "DataForge Local"),
                      x509.NameAttribute(NameOID.ORGANIZATION_NAME, "DataForge")])
    now = dt.datetime.now(dt.timezone.utc)
    cert = (
        x509.CertificateBuilder()
        .subject_name(name)
        .issuer_name(name)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - dt.timedelta(minutes=5))
        .not_valid_after(now + dt.timedelta(days=3650))
        .add_extension(x509.SubjectAlternativeName([
            x509.DNSName("localhost"),
            x509.IPAddress(ipaddress.ip_address("127.0.0.1")),
        ]), critical=False)
        .add_extension(x509.BasicConstraints(ca=True, path_length=None), critical=True)
        .add_extension(x509.KeyUsage(
            digital_signature=True, content_commitment=False, key_encipherment=True,
            data_encipherment=False, key_agreement=False, key_cert_sign=True,
            crl_sign=True, encipher_only=False, decipher_only=False,
        ), critical=True)
        .add_extension(x509.ExtendedKeyUsage([x509.oid.ExtendedKeyUsageOID.SERVER_AUTH]), critical=False)
        .sign(key, hashes.SHA256())
    )
    KEY_FILE.write_bytes(key.private_bytes(
        serialization.Encoding.PEM,
        serialization.PrivateFormat.TraditionalOpenSSL,
        serialization.NoEncryption(),
    ))
    CERT_FILE.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    return CERT_FILE, KEY_FILE


def trust_cert(cert_file: Path) -> None:
    """Trust the local cert for the current Windows user (no admin needed)."""
    try:
        result = subprocess.run(
            ["certutil", "-user", "-addstore", "-f", "Root", str(cert_file)],
            capture_output=True, text=True, timeout=15,
        )
        if result.returncode == 0:
            print("certificate trusted for current user")
        else:
            print("certificate trust failed:", (result.stderr or result.stdout).strip()[:300])
    except Exception as exc:
        print("certificate trust skipped:", exc)


def start_background(app, port: int = 5443, trust: bool = True):
    """Start the local HTTPS taskpane host in a daemon thread."""
    from werkzeug.serving import make_server

    cert, key = ensure_cert()
    server = make_server(
        "127.0.0.1", port, app, threaded=True,
        ssl_context=(str(cert), str(key)),
    )
    thread = threading.Thread(target=server.serve_forever, name="dataforge-addin", daemon=True)
    thread.start()
    # Trusting a root certificate can show a Windows consent dialog; never block
    # the desktop window or the main HTTP service on it.
    if trust:
        threading.Thread(target=trust_cert, args=(cert,), name="dataforge-cert-trust", daemon=True).start()
    return server


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=5443)
    parser.add_argument("--no-trust", action="store_true")
    args = parser.parse_args()
    cert, key = ensure_cert()
    if not args.no_trust:
        trust_cert(cert)
    from app.server import app
    url = f"https://localhost:{args.port}/static/addin/taskpane.html"
    print(f"DataForge add-in: {url}")
    print(f"manifest: {ROOT / 'app' / 'static' / 'addin' / 'manifest.xml'}")
    app.run(host="127.0.0.1", port=args.port, debug=False, threaded=True,
            ssl_context=(str(cert), str(key)))


if __name__ == "__main__":
    main()
