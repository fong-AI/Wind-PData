#!/usr/bin/env python3
"""
Simple HTTPS server để serve ảnh local.
Tự động tạo self-signed certificate nếu chưa có.
"""
import os
import ssl
import http.server
import socketserver
from pathlib import Path
from OpenSSL import crypto


PORT = int(os.getenv("HTTPS_PORT", "8443"))
CERT_FILE = "localhost.crt"
KEY_FILE = "localhost.key"


def generate_self_signed_cert(cert_file, key_file):
    """Tạo self-signed certificate cho localhost"""
    print("Đang tạo self-signed certificate...")

    # Tạo key pair
    k = crypto.PKey()
    k.generate_key(crypto.TYPE_RSA, 2048)

    # Tạo certificate
    cert = crypto.X509()
    cert.get_subject().C = "VN"
    cert.get_subject().ST = "Hanoi"
    cert.get_subject().L = "Hanoi"
    cert.get_subject().O = "Local Development"
    cert.get_subject().OU = "Dev"
    cert.get_subject().CN = "localhost"

    # Thêm Subject Alternative Names (SAN) cho localhost
    cert.add_extensions([
        crypto.X509Extension(
            b"subjectAltName",
            False,
            b"DNS:localhost,IP:127.0.0.1"
        ),
    ])

    cert.set_serial_number(1000)
    cert.gmtime_adj_notBefore(0)
    cert.gmtime_adj_notAfter(365 * 24 * 60 * 60)  # Valid for 1 year
    cert.set_issuer(cert.get_subject())
    cert.set_pubkey(k)
    cert.sign(k, 'sha256')

    # Lưu certificate và private key
    with open(cert_file, "wb") as f:
        f.write(crypto.dump_certificate(crypto.FILETYPE_PEM, cert))

    with open(key_file, "wb") as f:
        f.write(crypto.dump_privatekey(crypto.FILETYPE_PEM, k))

    print(f"✓ Certificate tạo thành công: {cert_file}")
    print(f"✓ Private key tạo thành công: {key_file}")
    print("\nLưu ý: Đây là self-signed certificate, browser sẽ cảnh báo không tin cậy.")
    print("Bạn cần accept exception trong browser để truy cập.")


class CORSHTTPRequestHandler(http.server.SimpleHTTPRequestHandler):
    """HTTP Request Handler với CORS enabled"""

    def end_headers(self):
        # Enable CORS
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', '*')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.end_headers()

    def log_message(self, format, *args):
        # Custom log format
        print(f"[{self.log_date_time_string()}] {format % args}")


def run_https_server():
    """Chạy HTTPS server"""
    # Tạo certificate nếu chưa có
    if not Path(CERT_FILE).exists() or not Path(KEY_FILE).exists():
        generate_self_signed_cert(CERT_FILE, KEY_FILE)
        print()

    # Tạo HTTP server
    Handler = CORSHTTPRequestHandler
    with socketserver.TCPServer(("", PORT), Handler) as httpd:
        # Wrap với SSL
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.load_cert_chain(CERT_FILE, KEY_FILE)

        httpd.socket = context.wrap_socket(httpd.socket, server_side=True)

        print("=" * 60)
        print(f"HTTPS Server đang chạy tại: https://localhost:{PORT}")
        print(f"Serving directory: {Path.cwd()}")
        print("=" * 60)
        print("\nNhấn Ctrl+C để dừng server\n")

        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\n\nĐang dừng server...")
            httpd.shutdown()


if __name__ == "__main__":
    run_https_server()
