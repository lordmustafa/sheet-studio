"""SheetStudio — Cross-platform (macOS & Windows) launcher.

Supports two modes:
1) Standalone Web Studio (default):
       python app.py
   Runs on http://127.0.0.1:8000 and opens the browser.

2) Microsoft Excel Office Add-in Mode (--addin / --https):
       python app.py --addin
   Auto-generates local HTTPS certificates and serves the Office Add-in
   on https://localhost:8443/addin so Microsoft Excel on Mac, Windows,
   and Excel Online can load SheetStudio natively inside Excel's Taskpane.
"""

from __future__ import annotations

import argparse
import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path

import uvicorn

from backend.certs import ensure_localhost_certs
from backend.main import app as fastapi_app


def find_available_port(preferred: int = 8000, host: str = "127.0.0.1") -> int:
    for port in range(preferred, preferred + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((host, port))
                return port
            except OSError:
                continue
    return preferred


def open_browser_when_ready(url: str) -> None:
    time.sleep(1.1)
    try:
        webbrowser.open(url)
    except Exception:
        pass


def main() -> None:
    parser = argparse.ArgumentParser(description="Run SheetStudio on localhost (macOS & Windows).")
    parser.add_argument("--host", default="127.0.0.1", help="Host interface (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=None, help="Port (default: 8000 HTTP, 8443 HTTPS/--addin)")
    parser.add_argument("--addin", action="store_true", help="Run in HTTPS Excel Office Add-in mode on port 8443")
    parser.add_argument("--https", action="store_true", help="Enable HTTPS with local self-signed certs")
    parser.add_argument("--no-browser", action="store_true", help="Do not automatically open browser")
    parser.add_argument("--reload", action="store_true", help="Enable hot reload for development")
    args = parser.parse_args()

    use_https = args.addin or args.https
    if use_https:
        if getattr(sys, "frozen", False):
            root = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
            certs_dir = Path.home() / ".sheetstudio" / "certs"
        else:
            root = Path(__file__).resolve().parent
            certs_dir = root / "certs"
        cert_path, key_path = ensure_localhost_certs(certs_dir)
        port = args.port or 8443
        url = f"https://localhost:{port}/addin"
        print("=" * 64)
        print("  SheetStudio — Microsoft Excel Native Add-in Server (HTTPS)")
        print(f"  Add-in URL:  {url}")
        print(f"  Web Studio:  https://localhost:{port}/")
        print(f"  Manifest:    {root / 'addin' / 'manifest.xml'}")
        print("  Keep this window open while using SheetStudio inside Excel.")
        print("  Press Ctrl+C to stop.")
        print("=" * 64)
        sys.stdout.flush()

        uvicorn.run(
            "backend.main:app" if args.reload else fastapi_app,
            host=args.host,
            port=port,
            ssl_certfile=str(cert_path),
            ssl_keyfile=str(key_path),
            reload=args.reload,
            log_level="info",
        )
        return

    port = find_available_port(args.port or 8000, args.host)
    url = f"http://{args.host}:{port}"

    print("=" * 60)
    print("  SheetStudio — Microsoft Excel Multi-Sheet Studio")
    print(f"  Running locally at: {url}")
    print("  Tip: Run `python app.py --addin` for inside-Excel Add-in mode.")
    print("  Press Ctrl+C to stop the server.")
    print("=" * 60)
    sys.stdout.flush()

    if not args.no_browser:
        threading.Thread(target=open_browser_when_ready, args=(url,), daemon=True).start()

    uvicorn.run(
        "backend.main:app" if args.reload else fastapi_app,
        host=args.host,
        port=port,
        reload=args.reload,
        log_level="info",
    )


if __name__ == "__main__":
    main()
