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
import json
import socket
import sys
import threading
import time
import urllib.request
import webbrowser
from pathlib import Path

import uvicorn

from backend.certs import ensure_localhost_certs
from backend.main import app as fastapi_app


def _ensure_stdio_for_frozen_app() -> None:
    """Redirect None stdout/stderr in PyInstaller --windowed (.app / GUI) builds to a log file
    so print(), flush(), and uvicorn's TTY checks never crash on launch from Finder/Explorer.
    """
    if sys.stdout is not None and sys.stderr is not None:
        return
    try:
        log_dir = Path.home() / ".sheetstudio"
        log_dir.mkdir(parents=True, exist_ok=True)
        log_file = open(log_dir / "sheetstudio.log", "a", encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_file
        if sys.stderr is None:
            sys.stderr = log_file
    except Exception:
        pass


def _is_sheetstudio_already_running(host: str, port: int) -> bool:
    check_host = "127.0.0.1" if host in ("0.0.0.0", "::") else host
    try:
        with urllib.request.urlopen(f"http://{check_host}:{port}/api/health", timeout=0.6) as resp:
            if resp.status == 200:
                payload = json.loads(resp.read().decode("utf-8", errors="ignore"))
                return payload.get("app") == "SheetStudio"
    except Exception:
        return False
    return False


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


def open_browser_when_ready(url: str, host: str = "127.0.0.1", port: int = 8000) -> None:
    check_host = "127.0.0.1" if host in ("0.0.0.0", "::") else host
    deadline = time.monotonic() + 20.0
    while time.monotonic() < deadline:
        try:
            with socket.create_connection((check_host, port), timeout=0.25):
                break
        except OSError:
            time.sleep(0.15)
    try:
        webbrowser.open(url)
    except Exception:
        pass


def main() -> None:
    _ensure_stdio_for_frozen_app()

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

    preferred_port = args.port or 8000
    if args.port is None and _is_sheetstudio_already_running(args.host, preferred_port):
        existing_url = f"http://{args.host}:{preferred_port}"
        if not args.no_browser:
            try:
                webbrowser.open(existing_url)
            except Exception:
                pass
        return

    port = find_available_port(preferred_port, args.host)
    url = f"http://{args.host}:{port}"

    print("=" * 60)
    print("  SheetStudio — Microsoft Excel Multi-Sheet Studio")
    print(f"  Running locally at: {url}")
    print("  Tip: Run `python app.py --addin` for inside-Excel Add-in mode.")
    print("  Press Ctrl+C to stop the server.")
    print("=" * 60)
    if sys.stdout is not None:
        sys.stdout.flush()

    if not args.no_browser:
        threading.Thread(target=open_browser_when_ready, args=(url, args.host, port), daemon=True).start()

    uvicorn.run(
        "backend.main:app" if args.reload else fastapi_app,
        host=args.host,
        port=port,
        reload=args.reload,
        log_level="info",
    )


if __name__ == "__main__":
    main()
