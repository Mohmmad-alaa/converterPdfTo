"""تشغيل التطبيق مع اختيار منفذ متاح وفتح المتصفح تلقائيًا."""
from __future__ import annotations

import argparse
import json
import os
import socket
import subprocess
import sys
import time
import urllib.request
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent
HOST = "127.0.0.1"
PORT_FILE = ROOT / ".muhawwil_port"
EXPECTED_VERSION = "1.3.1"


def port_open(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.08)
        return sock.connect_ex((HOST, port)) == 0


def is_ready(port: int) -> bool:
    if not port_open(port):
        return False
    try:
        with urllib.request.urlopen(f"http://{HOST}:{port}/api/version", timeout=1) as response:
            data = json.loads(response.read().decode("utf-8"))
            return data.get("version") == EXPECTED_VERSION
    except Exception:
        return False


def find_existing() -> int | None:
    candidates: list[int] = []
    try:
        candidates.append(int(PORT_FILE.read_text(encoding="utf-8").strip()))
    except Exception:
        pass
    candidates.extend([8000, 8001])

    seen: set[int] = set()
    for port in candidates:
        if port in seen:
            continue
        seen.add(port)
        if is_ready(port):
            return port
    return None


def find_free_port() -> int | None:
    for port in range(8000, 8101):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((HOST, port))
                return port
            except OSError:
                continue
    return None


def main() -> int:
    parser = argparse.ArgumentParser(description="Muhawwil launcher")
    parser.add_argument("--no-browser", action="store_true", help="Do not open the browser")
    parser.add_argument("--port", type=int, default=0, help="Force a specific port")
    args = parser.parse_args()

    print("Checking for a running instance...", flush=True)
    existing = find_existing()
    if existing:
        url = f"http://{HOST}:{existing}"
        print(f"Muhawwil is already running at {url}", flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        return 0

    port = args.port or find_free_port()
    if not port:
        print("No free port was found between 8000 and 8100.")
        return 1

    url = f"http://{HOST}:{port}"
    try:
        PORT_FILE.write_text(str(port), encoding="utf-8")
    except Exception:
        pass
    print(f"Starting Muhawwil at {url}", flush=True)

    env = os.environ.copy()
    env["PYTHONNOUSERSITE"] = "1"
    env["PYTHONUTF8"] = "1"

    started = time.perf_counter()
    process = subprocess.Popen(
        [
            sys.executable,
            "-m",
            "uvicorn",
            "main:app",
            "--host",
            HOST,
            "--port",
            str(port),
            "--no-access-log",
            "--log-level",
            "warning",
            "--lifespan",
            "off",
        ],
        cwd=str(ROOT),
        env=env,
    )

    try:
        for _ in range(120):
            if is_ready(port):
                print(f"Ready in {time.perf_counter() - started:.1f} seconds", flush=True)
                if not args.no_browser:
                    webbrowser.open(url)
                break
            if process.poll() is not None:
                return process.returncode or 1
            time.sleep(0.5)
        else:
            print("The server did not become ready in time.")
            return 1
        return process.wait()
    except KeyboardInterrupt:
        process.terminate()
        return 0
    finally:
        if process.poll() is None:
            process.terminate()


if __name__ == "__main__":
    raise SystemExit(main())
