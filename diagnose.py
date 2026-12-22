"""يكتب تقرير تشخيص كامل إلى diagnostic.txt بجانب التطبيق."""
from __future__ import annotations

import ctypes
import importlib
import os
import platform
import shutil
import socket
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "diagnostic.txt"
LINES: list[str] = []


class MEMORYSTATUSEX(ctypes.Structure):
    _fields_ = [
        ("dwLength", ctypes.c_ulong),
        ("dwMemoryLoad", ctypes.c_ulong),
        ("ullTotalPhys", ctypes.c_ulonglong),
        ("ullAvailPhys", ctypes.c_ulonglong),
        ("ullTotalPageFile", ctypes.c_ulonglong),
        ("ullAvailPageFile", ctypes.c_ulonglong),
        ("ullTotalVirtual", ctypes.c_ulonglong),
        ("ullAvailVirtual", ctypes.c_ulonglong),
        ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
    ]


def memory_gb() -> tuple[float | None, float | None]:
    try:
        status = MEMORYSTATUSEX()
        status.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
            return None, None
        return (
            status.ullTotalPhys / (1024**3),
            status.ullAvailPhys / (1024**3),
        )
    except Exception:
        return None, None


def add(label: str, value: object = "") -> None:
    LINES.append(f"{label}: {value}")


def section(title: str) -> None:
    LINES.append("")
    LINES.append(f"===== {title} =====")


def main() -> int:
    add("Muhawwil diagnostic report")
    add("Time", datetime.now().isoformat(timespec="seconds"))
    add("Current folder", os.getcwd())
    add("App folder", ROOT)
    add("Python", sys.version.replace("\n", " "))
    add("Python executable", sys.executable)
    add("Platform", platform.platform())
    add("Machine", platform.machine())
    add("Processor", os.environ.get("PROCESSOR_IDENTIFIER") or platform.processor())
    add("CPU cores", os.cpu_count())

    total_ram, free_ram = memory_gb()
    add("RAM total GB", f"{total_ram:.2f}" if total_ram else "unknown")
    add("RAM free GB", f"{free_ram:.2f}" if free_ram else "unknown")

    try:
        disk = shutil.disk_usage(str(ROOT))
        add("Disk free GB", f"{disk.free / (1024**3):.2f}")
        add("Disk total GB", f"{disk.total / (1024**3):.2f}")
    except Exception as exc:  # noqa: BLE001
        add("Disk info", f"{type(exc).__name__}: {exc}")

    try:
        runtime_files = [f for f in (ROOT / "runtime").rglob("*") if f.is_file()]
        add("Runtime size MB", f"{sum(f.stat().st_size for f in runtime_files) / (1024**2):.1f}")
        add("Runtime files", len(runtime_files))
    except Exception as exc:  # noqa: BLE001
        add("Runtime size", f"{type(exc).__name__}: {exc}")

    section("Required files")
    for name in (
        "main.py",
        "ocr_engine.py",
        "converters.py",
        "ai_engine.py",
        "launcher.py",
        "run.bat",
        "runtime/python.exe",
    ):
        add(name, (ROOT / name).exists())

    section("PyMuPDF / VC runtime")
    for rel in (
        "runtime/Lib/site-packages/pymupdf/_extra.pyd",
        "runtime/Lib/site-packages/pymupdf/_mupdf.pyd",
        "runtime/Lib/site-packages/pymupdf/mupdfcpp64.dll",
        "runtime/msvcp140.dll",
        "runtime/msvcp140_1.dll",
        "runtime/msvcp140_2.dll",
        "runtime/concrt140.dll",
    ):
        add(rel, (ROOT / rel).exists())
    try:
        ctypes.WinDLL(str(ROOT / "runtime/Lib/site-packages/pymupdf/_extra.pyd"))
        add("load _extra.pyd", "OK")
    except Exception as exc:  # noqa: BLE001
        add("load _extra.pyd", f"{type(exc).__name__}: {exc}")

    section("PaddleOCR optional pack")
    for rel in (
        "paddle_runtime/python.exe",
        "paddle_runtime/Lib/site-packages/paddleocr",
        "paddle_runtime/paddlex_cache/official_models/PP-OCRv5_mobile_det",
        "paddle_runtime/paddlex_cache/official_models/arabic_PP-OCRv5_mobile_rec",
        "paddle_worker.py",
        "paddle_engine.py",
    ):
        add(rel, (ROOT / rel).exists())

    section("Python path")
    for item in sys.path:
        LINES.append(f"  {item}")

    section("Import timing")
    for name in ("main",):
        started = time.perf_counter()
        try:
            importlib.import_module(name)
            add(name, f"{time.perf_counter() - started:.2f} seconds")
        except Exception as exc:  # noqa: BLE001
            add(name, f"FAIL: {type(exc).__name__}: {exc}")
            LINES.append(traceback.format_exc())

    section("Imports")
    modules = [
        "PIL",
        "fastapi",
        "uvicorn",
        "docx",
        "openpyxl",
        "pptx",
        "pdfplumber",
        "pymupdf",
        "pdf2docx",
        "cv2",
        "numpy",
        "winrt.windows.media.ocr",
        "winrt.windows.globalization",
        "winrt.windows.graphics.imaging",
        "winrt.windows.security.cryptography",
        "ocr_engine",
        "converters",
        "ai_engine",
    ]
    for name in modules:
        try:
            importlib.import_module(name)
            add(name, "OK")
        except Exception as exc:  # noqa: BLE001
            add(name, f"FAIL: {type(exc).__name__}: {exc}")
            LINES.append(traceback.format_exc())

    section("OCR")
    try:
        import ocr_engine

        add("available", ocr_engine.available())
        add("languages", ocr_engine.languages())
    except Exception as exc:  # noqa: BLE001
        add("OCR check failed", f"{type(exc).__name__}: {exc}")
        LINES.append(traceback.format_exc())

    section("Ports 8000-8010")
    for port in range(8000, 8011):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.settimeout(0.2)
            busy = sock.connect_ex(("127.0.0.1", port)) == 0
        add(str(port), "busy" if busy else "free")

    OUT.write_text("\n".join(LINES) + "\n", encoding="utf-8")
    print(f"Diagnostic written to: {OUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
