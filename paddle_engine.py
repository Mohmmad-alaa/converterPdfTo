"""جسر PaddleOCR: يشغّل worker ببيئة Python 3.13 منفصلة ويعيد صفحات OcrPage."""
from __future__ import annotations

import io
import json
import os
import subprocess
import tempfile
from pathlib import Path

from PIL import Image

import ocr_engine

ROOT = Path(__file__).resolve().parent
RUNTIME = Path(os.environ.get("MUHAWWIL_PADDLE_RUNTIME", str(ROOT / "paddle_runtime")))
PYTHON = RUNTIME / "python.exe"
WORKER = ROOT / "paddle_worker.py"


def available() -> bool:
    return (
        PYTHON.exists()
        and WORKER.exists()
        and (RUNTIME / "Lib" / "site-packages" / "paddleocr").exists()
    )


def _run_worker(image_paths: list[Path]) -> list[dict]:
    if not available():
        raise RuntimeError("PaddleOCR غير مثبت. شغّل install_paddle.bat أولًا.")
    with tempfile.TemporaryDirectory(prefix="muhawwil_paddle_") as temp_dir:
        output = Path(temp_dir) / "result.json"
        env = os.environ.copy()
        env["PADDLE_PDX_CACHE_HOME"] = str(RUNTIME / "paddlex_cache")
        env["PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK"] = "True"
        env["GLOG_minloglevel"] = "2"
        env["PYTHONNOUSERSITE"] = "1"
        env["PYTHONUTF8"] = "1"
        command = [
            str(PYTHON),
            str(WORKER),
            "--input",
            *[str(path) for path in image_paths],
            "--output",
            str(output),
        ]
        process = subprocess.run(
            command,
            cwd=str(ROOT),
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=1800,
        )
        if process.returncode != 0 or not output.exists():
            detail = (process.stderr or process.stdout or "").strip()[-1200:]
            raise RuntimeError(f"فشل PaddleOCR: {detail or 'بدون تفاصيل'}")
        data = json.loads(output.read_text(encoding="utf-8"))
        return data.get("pages", [])


def _to_page(img: Image.Image, data: dict) -> ocr_engine.OcrPage:
    page = ocr_engine.OcrPage(width=img.width, height=img.height, image=img.convert("RGB"))
    for item in data.get("words", []):
        text = str(item.get("text", "")).strip()
        if not text:
            continue
        word = ocr_engine.Word(
            text=text,
            x0=float(item.get("x0", 0.0)),
            y0=float(item.get("y0", 0.0)),
            x1=float(item.get("x1", 0.0)),
            y1=float(item.get("y1", 0.0)),
        )
        page.lines.append(
            ocr_engine.Line(
                text=text,
                words=[word],
                x0=word.x0,
                y0=word.y0,
                x1=word.x1,
                y1=word.y1,
            )
        )
    page.v_lines, page.h_lines = ocr_engine.detect_grid_lines(img)
    return page


def ocr_image(img: Image.Image) -> ocr_engine.OcrPage:
    with tempfile.TemporaryDirectory(prefix="muhawwil_paddle_img_") as temp_dir:
        image_path = Path(temp_dir) / "page.png"
        img.save(image_path, format="PNG")
        pages = _run_worker([image_path])
    return _to_page(img, pages[0] if pages else {})


def ocr_pdf(path, dpi: int = 250, progress=None) -> list[ocr_engine.OcrPage]:
    import pymupdf

    doc = pymupdf.open(str(path))
    try:
        count = doc.page_count
        with tempfile.TemporaryDirectory(prefix="muhawwil_paddle_pdf_") as temp_dir:
            temp = Path(temp_dir)
            images: list[Image.Image] = []
            paths: list[Path] = []
            native: list[list] = []
            rects: list = []
            for index in range(count):
                pdf_page = doc.load_page(index)
                pix = pdf_page.get_pixmap(dpi=dpi)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                images.append(img)
                image_path = temp / f"page_{index:03d}.png"
                img.save(image_path, format="PNG")
                paths.append(image_path)
                native.append(pdf_page.get_text("words"))
                rects.append(pdf_page.rect)
            page_data = _run_worker(paths)
    finally:
        doc.close()

    pages: list[ocr_engine.OcrPage] = []
    for index, img in enumerate(images):
        page = _to_page(img, page_data[index] if index < len(page_data) else {})
        if index < len(native) and index < len(rects):
            ocr_engine._attach_native_words(page, native[index], rects[index])
        pages.append(page)
    if progress:
        for index, _ in enumerate(pages, start=1):
            progress(index, len(pages))
    return pages
