"""
محوّل — خدمة الويب (FastAPI)
============================
• GET  /                واجهة التطبيق
• POST /api/convert     استقبال الملفات + الصيغة الهدف وإرجاع الناتج
• GET  /api/health      فحص الجاهزية
"""

from __future__ import annotations

import importlib
import re
import shutil
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask
from starlette.concurrency import run_in_threadpool

import ai_engine

BASE = Path(__file__).resolve().parent
STATIC = BASE / "static"
WORK_ROOT = BASE / "work"
WORK_ROOT.mkdir(exist_ok=True)

MAX_TOTAL_BYTES = 120 * 1024 * 1024  # 120 ميجابايت إجمالًا
MAX_FILES = 30
ALLOWED_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif"}
TARGET_EXTS = {"docx", "xlsx", "pptx", "searchable"}
APP_VERSION = "1.4.0"
APP_BUILD = "2026-12-14"
JOBS: dict[str, dict] = {}
JOBS_LOCK = threading.Lock()

app = FastAPI(title="محوّل — PDF & صور إلى Office", docs_url=None, redoc_url=None)


@app.get("/api/health")
async def health():
    return {"status": "ok"}


@app.get("/api/version")
async def version():
    return {"version": APP_VERSION, "build": APP_BUILD}


@app.get("/api/doctor")
def doctor():
    """فحص سريع للمكتبات داخل الحزمة — مفيد لتشخيص أخطاء ImportError."""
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
    ]
    missing = []
    for name in modules:
        try:
            importlib.import_module(name)
        except Exception as exc:  # noqa: BLE001
            missing.append({"module": name, "error": f"{type(exc).__name__}: {exc}"})
    try:
        import paddle_engine

        paddle_ok = paddle_engine.available()
    except Exception:
        paddle_ok = False
    return {
        "status": "ok" if not missing else "missing",
        "python": sys.version,
        "missing": missing,
        "paddle_available": paddle_ok,
    }


def _safe_stem(name: str) -> str:
    stem = Path(name or "ملف").stem
    cleaned = "".join(ch for ch in stem if ch.isalnum() or ch in " _-()[]").strip()
    return (cleaned or "ملف")[:60]


def _strip_prefix(path: Path) -> Path:
    """يزيل بادئة الترتيب (00_) التي أُضيفت لاسم الملف المؤقت."""
    clean = re.sub(r"^\d{2}_", "", path.name)
    if clean and clean != path.name:
        target = path.with_name(clean)
        try:
            path.rename(target)
            return target
        except OSError:
            return path
    return path


def _run(
    paths: list[Path],
    target: str,
    job_dir: Path,
    use_ocr: bool = True,
    fidelity: bool = True,
    engine: str = "local",
    api_key: str | None = None,
    progress=None,
):
    """ينفّذ التحويل داخل خيط منفصل (عمليات معالجة ثقيلة)."""
    converters = importlib.import_module("converters")
    out_dir = job_dir / "out"
    out_dir.mkdir(exist_ok=True)
    work_dir = job_dir / "tmp"
    work_dir.mkdir(exist_ok=True)

    images = [p for p in paths if converters.is_image(p)]

    # عدة صور فقط -> تُدمج في ملف واحد (كل صورة صفحة/شريحة/صف)
    if len(paths) > 1 and len(images) == len(paths):
        dst, meta = converters.convert(
            paths, target, out_dir, work_dir, use_ocr=use_ocr, fidelity=fidelity, engine=engine, api_key=api_key, progress=progress
        )
        return _strip_prefix(dst), {**meta, "files": len(paths), "zipped": False}

    # ملف واحد
    if len(paths) == 1:
        dst, meta = converters.convert(
            paths, target, out_dir, work_dir, use_ocr=use_ocr, fidelity=fidelity, engine=engine, api_key=api_key, progress=progress
        )
        return _strip_prefix(dst), {**meta, "files": 1, "zipped": False}

    # خلط PDF وصور (أو عدة PDF) -> ملف لكل مدخل ثم ZIP
    produced: list[Path] = []
    for index, src in enumerate(paths):
        if progress:
            progress(10 + int(80 * index / max(1, len(paths))), f"جارٍ تحويل الملف {index + 1} من {len(paths)}...")
        dst, _ = converters.convert(
            [src], target, out_dir, work_dir, use_ocr=use_ocr, fidelity=fidelity, engine=engine, api_key=api_key
        )
        produced.append(dst)

    zip_path = out_dir / f"محوّل_{target}_{len(produced)}_ملفات.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in produced:
            zf.write(item, arcname=item.name)
            item.unlink(missing_ok=True)
    return zip_path, {"files": len(produced), "zipped": True}


async def _save_uploads(files: list[UploadFile], job_dir: Path) -> list[Path]:
    saved: list[Path] = []
    total = 0
    for index, upload in enumerate(files):
        ext = Path(upload.filename or "").suffix.lower()
        if ext not in ALLOWED_EXTS:
            raise HTTPException(400, f"صيغة غير مدعومة: {ext or upload.filename}")
        data = await upload.read()
        total += len(data)
        if total > MAX_TOTAL_BYTES:
            raise HTTPException(413, "الحجم الإجمالي يتجاوز 120 ميجابايت.")
        if not data:
            raise HTTPException(400, f"الملف فارغ: {upload.filename}")
        stem = _safe_stem(upload.filename or f"file{index}")
        dest = job_dir / f"{index:02d}_{stem}{ext}"
        dest.write_bytes(data)
        saved.append(dest)
    return saved


def _job_error_detail(exc: Exception) -> str:
    if isinstance(exc, HTTPException):
        return str(exc.detail)
    if isinstance(exc, ValueError):
        return str(exc)
    if isinstance(exc, ai_engine.AiEngineError):
        return str(exc)
    if isinstance(exc, ImportError):
        module = getattr(exc, "name", None) or str(exc)
        return f"مكتبة ناقصة داخل الحزمة: {module}"
    traceback.print_exc()
    return f"تعذّر إكمال التحويل ({type(exc).__name__}). تأكد أن الملف سليم وغير محمي بكلمة مرور."


def _job_update(job_id: str, **fields) -> None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job:
            job.update(fields)


def _run_job(job_id: str, saved: list[Path], target: str, job_dir: Path, use_ocr: bool, fidelity: bool, engine: str, api_key: str | None) -> None:
    _job_update(job_id, status="running", percent=2, message="جارٍ تجهيز التحويل...")
    stop = threading.Event()

    def heartbeat() -> None:
        while not stop.wait(0.6):
            with JOBS_LOCK:
                job = JOBS.get(job_id)
                if not job or job.get("status") != "running":
                    return
                current = int(job.get("percent", 0))
                if current < 90:
                    job["percent"] = min(90, current + 1)

    def progress(percent: int, message: str = "") -> None:
        with JOBS_LOCK:
            job = JOBS.get(job_id)
            if not job:
                return
            job["percent"] = max(int(job.get("percent", 0)), min(99, int(percent)))
            if message:
                job["message"] = message

    threading.Thread(target=heartbeat, daemon=True).start()
    try:
        out_path, meta = _run(saved, target, job_dir, use_ocr, fidelity, engine, api_key, progress=progress)
        if not out_path.exists() or out_path.stat().st_size == 0:
            raise RuntimeError("الناتج فارغ — قد يكون الملف تالفًا أو محميًا.")
        _job_update(
            job_id,
            status="done",
            percent=100,
            message="تم التحويل بنجاح",
            out_path=str(out_path),
            name=out_path.name,
            meta=meta,
        )
    except Exception as exc:  # noqa: BLE001
        _job_update(job_id, status="error", message=_job_error_detail(exc))
    finally:
        stop.set()


@app.post("/api/jobs")
async def start_job(
    target: str = Form(...),
    files: list[UploadFile] = File(...),
    ocr: str = Form("1"),
    fid: str = Form("1"),
    engine: str = Form("local"),
    apiKey: str = Form(""),
):
    target = (target or "").lower().strip()
    use_ocr = str(ocr).lower() not in {"0", "false", "off", "no"}
    fidelity = str(fid).lower() not in {"0", "false", "off", "no"}
    engine_choice = str(engine).lower().strip()
    custom_key = str(apiKey).strip() or None
    if target not in TARGET_EXTS:
        raise HTTPException(400, "صيغة الهدف غير مدعومة.")
    if engine_choice not in {"local", "ai", "paddle"}:
        raise HTTPException(400, "محرك المعالجة غير مدعوم.")
    if engine_choice == "paddle":
        import paddle_engine

        if not paddle_engine.available():
            raise HTTPException(400, "PaddleOCR غير مثبت. فك ضغط حزمة PaddleOCR داخل مجلد التطبيق ثم أعد المحاولة.")
    if not files:
        raise HTTPException(400, "لم يتم اختيار أي ملف.")
    if len(files) > MAX_FILES:
        raise HTTPException(400, f"الحد الأقصى {MAX_FILES} ملفًا في المرة الواحدة.")

    job_dir = Path(tempfile.mkdtemp(prefix="muhawwil_", dir=str(WORK_ROOT)))
    try:
        saved = await _save_uploads(files, job_dir)
    except Exception:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise

    job_id = uuid.uuid4().hex
    with JOBS_LOCK:
        JOBS[job_id] = {
            "status": "queued",
            "percent": 0,
            "message": "في قائمة الانتظار...",
            "job_dir": str(job_dir),
            "created": time.time(),
        }
    threading.Thread(
        target=_run_job,
        args=(job_id, saved, target, job_dir, use_ocr, fidelity, engine_choice, custom_key),
        daemon=True,
    ).start()
    return JSONResponse({"job_id": job_id})


@app.get("/api/jobs/{job_id}")
async def job_status(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            raise HTTPException(404, "مهمة التحويل غير موجودة.")
        data = {
            "status": job.get("status", "queued"),
            "percent": int(job.get("percent", 0)),
            "message": job.get("message", ""),
            "name": job.get("name", ""),
        }
    return JSONResponse(data)


@app.get("/api/jobs/{job_id}/result")
async def job_result(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            raise HTTPException(404, "مهمة التحويل غير موجودة.")
        if job.get("status") != "done":
            raise HTTPException(409, "التحويل لم يكتمل بعد.")
        out_path = Path(job["out_path"])
        job_dir = Path(job["job_dir"])
        name = job.get("name") or out_path.name
    if not out_path.exists():
        raise HTTPException(404, "الملف الناتج غير موجود.")

    def cleanup() -> None:
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        shutil.rmtree(job_dir, ignore_errors=True)

    headers = {
        "X-Output-Name": quote(name),
        "Cache-Control": "no-store",
    }
    return FileResponse(
        path=str(out_path),
        filename=name,
        media_type="application/octet-stream",
        headers=headers,
        background=BackgroundTask(cleanup),
    )


@app.post("/api/convert")
async def convert(
    target: str = Form(...),
    files: list[UploadFile] = File(...),
    ocr: str = Form("1"),
    fid: str = Form("1"),
    engine: str = Form("local"),
    apiKey: str = Form(""),
):
    target = (target or "").lower().strip()
    use_ocr = str(ocr).lower() not in {"0", "false", "off", "no"}
    fidelity = str(fid).lower() not in {"0", "false", "off", "no"}
    engine_choice = str(engine).lower().strip()
    custom_key = str(apiKey).strip() or None
    if target not in TARGET_EXTS:
        raise HTTPException(400, "صيغة الهدف غير مدعومة.")
    if engine_choice not in {"local", "ai", "paddle"}:
        raise HTTPException(400, "محرك المعالجة غير مدعوم.")
    if engine_choice == "paddle":
        import paddle_engine

        if not paddle_engine.available():
            raise HTTPException(
                400,
                "PaddleOCR غير مثبت. فك ضغط حزمة PaddleOCR داخل مجلد التطبيق ثم أعد المحاولة.",
            )
    if not files:
        raise HTTPException(400, "لم يتم اختيار أي ملف.")
    if len(files) > MAX_FILES:
        raise HTTPException(400, f"الحد الأقصى {MAX_FILES} ملفًا في المرة الواحدة.")

    job_dir = Path(tempfile.mkdtemp(prefix="muhawwil_", dir=str(WORK_ROOT)))
    cleanup = BackgroundTask(shutil.rmtree, str(job_dir), ignore_errors=True)

    saved: list[Path] = []
    total = 0
    try:
        for index, upload in enumerate(files):
            ext = Path(upload.filename or "").suffix.lower()
            if ext not in ALLOWED_EXTS:
                raise HTTPException(400, f"صيغة غير مدعومة: {ext or upload.filename}")
            data = await upload.read()
            total += len(data)
            if total > MAX_TOTAL_BYTES:
                raise HTTPException(413, "الحجم الإجمالي يتجاوز 120 ميجابايت.")
            if not data:
                raise HTTPException(400, f"الملف فارغ: {upload.filename}")

            stem = _safe_stem(upload.filename or f"file{index}")
            dest = job_dir / f"{index:02d}_{stem}{ext}"
            dest.write_bytes(data)
            saved.append(dest)

        try:
            out_path, meta = await run_in_threadpool(
                _run, saved, target, job_dir, use_ocr, fidelity, engine_choice, custom_key
            )
        except HTTPException:
            raise
        except ValueError as exc:
            raise HTTPException(400, str(exc))
        except ai_engine.AiEngineError as exc:
            raise HTTPException(502, str(exc))
        except ImportError as exc:
            traceback.print_exc()
            module = getattr(exc, "name", None) or str(exc)
            raise HTTPException(500, f"مكتبة ناقصة داخل الحزمة: {module}")
        except Exception as exc:  # noqa: BLE001
            traceback.print_exc()
            raise HTTPException(
                500, f"تعذّر إكمال التحويل ({type(exc).__name__}). تأكد أن الملف سليم وغير محمي بكلمة مرور."
            )

        if not out_path.exists() or out_path.stat().st_size == 0:
            raise HTTPException(500, "الناتج فارغ — قد يكون الملف تالفًا أو محميًا.")

        headers = {
            "X-Output-Name": quote(out_path.name),
            "X-Meta": str(meta.get("files", 1)),
            "Cache-Control": "no-store",
        }
        return FileResponse(
            path=str(out_path),
            filename=out_path.name,
            media_type="application/octet-stream",
            headers=headers,
            background=cleanup,
        )
    except HTTPException:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise
    except Exception:
        shutil.rmtree(job_dir, ignore_errors=True)
        raise


@app.exception_handler(HTTPException)
async def http_exc_handler(request, exc: HTTPException):
    return JSONResponse({"detail": exc.detail}, status_code=exc.status_code)


app.mount("/", StaticFiles(directory=str(STATIC), html=True), name="static")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8000, log_level="info")
