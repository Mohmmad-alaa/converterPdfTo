"""Build a clean production ZIP for customer delivery."""
from __future__ import annotations

import hashlib
import shutil
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST_ROOT = ROOT / "dist"
APP_NAME = "Muhawwil"
VERSION = "1.2.0"
BUILD_DATE = date.today().isoformat()
BUILD_ID = datetime.now().strftime("%H%M")
TARGET_NAME = f"{APP_NAME}-{BUILD_ID}"
ZIP_NAME = f"{APP_NAME}-Production-{BUILD_DATE}-{BUILD_ID}"

FILES = [
    "ai_engine.py",
    "converters.py",
    "main.py",
    "ocr_engine.py",
    "requirements.txt",
    "run.bat",
    "launcher.py",
    "open_when_ready.ps1",
    "setup.bat",
    "setup.ps1",
    "doctor.bat",
    "diagnose.bat",
    "diagnose.py",
    "fix-pymupdf.bat",
    "paddle_worker.py",
    "paddle_engine.py",
    "install_paddle.bat",
    "make_searchable.bat",
    "make_searchable_pdf.py",
]
DIRS = ["static", "runtime"]

CLIENT_README = f"""محوّل — PDF والصور إلى Word و Excel و PowerPoint
الإصدار: {VERSION}
تاريخ البناء: {BUILD_DATE}

طريقة التشغيل
=============
1. فك ضغط الحزمة في مجلد على جهازك.
2. اضغط نقرًا مزدوجًا على: run.bat
3. سيفتح المتصفح تلقائيًا. غالبًا يكون العنوان http://127.0.0.1:8000،
   وإذا كان المنفذ 8000 مشغولًا سيختار التطبيق منفذًا آخر تلقائيًا.
4. اسحب ملف PDF أو صورة، اختر الصيغة، ثم اضغط تحويل.

لا تحتاج إلى تثبيت Python أو أي مكتبات؛ بيئة التشغيل مرفقة داخل مجلد runtime.

المتطلبات
=========
- Windows 10 أو Windows 11.
- يفضّل تثبيت لغة العربية وميزة OCR العربية في ويندوز.
- لا يحتاج إنترنت للتحويل المحلي.
- محرك Gemini اختياري ويحتاج إنترنت ومفتاح API.

إذا لم يعمل OCR العربي
=====================
شغّل: setup.bat
سيقوم بفحص ميزة OCR العربية ومحاولة تثبيتها (قد يطلب صلاحية مدير مرة واحدة).
أو ثبّتها يدويًا من:
Settings > Time & Language > Language & region > Arabic > Language options
> Optical character recognition

ملاحظات
=======
- الملفات تُعالج محليًا على جهازك ولا تُرفع لأي خدمة عند استخدام المحرك المحلي.
- عند اختيار Gemini تُرسل صفحات الملف إلى Google فقط.
- لإيقاف التطبيق: أغلق نافذة الأوامر السوداء.
- إذا ظهر تحذير Windows SmartScreen: اختر More info ثم Run anyway.
"""


def ignore(_dir: str, names: list[str]) -> set[str]:
    blocked = {".git", ".venv", "work", "out", "samples", "__pycache__", "dist"}
    return {
        name
        for name in names
        if name in blocked or name.endswith(".pyc") or name.endswith(".zip") or name == ".env"
    }


def main() -> None:
    if not (ROOT / "runtime" / "python.exe").exists():
        raise SystemExit("runtime/python.exe is missing; cannot build portable package.")

    target = DIST_ROOT / TARGET_NAME
    if target.exists():
        raise SystemExit(f"Build folder already exists: {target}")
    target.mkdir(parents=True)

    for name in FILES:
        src = ROOT / name
        if not src.exists():
            raise SystemExit(f"Missing required file: {name}")
        shutil.copy2(src, target / name)

    for name in DIRS:
        src = ROOT / name
        if not src.exists():
            raise SystemExit(f"Missing required folder: {name}")
        shutil.copytree(src, target / name, ignore=ignore)

    (target / "README-Client.txt").write_text(CLIENT_README, encoding="utf-8-sig")
    (target / "VERSION.txt").write_text(
        f"{APP_NAME}\nVersion: {VERSION}\nBuild: {BUILD_DATE}\n", encoding="utf-8"
    )

    archive_base = DIST_ROOT / ZIP_NAME
    archive_path = Path(shutil.make_archive(str(archive_base), "zip", root_dir=DIST_ROOT, base_dir=TARGET_NAME))
    digest = hashlib.sha256(archive_path.read_bytes()).hexdigest()
    (archive_path.with_suffix(".sha256")).write_text(
        f"{digest}  {archive_path.name}\n", encoding="ascii"
    )

    size_mb = archive_path.stat().st_size / (1024 * 1024)
    print(f"ZIP: {archive_path}")
    print(f"SIZE: {size_mb:.2f} MB")
    print(f"SHA256: {digest}")


if __name__ == "__main__":
    main()
