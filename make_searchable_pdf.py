"""إضافة طبقة نص عربية قابلة للبحث فوق PDF ممسوح دون تغيير شكله.

الاستخدام:
    runtime\\python.exe make_searchable_pdf.py input.pdf output.pdf --engine paddle --dpi 150
"""
from __future__ import annotations

import argparse
import io
import re
from pathlib import Path

import pymupdf
from PIL import Image
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ARABIC_RE = re.compile(r"[\u0600-\u06FF]")


def _arabic_ratio(text: str) -> float:
    letters = [ch for ch in text if ch.isalpha()]
    if not letters:
        return 0.0
    return sum(1 for ch in letters if ARABIC_RE.match(ch)) / len(letters)


def _font_path() -> str:
    for candidate in (
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\segoeui.ttf",
    ):
        if Path(candidate).exists():
            return candidate
    raise FileNotFoundError("لم يتم العثور على خط عربي في Windows.")


def _ocr_pages(pdf_path: Path, engine: str, dpi: int):
    if engine == "paddle":
        import paddle_engine

        if paddle_engine.available():
            return paddle_engine.ocr_pdf(pdf_path, dpi=dpi)
        print("PaddleOCR غير مثبت — سيتم استخدام Windows OCR المحلي.")
    import ocr_engine

    return ocr_engine.ocr_pdf(pdf_path, dpi=dpi)


def _draw_line(c, text: str, x: float, baseline: float, font_size: float, font_name: str) -> None:
    """يرسم نصًا غير مرئي بحيث يستخرج PDF النص العربي بترتيبه المنطقي."""
    text = text.strip()
    if not text:
        return
    c.setFont(font_name, font_size)
    if _arabic_ratio(text) > 0.5:
        # ReportLab يرسم الحروف العربية من اليمين لليسار؛ عكس السلسلة يجعل الاستخراج منطقيًا.
        draw_text = text[::-1]
        obj = c.beginText(x, baseline)
        obj.setTextRenderMode(3)
        obj.textLine(draw_text)
        c.drawText(obj)
        return

    # سطر مختلط (عربي + أرقام/لاتيني): نرسم كل رمز منفصلًا للحفاظ على قابلية البحث.
    cursor = x
    for token in text.split():
        draw_token = token[::-1] if _arabic_ratio(token) > 0.5 else token
        obj = c.beginText(cursor, baseline)
        obj.setTextRenderMode(3)
        obj.textLine(draw_token)
        c.drawText(obj)
        try:
            cursor += pdfmetrics.stringWidth(draw_token, font_name, font_size) + font_size * 0.25
        except Exception:
            cursor += font_size * len(draw_token) * 0.5


def make_searchable(input_pdf: Path, output_pdf: Path, engine: str = "paddle", dpi: int = 150, progress=None) -> None:
    import tempfile

    def _notify(percent: int, message: str = "") -> None:
        if progress:
            try:
                progress(max(0, min(99, int(percent))), message)
            except Exception:
                pass

    source = pymupdf.open(str(input_pdf))
    _notify(5, "جارٍ قراءة صفحات PDF...")
    pages = _ocr_pages(input_pdf, engine, dpi)
    _notify(60, "جارٍ إضافة طبقة النص غير المرئية...")
    font_name = "MuhawwilArabic"
    pdfmetrics.registerFont(TTFont(font_name, _font_path()))

    with tempfile.TemporaryDirectory(prefix="muhawwil_searchable_") as temp_dir:
        overlay_path = Path(temp_dir) / "overlay.pdf"
        overlay_canvas = canvas.Canvas(str(overlay_path))
        for page_index, (page, ocr_page) in enumerate(zip(source, pages), start=1):
            width = page.rect.width
            height = page.rect.height
            overlay_canvas.setPageSize((width, height))
            if ocr_page.width <= 0 or ocr_page.height <= 0:
                overlay_canvas.showPage()
                continue
            sx = width / ocr_page.width
            sy = height / ocr_page.height
            for line in ocr_page.lines:
                text = line.text.strip()
                if not text:
                    continue
                font_size = max(4.0, (line.y1 - line.y0) * sy * 0.75)
                baseline = height - line.y1 * sy
                _draw_line(
                    overlay_canvas,
                    text,
                    line.x0 * sx,
                    baseline,
                    font_size,
                    font_name,
                )
            overlay_canvas.showPage()
            _notify(60 + int(35 * page_index / max(1, len(pages))), "جارٍ إضافة طبقة النص غير المرئية...")
        overlay_canvas.save()

        overlay = pymupdf.open(str(overlay_path))
        for index, page in enumerate(source):
            if index < overlay.page_count:
                page.show_pdf_page(page.rect, overlay, index, overlay=True)
        overlay.close()
        output_pdf.parent.mkdir(parents=True, exist_ok=True)
        source.save(str(output_pdf), garbage=3, deflate=True)
        source.close()
    print(f"Searchable PDF: {output_pdf}")
    print(f"Pages: {len(pages)}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Add an invisible Arabic searchable text layer to a PDF.")
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path, nargs="?")
    parser.add_argument("--engine", choices=("paddle", "local"), default="paddle")
    parser.add_argument("--dpi", type=int, default=150)
    args = parser.parse_args()
    output = args.output or args.input.with_name(args.input.stem + "_searchable.pdf")
    make_searchable(args.input, output, engine=args.engine, dpi=args.dpi)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
