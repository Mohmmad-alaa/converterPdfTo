"""PaddleOCR worker — يُشغَّل ببيئة Python 3.13 المنفصلة (paddle_runtime)."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def main() -> int:
    parser = argparse.ArgumentParser(description="Muhawwil PaddleOCR worker")
    parser.add_argument("--input", nargs="+", required=True, help="Image files")
    parser.add_argument("--output", required=True, help="Output JSON file")
    parser.add_argument("--det-model", default="PP-OCRv5_mobile_det")
    parser.add_argument("--rec-model", default="arabic_PP-OCRv5_mobile_rec")
    parser.add_argument("--min-score", type=float, default=0.25)
    args = parser.parse_args()

    cache = ROOT / "paddle_runtime" / "paddlex_cache"
    os.environ.setdefault("PADDLE_PDX_CACHE_HOME", str(cache))
    os.environ.setdefault("PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK", "True")
    os.environ.setdefault("GLOG_minloglevel", "2")

    from paddleocr import PaddleOCR

    ocr = PaddleOCR(
        lang="ar",
        text_detection_model_name=args.det_model,
        text_recognition_model_name=args.rec_model,
        use_doc_orientation_classify=False,
        use_doc_unwarping=False,
        use_textline_orientation=False,
    )

    pages = []
    for image_path in args.input:
        result = ocr.predict(image_path)
        words = []
        for item in result:
            data = item.json["res"] if hasattr(item, "json") else item["res"]
            texts = data.get("rec_texts") or []
            polys = data.get("rec_polys") or data.get("dt_polys") or []
            scores = data.get("rec_scores") or []
            for index, text in enumerate(texts):
                text = str(text).strip()
                if not text or index >= len(polys):
                    continue
                score = float(scores[index]) if index < len(scores) else 1.0
                if score < args.min_score:
                    continue
                poly = polys[index]
                xs = [float(point[0]) for point in poly]
                ys = [float(point[1]) for point in poly]
                words.append(
                    {
                        "text": text,
                        "x0": min(xs),
                        "y0": min(ys),
                        "x1": max(xs),
                        "y1": max(ys),
                        "score": score,
                    }
                )
        pages.append({"words": words})

    Path(args.output).write_text(json.dumps({"pages": pages}, ensure_ascii=False), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
