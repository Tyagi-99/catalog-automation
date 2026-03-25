from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


@dataclass(slots=True)
class OCRResult:
    text: str
    line_count: int
    engine_name: str
    warnings: list[str]


_engine = None


def _get_engine():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR

        _engine = RapidOCR()
    return _engine


def extract_ocr_text(image_path: Path) -> OCRResult:
    warnings: list[str] = []

    try:
        engine = _get_engine()
    except ImportError:
        return OCRResult(
            text="",
            line_count=0,
            engine_name="unavailable",
            warnings=["rapidocr-onnxruntime is not installed; falling back to image-only AI extraction."],
        )

    result, _elapsed = engine(str(image_path))
    if not result:
        return OCRResult(
            text="",
            line_count=0,
            engine_name="RapidOCR",
            warnings=["OCR did not detect readable text in the image."],
        )

    sorted_lines = sorted(result, key=lambda item: (min(point[1] for point in item[0]), min(point[0] for point in item[0])))
    lines = [item[1].strip() for item in sorted_lines if item[1].strip()]
    text = "\n".join(lines)

    return OCRResult(
        text=text,
        line_count=len(lines),
        engine_name="RapidOCR",
        warnings=warnings,
    )

