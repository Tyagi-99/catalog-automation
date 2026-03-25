from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

import openpyxl

from .ai import OpenAIExtractor
from .config import Settings, ensure_dir
from .exporters import write_excel, write_json_exports, write_powerpoint
from .models import CatalogRecord, InputProduct, ProductSource
from .ocr import extract_ocr_text
from .vendors import fetch_vendor_text

ProgressCallback = Callable[[int, int, CatalogRecord], None]


def _normalize_header(value: object) -> str:
    normalized = re.sub(r"[^a-z0-9]+", "_", str(value or "").strip().lower())
    return normalized.strip("_")


def load_products(input_path: Path, max_products: int | None = None) -> list[InputProduct]:
    workbook = openpyxl.load_workbook(input_path)
    sheet = workbook.active
    headers = [_normalize_header(cell.value) for cell in sheet[1]]

    products: list[InputProduct] = []
    for row_index, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        if not any(row):
            continue

        raw = dict(zip(headers, row))
        image_value = str(raw.get("image_path") or "").strip()
        if not image_value:
            raise ValueError(f"Row {row_index} is missing image_path.")

        image_path = Path(image_value)
        if not image_path.is_absolute():
            image_path = (input_path.parent / image_path).resolve()
        if not image_path.exists():
            raise FileNotFoundError(f"Row {row_index} references a missing image: {image_path}")

        product_id = str(raw.get("product_id") or image_path.stem).strip() or f"ITEM-{row_index - 1:03d}"
        product = InputProduct(
            product_id=product_id,
            image_path=image_path,
            short_description=str(raw.get("short_description") or "").strip() or None,
            vendor_url=str(raw.get("vendor_url") or "").strip() or None,
        )
        products.append(product)

        if max_products is not None and len(products) >= max_products:
            break

    return products


def _trim_preview(text: str | None, limit: int = 600) -> str | None:
    if not text:
        return None
    compact = "\n".join(line for line in text.splitlines() if line.strip())
    return compact[:limit]


def _score_record(feature_count: int, overview_count: int, dimension_count: int, has_ocr: bool, has_vendor: bool) -> tuple[float, bool, list[str]]:
    score = 0.35
    notes: list[str] = []

    if has_ocr:
        score += 0.25
    else:
        notes.append("No OCR text detected; result depends more heavily on image understanding.")

    if has_vendor:
        score += 0.15

    if feature_count >= 4:
        score += 0.10
    else:
        notes.append("Fewer than four features were extracted.")

    if overview_count >= 3:
        score += 0.08
    else:
        notes.append("Overview section is thin and may need review.")

    if dimension_count >= 2:
        score += 0.07
    else:
        notes.append("Dimensions section is sparse.")

    score = round(min(score, 0.99), 2)
    needs_review = score < 0.72 or len(notes) > 1
    return score, needs_review, notes


def run_pipeline(
    input_path: Path,
    output_dir: Path,
    settings: Settings,
    max_products: int | None = None,
    skip_vendor_fetch: bool = False,
    progress_callback: ProgressCallback | None = None,
) -> list[CatalogRecord]:
    ensure_dir(output_dir)
    products = load_products(input_path, max_products=max_products)
    extractor = OpenAIExtractor(settings)
    records: list[CatalogRecord] = []
    total_products = len(products)

    for index, product in enumerate(products, start=1):
        ocr_result = extract_ocr_text(product.image_path)
        vendor_text: str | None = None
        fetched_source_url: str | None = None

        try:
            if not skip_vendor_fetch and product.vendor_url:
                vendor_text, fetched_source_url = fetch_vendor_text(
                    product.vendor_url,
                    timeout=settings.request_timeout,
                    char_limit=settings.vendor_text_char_limit,
                )

            extraction = extractor.extract(product, ocr_result.text, vendor_text)
            score, needs_review, review_notes = _score_record(
                feature_count=len(extraction.key_features),
                overview_count=len(extraction.product_overview),
                dimension_count=len(extraction.dimensions),
                has_ocr=bool(ocr_result.text.strip()),
                has_vendor=bool(vendor_text),
            )
            review_notes.extend(ocr_result.warnings)

            method_parts = ["image"]
            if ocr_result.text.strip():
                method_parts.insert(0, "ocr")
            if vendor_text:
                method_parts.append("vendor")
            method_parts.append("ai")

            record = CatalogRecord(
                product_id=product.product_id,
                title=extraction.title,
                subtitle=extraction.subtitle,
                product_overview=extraction.product_overview,
                key_features=extraction.key_features,
                specifications=extraction.specifications,
                dimensions=extraction.dimensions,
                additional_details=extraction.additional_details,
                color_options=extraction.color_options,
                source=ProductSource(
                    image_path=str(product.image_path),
                    input_description=product.short_description,
                    vendor_url=product.vendor_url,
                    fetched_source_url=fetched_source_url,
                    extraction_method="+".join(method_parts),
                    extraction_confidence=score,
                    needs_review=needs_review,
                    review_notes=review_notes,
                    ocr_text_preview=_trim_preview(ocr_result.text),
                    vendor_text_preview=_trim_preview(vendor_text),
                ),
            )
        except Exception as exc:
            fallback_title = product.short_description or product.product_id
            review_notes = [f"Extraction failed: {exc}"]
            review_notes.extend(ocr_result.warnings)
            record = CatalogRecord(
                product_id=product.product_id,
                title=fallback_title,
                subtitle="Needs manual review",
                product_overview=[],
                key_features=[],
                specifications=[],
                dimensions=[],
                additional_details=[],
                color_options=[],
                source=ProductSource(
                    image_path=str(product.image_path),
                    input_description=product.short_description,
                    vendor_url=product.vendor_url,
                    fetched_source_url=fetched_source_url,
                    extraction_method="failed",
                    extraction_confidence=0.0,
                    needs_review=True,
                    review_notes=review_notes,
                    ocr_text_preview=_trim_preview(ocr_result.text),
                    vendor_text_preview=_trim_preview(vendor_text),
                ),
            )

        records.append(record)
        if progress_callback is not None:
            progress_callback(index, total_products, record)

    write_json_exports(records, output_dir)
    write_excel(records, output_dir / "catalog_data.xlsx")
    write_powerpoint(records, output_dir / "catalog_slides.pptx", settings)
    return records
