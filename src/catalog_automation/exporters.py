from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

from .config import Settings, ensure_dir
from .models import CatalogRecord, LabeledValue


def _format_pairs(items: list[LabeledValue], limit: int | None = None) -> list[str]:
    rows = [f"{item.label}: {item.value}" for item in items if item.label and item.value]
    if limit is not None:
        return rows[:limit]
    return rows


def _multiline(rows: list[str]) -> str:
    return "\n".join(rows)


def _soften_text(rows: list[str], limit: int) -> list[str]:
    output: list[str] = []
    for row in rows:
        cleaned = " ".join(row.split())
        if len(cleaned) > limit:
            cleaned = f"{cleaned[: limit - 1].rstrip()}..."
        output.append(cleaned)
    return output


def _normalize_text(value: str | None) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip(" \t\r\n:;,.-")


def _sentence_case(value: str) -> str:
    text = _normalize_text(value)
    if not text:
        return text
    return text[0].upper() + text[1:]


def _limit_words(value: str, max_words: int = 7) -> str:
    words = _normalize_text(value).split()
    if len(words) <= max_words:
        return " ".join(words)
    return " ".join(words[:max_words])


def _all_pairs(record: CatalogRecord) -> list[LabeledValue]:
    return [*record.product_overview, *record.specifications, *record.additional_details, *record.dimensions]


def _find_first(record: CatalogRecord, keywords: tuple[str, ...]) -> str | None:
    for item in _all_pairs(record):
        label = item.label.lower()
        if any(keyword in label for keyword in keywords):
            return _normalize_text(item.value)
    for item in _all_pairs(record):
        value = item.value.lower()
        if any(keyword in value for keyword in keywords):
            return _normalize_text(item.value)
    return None


def _has_keyword(record: CatalogRecord, keywords: tuple[str, ...]) -> bool:
    haystacks = [record.title, record.subtitle or "", *record.key_features]
    haystacks.extend(f"{item.label} {item.value}" for item in _all_pairs(record))
    blob = " ".join(_normalize_text(item).lower() for item in haystacks)
    return any(keyword in blob for keyword in keywords)


def _normalize_material_term(value: str | None) -> str:
    text = _normalize_text(value).lower()
    if not text:
        return "Metal and Fiber"
    if "mdf" in text:
        return "MDF"
    if "wood" in text:
        return "Wood"
    if "plastic" in text or "pp" in text or "poly" in text or "fiber" in text:
        return "Fiber"
    if "metal" in text or "steel" in text or "iron" in text:
        return "Metal"
    return _sentence_case(_limit_words(value or "", 3))


def _main_material(record: CatalogRecord) -> str:
    material_value = _find_first(record, ("material", "top", "seat", "chair", "frame"))
    material = _normalize_material_term(material_value)
    if material in {"MDF", "Wood"}:
        return f"{material} top"
    if material == "Metal":
        return "Metal frame"
    if material == "Fiber":
        return "Fiber chair"
    return material


def _usage_text(record: CatalogRecord) -> str:
    usage = _find_first(record, ("use", "application", "suitable", "fit"))
    if usage:
        lowered = usage.lower()
        if any(keyword in lowered for keyword in ("classroom", "school", "study", "student", "training")):
            return "Classroom use"
        if "indoor" in lowered:
            return "Indoor use"
        return _sentence_case(_limit_words(usage, 4))
    return "Classroom use"


def _color_text(record: CatalogRecord) -> str | None:
    if record.color_options:
        return _sentence_case(_limit_words(" and ".join(record.color_options[:2]), 4))
    color_value = _find_first(record, ("color", "finish"))
    if color_value:
        return _sentence_case(_limit_words(color_value, 4))
    return None


def _model_text(record: CatalogRecord) -> str | None:
    model = _find_first(record, ("model", "model no"))
    if model:
        return model
    subtitle = _normalize_text(record.subtitle)
    if subtitle.lower().startswith("model "):
        return subtitle.split(" ", 1)[1]
    return None


def _type_text(record: CatalogRecord) -> str | None:
    return _find_first(record, ("type", "category", "product type"))


def _material_text(record: CatalogRecord) -> str | None:
    frame = "Metal" if _has_keyword(record, ("metal", "steel", "iron")) else ""
    top = ""
    if _has_keyword(record, ("mdf",)):
        top = "MDF"
    elif _has_keyword(record, ("wood",)):
        top = "Wood"
    seat = "Fiber" if _has_keyword(record, ("plastic", "pp", "poly", "fiber")) else ""
    parts = [part for part in (frame, top, seat) if part]
    if not parts:
        return None
    if len(parts) == 1:
        return parts[0]
    if len(parts) == 2:
        return f"{parts[0]} and {parts[1]}"
    return f"{parts[0]}, {parts[1]} and {parts[2]}"


def _packaging_text(record: CatalogRecord) -> str | None:
    packaging = _find_first(record, ("packaging", "assembly", "stock", "moq"))
    if packaging:
        return _sentence_case(_limit_words(packaging, 4))
    if _has_keyword(record, ("carton", "packed", "package")):
        return "Carton packed"
    return None


def _short_origin(value: str | None) -> str:
    text = _normalize_text(value)
    if not text:
        return "China"
    if "china" in text.lower():
        return "China"
    return _sentence_case(_limit_words(text, 2))


def _overview_fields(record: CatalogRecord) -> list[tuple[str, str]]:
    type_text = _type_text(record)
    product_source = record.title
    if len(_normalize_text(record.title).split()) > 7 and type_text:
        product_source = type_text
    elif record.source.input_description:
        product_source = record.source.input_description
    product = _sentence_case(_limit_words(product_source, 6))
    model = _model_text(record)
    origin = _find_first(record, ("origin", "country")) or None
    weight = _find_first(record, ("weight", "net weight", "gross weight")) or None
    material_text = _material_text(record)
    color_text = _color_text(record)
    packaging_text = _packaging_text(record)
    usage_text = _usage_text(record)

    fields: list[tuple[str, str]] = [("Product", product)]
    fields.append(("Model", model) if model else ("Type", _sentence_case(_limit_words(type_text or "Student desk and chair", 5))))
    fields.append(("Origin", _sentence_case(_limit_words(origin, 3))) if origin else ("Material", _sentence_case(_limit_words(material_text or "Metal and Fiber", 5))))
    fields.append(("Weight", _sentence_case(_limit_words(weight, 4))) if weight else ("Color", _sentence_case(_limit_words(color_text or "Standard finish", 4))))
    fields.append(("Use", usage_text) if usage_text else ("Packaging", _sentence_case(_limit_words(packaging_text or "Carton packed", 3))))
    return fields[:5]


def _pick_unique(items: list[str], fallback: list[str], limit: int) -> list[str]:
    picked: list[str] = []
    seen: set[str] = set()
    for source in (items, fallback):
        for item in source:
            normalized = _normalize_text(item)
            if not normalized:
                continue
            key = normalized.lower()
            if key in seen:
                continue
            seen.add(key)
            picked.append(_sentence_case(normalized))
            if len(picked) >= limit:
                return picked
    return picked[:limit]


def _fit_word_window(value: str, min_words: int = 7, max_words: int = 10, filler: str = "for daily classroom use") -> str:
    words = _normalize_text(value).split()
    if len(words) > max_words:
        words = words[:max_words]
    filler_words = filler.split()
    index = 0
    while len(words) < min_words and filler_words:
        words.append(filler_words[index % len(filler_words)])
        index += 1
    return " ".join(words[:max_words])


def _clean_forbidden_terms(value: str) -> str:
    text = _normalize_text(value)
    text = re.sub(r"\bprovides\b", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\bhelps\b", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\bdesigned for\b", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\bdesigned\b", "", text, flags=re.IGNORECASE)
    return _normalize_text(text)


def _feature_lines(record: CatalogRecord) -> list[str]:
    lines: list[str] = []
    if _has_keyword(record, ("adjust",)):
        lines.append("Adjustable height setting for growing student comfort")
    if _has_keyword(record, ("storage", "rack", "tray", "bin", "book")):
        lines.append("Built-in storage shelf keeps books and supplies ready")
    if _has_keyword(record, ("scratch", "waterproof", "melamine", "clean")):
        lines.append("Smooth easy-clean top suits daily classroom tasks")
    if _has_keyword(record, ("chair", "seat", "back")):
        lines.append("Comfortable fiber chair for focused classroom seating")
    if _has_keyword(record, ("metal", "steel", "frame", "sturdy", "durable")):
        lines.append("Durable metal frame for regular classroom use")
    lines.append("Built for long service in busy learning spaces")
    fallback = [
        "Durable metal frame for regular classroom use",
        "Comfortable fiber chair for focused classroom seating",
        "Smooth easy-clean top suits daily classroom tasks",
        "Built for long service in busy learning spaces",
    ]
    return [
        f"* {_fit_word_window(_clean_forbidden_terms(item), 7, 10, 'for school use')}"
        for item in _pick_unique(lines, fallback, 4)
    ]


def _specification_lines(record: CatalogRecord) -> list[str]:
    top_material = (
        "MDF top with smooth study writing surface"
        if _has_keyword(record, ("mdf",))
        else "Wood top with scratch-resistant coated classroom finish"
        if _has_keyword(record, ("wood",))
        else "Plastic top with durable easy-clean work surface"
    )
    seat_material = (
        "Fiber seat and back with ventilated pattern"
        if _has_keyword(record, ("plastic", "pp", "poly", "fiber"))
        else "Student chair included with complete desk set"
    )
    color = _color_text(record) or "Standard Color Finish"
    type_text = (_type_text(record) or "Classroom furniture").lower()
    color_line = f"{color} color options for school project orders"
    if _find_first(record, ("origin", "country")):
        origin_text = _short_origin(_find_first(record, ("origin", "country")))
        type_line = f"Made in {origin_text} for school furniture supply"
    else:
        type_line = f"{type_text} for classroom study and use"
    lines = [
        "Metal frame with strong classroom stability and durability",
        top_material,
        seat_material,
        color_line,
        type_line,
    ]
    fallback = [
        "Metal frame with strong classroom stability and durability",
        "MDF top with smooth study writing surface",
        "Fiber seat and back with ventilated pattern",
        "Standard color finish for school project orders",
        "Classroom furniture for classroom study and use",
    ]
    return [
        f"* {_fit_word_window(_clean_forbidden_terms(item), 7, 10, 'for school use')}"
        for item in _pick_unique(lines, fallback, 5)
    ]


def _dimension_lines(record: CatalogRecord) -> list[str]:
    lines: list[str] = []
    seen: set[str] = set()

    for item in record.dimensions:
        label = _sentence_case(_normalize_text(item.label))
        value = _normalize_text(item.value)
        key = f"{label}:{value}".lower()
        if key in seen:
            continue
        seen.add(key)
        lines.append(f"* {label}: {value}")

    for item in _all_pairs(record):
        lowered = item.label.lower()
        if "production" in lowered:
            continue
        if not any(keyword in lowered for keyword in ("weight", "capacity", "load")):
            continue
        label = _sentence_case(_normalize_text(item.label))
        value = _normalize_text(item.value)
        key = f"{label}:{value}".lower()
        if key in seen:
            continue
        seen.add(key)
        lines.append(f"* {label}: {value}")

    if lines:
        return lines[:4]

    return [
        "* Size: Standard dimensions for this product category",
        "* Design: Compact and space-efficient form factor",
    ]


def _slide_content(record: CatalogRecord) -> dict[str, list[str] | str]:
    overview = [f"* {label}: {_sentence_case(_limit_words(value, 6))}" for label, value in _overview_fields(record)]
    subtitle = f"{_sentence_case(_limit_words(_main_material(record), 3))} | {_usage_text(record)}"
    return {
        "title": _sentence_case(_normalize_text(record.title)),
        "subtitle": subtitle,
        "overview": overview,
        "features": _feature_lines(record),
        "specifications": _specification_lines(record),
        "dimensions": _dimension_lines(record),
    }


def write_json_exports(records: list[CatalogRecord], output_dir: Path) -> None:
    json_dir = ensure_dir(output_dir / "json")

    for record in records:
        path = json_dir / f"{record.product_id}.json"
        path.write_text(json.dumps(record.model_dump(mode="json"), indent=2), encoding="utf-8")

    aggregate_path = output_dir / "catalog_products.json"
    aggregate_path.write_text(
        json.dumps([record.model_dump(mode="json") for record in records], indent=2),
        encoding="utf-8",
    )


def write_excel(records: list[CatalogRecord], output_path: Path) -> None:
    workbook = openpyxl.Workbook()
    catalog_sheet = workbook.active
    catalog_sheet.title = "Catalog"
    review_sheet = workbook.create_sheet("Review Queue")

    headers = [
        "Product ID",
        "Title",
        "Subtitle",
        "Overview",
        "Features",
        "Specifications",
        "Dimensions",
        "Additional Details",
        "Colors",
        "Confidence",
        "Needs Review",
        "Review Notes",
        "Vendor URL",
        "Fetched Source URL",
        "Image Path",
    ]

    header_fill = PatternFill("solid", fgColor="27445D")
    header_font = Font(color="FFFFFF", bold=True)

    for index, header in enumerate(headers, start=1):
        cell = catalog_sheet.cell(row=1, column=index, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    widths = [14, 28, 20, 36, 42, 42, 36, 36, 18, 12, 12, 32, 28, 28, 32]
    for column_index, width in enumerate(widths, start=1):
        catalog_sheet.column_dimensions[openpyxl.utils.get_column_letter(column_index)].width = width

    review_headers = ["Product ID", "Title", "Confidence", "Review Notes", "Image Path", "Vendor URL"]
    for index, header in enumerate(review_headers, start=1):
        cell = review_sheet.cell(row=1, column=index, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        review_sheet.column_dimensions[openpyxl.utils.get_column_letter(index)].width = [14, 28, 12, 42, 32, 28][index - 1]

    review_row = 2
    for row_index, record in enumerate(records, start=2):
        catalog_sheet.cell(row=row_index, column=1, value=record.product_id)
        catalog_sheet.cell(row=row_index, column=2, value=record.title)
        catalog_sheet.cell(row=row_index, column=3, value=record.subtitle)
        catalog_sheet.cell(row=row_index, column=4, value=_multiline(_format_pairs(record.product_overview)))
        catalog_sheet.cell(row=row_index, column=5, value=_multiline(record.key_features))
        catalog_sheet.cell(row=row_index, column=6, value=_multiline(_format_pairs(record.specifications)))
        catalog_sheet.cell(row=row_index, column=7, value=_multiline(_format_pairs(record.dimensions)))
        catalog_sheet.cell(row=row_index, column=8, value=_multiline(_format_pairs(record.additional_details)))
        catalog_sheet.cell(row=row_index, column=9, value=", ".join(record.color_options))
        catalog_sheet.cell(row=row_index, column=10, value=record.source.extraction_confidence)
        catalog_sheet.cell(row=row_index, column=11, value="Yes" if record.source.needs_review else "No")
        catalog_sheet.cell(row=row_index, column=12, value=_multiline(record.source.review_notes))
        catalog_sheet.cell(row=row_index, column=13, value=record.source.vendor_url)
        catalog_sheet.cell(row=row_index, column=14, value=record.source.fetched_source_url)
        catalog_sheet.cell(row=row_index, column=15, value=record.source.image_path)

        for cell in catalog_sheet[row_index]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

        if record.source.needs_review:
            review_sheet.cell(row=review_row, column=1, value=record.product_id)
            review_sheet.cell(row=review_row, column=2, value=record.title)
            review_sheet.cell(row=review_row, column=3, value=record.source.extraction_confidence)
            review_sheet.cell(row=review_row, column=4, value=_multiline(record.source.review_notes))
            review_sheet.cell(row=review_row, column=5, value=record.source.image_path)
            review_sheet.cell(row=review_row, column=6, value=record.source.vendor_url)
            for cell in review_sheet[review_row]:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            review_row += 1

    workbook.save(output_path)


def _add_section_card(
    slide,
    left,
    top,
    width,
    height,
    title: str,
    lines: list[str],
    accent_rgb: tuple[int, int, int],
    empty_message: str = "Not available",
) -> None:
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(255, 255, 255)
    card.line.color.rgb = RGBColor(221, 226, 233)

    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, top, width, Inches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(*accent_rgb)
    accent.line.color.rgb = RGBColor(*accent_rgb)

    title_box = slide.shapes.add_textbox(left + Inches(0.18), top + Inches(0.14), width - Inches(0.36), Inches(0.28))
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    title_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    title_frame.clear()
    title_paragraph = title_frame.paragraphs[0]
    title_paragraph.text = title
    title_paragraph.font.size = Pt(13)
    title_paragraph.font.bold = True
    title_paragraph.font.color.rgb = RGBColor(49, 64, 87)

    body = slide.shapes.add_textbox(left + Inches(0.18), top + Inches(0.52), width - Inches(0.34), height - Inches(0.66))
    body_frame = body.text_frame
    body_frame.word_wrap = True
    body_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    body_frame.clear()

    rendered_lines = lines or [empty_message]
    for index, line in enumerate(rendered_lines):
        paragraph = body_frame.paragraphs[0] if index == 0 else body_frame.add_paragraph()
        paragraph.text = line
        paragraph.font.size = Pt(10.8)
        paragraph.font.color.rgb = RGBColor(56, 64, 77) if lines else RGBColor(120, 128, 142)
        paragraph.space_after = Pt(1.5)
        paragraph.line_spacing = 1.0

    try:
        body_frame.fit_text(font_family="Arial", max_size=11)
    except OSError:
        pass


def _add_fitted_picture(slide, image_path: Path, left, top, width, height) -> None:
    frame = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    frame.fill.solid()
    frame.fill.fore_color.rgb = RGBColor(250, 250, 249)
    frame.line.color.rgb = RGBColor(221, 226, 233)

    if not image_path.exists():
        return

    with Image.open(image_path) as image:
        img_width, img_height = image.size

    padding = Inches(0.22)
    available_width = width - (padding * 2)
    available_height = height - (padding * 2)
    image_ratio = img_width / img_height if img_height else 1
    frame_ratio = available_width / available_height if available_height else 1

    if image_ratio >= frame_ratio:
        render_width = available_width
        render_height = int(render_width / image_ratio)
        render_left = left + padding
        render_top = top + int((height - render_height) / 2)
    else:
        render_height = available_height
        render_width = int(render_height * image_ratio)
        render_left = left + int((width - render_width) / 2)
        render_top = top + padding

    slide.shapes.add_picture(str(image_path), render_left, render_top, width=render_width, height=render_height)


def write_powerpoint(records: list[CatalogRecord], output_path: Path, settings: Settings) -> None:
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)

    cover = presentation.slides.add_slide(presentation.slide_layouts[6])
    cover.background.fill.solid()
    cover.background.fill.fore_color.rgb = RGBColor(244, 240, 233)

    cover_band = cover.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(0.62), Inches(12.2), Inches(6.0))
    cover_band.fill.solid()
    cover_band.fill.fore_color.rgb = RGBColor(255, 255, 255)
    cover_band.line.color.rgb = RGBColor(227, 231, 238)

    title_box = cover.shapes.add_textbox(Inches(1.1), Inches(1.45), Inches(11.2), Inches(1.2))
    title_frame = title_box.text_frame
    title_frame.clear()
    paragraph = title_frame.paragraphs[0]
    paragraph.text = settings.catalog_title
    paragraph.font.size = Pt(30)
    paragraph.font.bold = True
    paragraph.font.color.rgb = RGBColor(39, 68, 93)
    paragraph.alignment = PP_ALIGN.CENTER

    subtitle_box = cover.shapes.add_textbox(Inches(1.1), Inches(2.45), Inches(11.2), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.clear()
    subtitle = subtitle_frame.paragraphs[0]
    subtitle.text = settings.company_name
    subtitle.font.size = Pt(16)
    subtitle.font.color.rgb = RGBColor(93, 110, 128)
    subtitle.alignment = PP_ALIGN.CENTER

    cover_note = cover.shapes.add_textbox(Inches(1.9), Inches(4.2), Inches(9.6), Inches(0.8))
    cover_note_frame = cover_note.text_frame
    cover_note_frame.clear()
    cover_note_paragraph = cover_note_frame.paragraphs[0]
    cover_note_paragraph.text = "Image-first catalog generation with structured data, review workflow, and export-ready slides."
    cover_note_paragraph.font.size = Pt(14)
    cover_note_paragraph.font.color.rgb = RGBColor(122, 131, 145)
    cover_note_paragraph.alignment = PP_ALIGN.CENTER

    for record in records:
        slide_content = _slide_content(record)
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(247, 244, 238)

        canvas = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.26), Inches(0.26), Inches(12.8), Inches(6.95))
        canvas.fill.solid()
        canvas.fill.fore_color.rgb = RGBColor(255, 255, 255)
        canvas.line.color.rgb = RGBColor(228, 232, 237)

        badge = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.52), Inches(0.45), Inches(1.08), Inches(0.38))
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(115, 159, 92)
        badge.line.color.rgb = RGBColor(115, 159, 92)
        badge_text = badge.text_frame
        badge_text.clear()
        badge_paragraph = badge_text.paragraphs[0]
        badge_paragraph.text = record.product_id
        badge_paragraph.font.size = Pt(11)
        badge_paragraph.font.bold = True
        badge_paragraph.font.color.rgb = RGBColor(255, 255, 255)
        badge_paragraph.alignment = PP_ALIGN.CENTER

        company_box = slide.shapes.add_textbox(Inches(10.35), Inches(0.5), Inches(2.1), Inches(0.2))
        company_frame = company_box.text_frame
        company_frame.clear()
        company_paragraph = company_frame.paragraphs[0]
        company_paragraph.text = settings.company_name
        company_paragraph.font.size = Pt(9)
        company_paragraph.font.color.rgb = RGBColor(122, 131, 145)
        company_paragraph.alignment = PP_ALIGN.RIGHT

        title_box = slide.shapes.add_textbox(Inches(1.85), Inches(0.45), Inches(7.4), Inches(0.5))
        title_frame = title_box.text_frame
        title_frame.word_wrap = True
        title_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        title_frame.clear()
        title_paragraph = title_frame.paragraphs[0]
        title_paragraph.text = str(slide_content["title"])
        title_paragraph.font.size = Pt(23)
        title_paragraph.font.bold = True
        title_paragraph.font.color.rgb = RGBColor(50, 62, 86)

        if slide_content["subtitle"]:
            subtitle_box = slide.shapes.add_textbox(Inches(1.86), Inches(0.86), Inches(7.2), Inches(0.28))
            subtitle_frame = subtitle_box.text_frame
            subtitle_frame.clear()
            subtitle_paragraph = subtitle_frame.paragraphs[0]
            subtitle_paragraph.text = str(slide_content["subtitle"])
            subtitle_paragraph.font.size = Pt(10.5)
            subtitle_paragraph.font.color.rgb = RGBColor(93, 110, 128)
            subtitle_paragraph.font.italic = True

        image_path = Path(record.source.image_path)
        _add_fitted_picture(slide, image_path, Inches(0.52), Inches(1.18), Inches(6.65), Inches(3.12))
        _add_section_card(
            slide,
            Inches(0.52),
            Inches(4.48),
            Inches(6.65),
            Inches(2.45),
            "Product Overview",
            _soften_text(list(slide_content["overview"]), 88),
            (115, 159, 92),
            "No overview details available.",
        )
        _add_section_card(
            slide,
            Inches(7.45),
            Inches(1.18),
            Inches(5.35),
            Inches(1.65),
            "Specifications",
            _soften_text(list(slide_content["specifications"]), 64),
            (77, 118, 176),
            "No specifications available.",
        )
        _add_section_card(
            slide,
            Inches(7.45),
            Inches(3.02),
            Inches(5.35),
            Inches(1.65),
            "Key Features",
            _soften_text(list(slide_content["features"]), 64),
            (212, 161, 68),
            "No feature list available.",
        )
        _add_section_card(
            slide,
            Inches(7.45),
            Inches(4.86),
            Inches(5.35),
            Inches(2.07),
            "Dimensions",
            _soften_text(list(slide_content["dimensions"]), 64),
            (77, 118, 176),
            "No dimensions available.",
        )

    presentation.save(output_path)
