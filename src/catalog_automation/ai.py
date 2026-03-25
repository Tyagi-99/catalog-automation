from __future__ import annotations

import base64
import io
from pathlib import Path

from openai import OpenAI
from PIL import Image

from .config import Settings
from .models import CatalogExtraction, InputProduct


SYSTEM_PROMPT = """You extract structured product catalog data from catalog-card images.

Return a clean structured response that fits the provided schema.

Rules:
- Return all output in English only.
- Translate non-English source content into concise professional English.
- Keep model numbers, product codes, and numeric values unchanged except for translation of labels/phrasing.
- Prefer exact visible text from the image OCR and vendor text over guessing.
- Use the image to resolve OCR mistakes and identify section boundaries.
- Do not invent product facts.
- If a value is missing, omit the row from that section instead of making something up.
- Keep labels short and professional.
- Keep feature bullets specific and concise.
- Prefer short phrases over sentences.
- Keep values compact so they can fit cleanly on product slides.
- Normalize obvious OCR noise such as broken punctuation or repeated spaces.
- If the image already contains catalog-style boxes like Product Overview, Specifications, Dimensions, or Additional Details, preserve that structure.
- Dimensions must come from explicit evidence in OCR text or vendor text. Do not estimate numeric dimensions from appearance alone.
- If vendor text includes measurements, capacities, or weights, prioritize those values and place them in dimensions or specifications appropriately.
- If no reliable numeric dimensions are present, leave the dimensions section empty rather than guessing.
"""


def _image_to_data_url(image_path: Path, max_side: int) -> str:
    with Image.open(image_path) as img:
        img = img.convert("RGB")
        img.thumbnail((max_side, max_side))
        buffer = io.BytesIO()
        img.save(buffer, format="JPEG", quality=90)

    payload = base64.b64encode(buffer.getvalue()).decode("utf-8")
    return f"data:image/jpeg;base64,{payload}"


class OpenAIExtractor:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.client = OpenAI(api_key=settings.openai_api_key, timeout=max(settings.request_timeout, 90))

    def extract(self, product: InputProduct, ocr_text: str, vendor_text: str | None) -> CatalogExtraction:
        image_data_url = _image_to_data_url(product.image_path, self.settings.max_image_side)

        user_prompt = f"""Product ID: {product.product_id}
Short description: {product.short_description or "N/A"}
Vendor URL: {product.vendor_url or "N/A"}

OCR text from the image:
{ocr_text or "(no OCR text detected)"}

Vendor page text:
{vendor_text or "(no vendor text available)"}

Map the product into these sections:
- title
- subtitle
- product_overview
- key_features
- specifications
- dimensions
- additional_details
- color_options

Language guidance:
- The final title, subtitle, labels, features, specifications, dimensions, and additional details must be written in English.
- If the source uses Arabic or another language, translate it to natural catalog English.

Dimension extraction guidance:
- Look specifically for values such as width, depth, height, length, seat height, load capacity, package size, net weight, gross weight, or any number with units like cm, mm, kg, g, inch, in, lb.
- Put only reliable numeric size/capacity fields into dimensions.
- If the source provides no measurements, return an empty dimensions list.
"""

        response = self.client.responses.parse(
            model=self.settings.openai_model,
            input=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": [
                        {"type": "input_text", "text": user_prompt},
                        {"type": "input_image", "image_url": image_data_url, "detail": "high"},
                    ],
                },
            ],
            text_format=CatalogExtraction,
        )

        parsed = response.output_parsed
        if parsed is None:
            raise RuntimeError("The model did not return a parsed structured response.")

        return parsed
