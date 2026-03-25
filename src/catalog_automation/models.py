from __future__ import annotations

from pathlib import Path

from pydantic import BaseModel, Field


class InputProduct(BaseModel):
    product_id: str
    image_path: Path
    short_description: str | None = None
    vendor_url: str | None = None


class LabeledValue(BaseModel):
    label: str = Field(description="Short field label, for example Model or Frame Material.")
    value: str = Field(description="Visible or strongly supported product value.")


class CatalogExtraction(BaseModel):
    title: str = Field(description="Clean product title.")
    subtitle: str | None = Field(default=None, description="Optional short subtitle such as model or category.")
    product_overview: list[LabeledValue] = Field(default_factory=list, description="Short labeled summary details.")
    key_features: list[str] = Field(default_factory=list, description="Specific selling points as short bullet lines.")
    specifications: list[LabeledValue] = Field(default_factory=list, description="Materials, application, colors, and other specs.")
    dimensions: list[LabeledValue] = Field(default_factory=list, description="Visible dimensions and capacity values.")
    additional_details: list[LabeledValue] = Field(default_factory=list, description="Finish, storage, assembly, or other extra details.")
    color_options: list[str] = Field(default_factory=list, description="Available colors if shown.")


class ProductSource(BaseModel):
    image_path: str
    input_description: str | None = None
    vendor_url: str | None = None
    fetched_source_url: str | None = None
    extraction_method: str
    extraction_confidence: float
    needs_review: bool
    review_notes: list[str] = Field(default_factory=list)
    ocr_text_preview: str | None = None
    vendor_text_preview: str | None = None


class CatalogRecord(CatalogExtraction):
    product_id: str
    source: ProductSource

