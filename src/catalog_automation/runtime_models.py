from __future__ import annotations

from datetime import datetime
from typing import Literal

from pydantic import BaseModel, Field

from .models import CatalogRecord, LabeledValue


RunStatus = Literal["queued", "processing", "review", "complete", "failed"]
ReviewStatus = Literal["approved", "needs_review", "failed"]


class RunMeta(BaseModel):
    id: str
    name: str
    uploaded_at: datetime
    status: RunStatus
    total_products: int = 0
    processed_products: int = 0
    flagged_products: int = 0
    average_confidence: float = 0.0
    company_name: str
    catalog_title: str
    skip_vendor_fetch: bool = False
    max_products: int | None = None
    workbook_name: str
    error_message: str | None = None
    completed_at: datetime | None = None


class ProductReviewView(BaseModel):
    id: str
    run_id: str
    product_id: str
    title: str
    image_url: str
    status: ReviewStatus
    confidence: float
    extracted_sections: dict[str, list[LabeledValue] | list[str]]
    ocr_preview: str
    vendor_preview: str | None = None
    notes: list[str] = Field(default_factory=list)


class ExportFileInfo(BaseModel):
    id: str
    label: str
    type: Literal["excel", "powerpoint", "json"]
    generated_at: datetime | None = None
    size_label: str
    ready: bool
    download_url: str


class DashboardStats(BaseModel):
    products_in_library: int
    processed_today: int
    review_queue: int
    success_rate: int
    average_runtime: str
    export_freshness: str


class DashboardResponse(BaseModel):
    stats: DashboardStats
    recent_runs: list[RunMeta]
    review_queue: list[ProductReviewView]


class RunDetailResponse(BaseModel):
    run: RunMeta
    products: list[CatalogRecord]
    exports: list[ExportFileInfo]


class ProductUpdatePayload(BaseModel):
    title: str | None = None
    subtitle: str | None = None
    product_overview: list[LabeledValue] | None = None
    key_features: list[str] | None = None
    specifications: list[LabeledValue] | None = None
    dimensions: list[LabeledValue] | None = None
    additional_details: list[LabeledValue] | None = None
    color_options: list[str] | None = None
    approve: bool = False
    note: str | None = None
