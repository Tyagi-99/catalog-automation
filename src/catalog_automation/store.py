from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path
import uuid

from .config import ensure_dir
from .models import CatalogRecord
from .runtime_models import DashboardResponse, DashboardStats, ExportFileInfo, ProductReviewView, ProductUpdatePayload, ReviewStatus, RunMeta


class RunStore:
    def __init__(self, base_dir: Path) -> None:
        self.base_dir = ensure_dir(base_dir)
        self.runs_dir = ensure_dir(self.base_dir / "runs")

    def _run_dir(self, run_id: str) -> Path:
        return ensure_dir(self.runs_dir / run_id)

    def input_dir(self, run_id: str) -> Path:
        return ensure_dir(self._run_dir(run_id) / "input")

    def images_dir(self, run_id: str) -> Path:
        return ensure_dir(self.input_dir(run_id) / "images")

    def output_dir(self, run_id: str) -> Path:
        return ensure_dir(self._run_dir(run_id) / "outputs")

    def workbook_path(self, run_id: str) -> Path:
        return self.input_dir(run_id) / "products_input.xlsx"

    def meta_path(self, run_id: str) -> Path:
        return self._run_dir(run_id) / "meta.json"

    def records_path(self, run_id: str) -> Path:
        return self._run_dir(run_id) / "records.json"

    def create_run(
        self,
        *,
        name: str,
        company_name: str,
        catalog_title: str,
        skip_vendor_fetch: bool,
        max_products: int | None,
        workbook_name: str,
    ) -> RunMeta:
        run_id = f"run-{datetime.now(timezone.utc).strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:6]}"
        meta = RunMeta(
            id=run_id,
            name=name,
            uploaded_at=datetime.now(timezone.utc),
            status="queued",
            company_name=company_name,
            catalog_title=catalog_title,
            skip_vendor_fetch=skip_vendor_fetch,
            max_products=max_products,
            workbook_name=workbook_name,
        )
        self.save_meta(meta)
        return meta

    def save_meta(self, meta: RunMeta) -> None:
        self.meta_path(meta.id).write_text(meta.model_dump_json(indent=2), encoding="utf-8")

    def load_meta(self, run_id: str) -> RunMeta:
        path = self.meta_path(run_id)
        if not path.exists():
            raise FileNotFoundError(f"Run {run_id} not found")
        return RunMeta.model_validate_json(path.read_text(encoding="utf-8"))

    def list_runs(self) -> list[RunMeta]:
        metas: list[RunMeta] = []
        for path in sorted(self.runs_dir.glob("*/meta.json"), reverse=True):
            metas.append(RunMeta.model_validate_json(path.read_text(encoding="utf-8")))
        metas.sort(key=lambda item: item.uploaded_at, reverse=True)
        return metas

    def save_records(self, run_id: str, records: list[CatalogRecord]) -> None:
        payload = [record.model_dump(mode="json") for record in records]
        self.records_path(run_id).write_text(json.dumps(payload, indent=2), encoding="utf-8")

    def load_records(self, run_id: str) -> list[CatalogRecord]:
        path = self.records_path(run_id)
        if not path.exists():
            return []
        payload = json.loads(path.read_text(encoding="utf-8"))
        return [CatalogRecord.model_validate(item) for item in payload]

    def image_path_for_product(self, run_id: str, product_id: str) -> Path | None:
        for record in self.load_records(run_id):
            if record.product_id == product_id:
                path = Path(record.source.image_path)
                return path if path.exists() else None
        return None

    def _human_size(self, size: int) -> str:
        if size < 1024:
            return f"{size} B"
        if size < 1024 * 1024:
            return f"{size / 1024:.0f} KB"
        return f"{size / (1024 * 1024):.1f} MB"

    def list_exports(self, run_id: str) -> list[ExportFileInfo]:
        meta = self.load_meta(run_id)
        output_dir = self.output_dir(run_id)
        files = [
            ("excel", "Master Catalog Workbook", output_dir / "catalog_data.xlsx"),
            ("powerpoint", "Sales Slide Deck", output_dir / "catalog_slides.pptx"),
            ("json", "Structured Product JSON", output_dir / "catalog_products.json"),
        ]
        exports: list[ExportFileInfo] = []
        for export_type, label, path in files:
            ready = path.exists()
            generated_at = datetime.fromtimestamp(path.stat().st_mtime, tz=timezone.utc) if ready else None
            size_label = self._human_size(path.stat().st_size) if ready else "0 B"
            exports.append(
                ExportFileInfo(
                    id=f"{run_id}-{export_type}",
                    label=label,
                    type=export_type,
                    generated_at=generated_at,
                    size_label=size_label,
                    ready=ready,
                    download_url=f"/runs/{run_id}/exports/{export_type}/download",
                )
            )
        return exports

    def export_path(self, run_id: str, export_type: str) -> Path:
        mapping = {
            "excel": self.output_dir(run_id) / "catalog_data.xlsx",
            "powerpoint": self.output_dir(run_id) / "catalog_slides.pptx",
            "json": self.output_dir(run_id) / "catalog_products.json",
        }
        if export_type not in mapping:
            raise FileNotFoundError(export_type)
        return mapping[export_type]

    def _review_status(self, record: CatalogRecord) -> ReviewStatus:
        if record.source.extraction_method == "failed":
            return "failed"
        if record.source.needs_review:
            return "needs_review"
        return "approved"

    def review_queue(self, run_id: str | None = None) -> list[ProductReviewView]:
        runs = [self.load_meta(run_id)] if run_id else self.list_runs()
        items: list[ProductReviewView] = []
        for meta in runs:
            for record in self.load_records(meta.id):
                status = self._review_status(record)
                if status == "approved" and run_id is None:
                    continue
                items.append(
                    ProductReviewView(
                        id=f"{meta.id}:{record.product_id}",
                        run_id=meta.id,
                        product_id=record.product_id,
                        title=record.title,
                        image_url=f"/runs/{meta.id}/products/{record.product_id}/image",
                        status=status,
                        confidence=record.source.extraction_confidence,
                        extracted_sections={
                            "overview": record.product_overview,
                            "features": record.key_features,
                            "specifications": record.specifications,
                            "dimensions": record.dimensions,
                            "additionalDetails": record.additional_details,
                        },
                        ocr_preview=record.source.ocr_text_preview or "",
                        vendor_preview=record.source.vendor_text_preview,
                        notes=record.source.review_notes,
                    )
                )
        items.sort(key=lambda item: (item.status != "failed", item.confidence))
        return items

    def update_record(self, run_id: str, product_id: str, payload: ProductUpdatePayload) -> CatalogRecord:
        records = self.load_records(run_id)
        updated_record: CatalogRecord | None = None
        for index, record in enumerate(records):
            if record.product_id != product_id:
                continue

            update_data = payload.model_dump(exclude_none=True)
            approve = bool(update_data.pop("approve", False))
            note = update_data.pop("note", None)
            updated_record = record.model_copy(update=update_data)

            review_notes = list(updated_record.source.review_notes)
            if note:
                review_notes.append(note)
            updated_record.source.review_notes = review_notes
            if approve:
                updated_record.source.needs_review = False
                if updated_record.source.extraction_method == "failed":
                    updated_record.source.extraction_method = "manual-review"
                updated_record.source.extraction_confidence = max(updated_record.source.extraction_confidence, 0.9)

            records[index] = updated_record
            break

        if updated_record is None:
            raise FileNotFoundError(f"Product {product_id} not found in run {run_id}")

        self.save_records(run_id, records)
        return updated_record

    def refresh_run_metrics(self, run_id: str) -> RunMeta:
        meta = self.load_meta(run_id)
        records = self.load_records(run_id)
        meta.total_products = len(records)
        meta.processed_products = len(records)
        meta.flagged_products = sum(1 for record in records if record.source.needs_review)
        meta.average_confidence = round(
            sum(record.source.extraction_confidence for record in records) / len(records), 2
        ) if records else 0.0
        if meta.status != "failed":
            meta.status = "review" if meta.flagged_products else "complete"
        meta.completed_at = meta.completed_at or datetime.now(timezone.utc)
        self.save_meta(meta)
        return meta

    def dashboard(self) -> DashboardResponse:
        runs = self.list_runs()
        records = [record for meta in runs for record in self.load_records(meta.id)]
        review_queue = self.review_queue()
        today = datetime.now(timezone.utc).date()
        completed_today = [run for run in runs if run.completed_at and run.completed_at.date() == today]
        runtimes = []
        for run in completed_today or runs:
            if run.completed_at:
                runtimes.append((run.completed_at - run.uploaded_at).total_seconds())

        if runtimes:
            avg_runtime_minutes = sum(runtimes) / len(runtimes) / 60
            average_runtime = f"{avg_runtime_minutes:.1f} min / batch"
        else:
            average_runtime = "No completed runs yet"

        successful = sum(1 for record in records if not record.source.needs_review and record.source.extraction_method != "failed")
        success_rate = int(round((successful / len(records)) * 100)) if records else 0

        latest_export_time: datetime | None = None
        for meta in runs:
            for export in self.list_exports(meta.id):
                if export.generated_at and (latest_export_time is None or export.generated_at > latest_export_time):
                    latest_export_time = export.generated_at

        freshness = "No exports yet"
        if latest_export_time is not None:
            age_minutes = max(int((datetime.now(timezone.utc) - latest_export_time).total_seconds() // 60), 0)
            freshness = f"updated {age_minutes} minutes ago"

        return DashboardResponse(
            stats=DashboardStats(
                products_in_library=len(records),
                processed_today=sum(run.processed_products for run in runs if run.uploaded_at.date() == today),
                review_queue=len(review_queue),
                success_rate=success_rate,
                average_runtime=average_runtime,
                export_freshness=freshness,
            ),
            recent_runs=runs[:5],
            review_queue=review_queue[:5],
        )
