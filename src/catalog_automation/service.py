from __future__ import annotations

from concurrent.futures import Future, ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path
import re
from shutil import copy2, copyfileobj
from typing import BinaryIO

import openpyxl

from .config import Settings
from .exporters import write_excel, write_json_exports, write_powerpoint
from .models import CatalogRecord
from .pipeline import load_products, run_pipeline
from .runtime_models import ProductUpdatePayload, RunMeta
from .store import RunStore


def _normalize_header(value: object) -> str:
    normalized = re.sub(r"[^a-z0-9]+", "_", str(value or "").strip().lower())
    return normalized.strip("_")


class CatalogService:
    def __init__(self, store: RunStore, settings: Settings) -> None:
        self.store = store
        self.settings = settings
        self.executor = ThreadPoolExecutor(max_workers=2, thread_name_prefix="catalog-run")
        self._futures: dict[str, Future[None]] = {}

    def save_images(self, run_id: str, uploads: list[tuple[str, BinaryIO]]) -> dict[str, Path]:
        images_dir = self.store.images_dir(run_id)
        mapping: dict[str, Path] = {}
        for filename, fileobj in uploads:
            target = images_dir / Path(filename).name
            with target.open("wb") as buffer:
                copyfileobj(fileobj, buffer)
            mapping[target.name] = target.resolve()
        return mapping

    def save_workbook(self, run_id: str, workbook_stream: BinaryIO) -> Path:
        workbook_path = self.store.workbook_path(run_id)
        with workbook_path.open("wb") as buffer:
            copyfileobj(workbook_stream, buffer)
        return workbook_path

    def create_workbook_from_images(self, run_id: str, image_mapping: dict[str, Path]) -> Path:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        headers = ["product_id", "image_path", "short_description", "vendor_url"]
        for column, header in enumerate(headers, start=1):
            sheet.cell(row=1, column=column, value=header)
        for row_index, (filename, path) in enumerate(sorted(image_mapping.items()), start=2):
            sheet.cell(row=row_index, column=1, value=Path(filename).stem)
            sheet.cell(row=row_index, column=2, value=str(path))
            sheet.cell(row=row_index, column=3, value=Path(filename).stem.replace("_", " "))
            sheet.cell(row=row_index, column=4, value="")
        workbook_path = self.store.workbook_path(run_id)
        workbook.save(workbook_path)
        return workbook_path

    def normalize_workbook(self, workbook_path: Path, image_mapping: dict[str, Path]) -> None:
        workbook = openpyxl.load_workbook(workbook_path)
        sheet = workbook.active
        headers = [_normalize_header(cell.value) for cell in sheet[1]]
        if "image_path" not in headers:
            raise ValueError("Workbook must include an image_path column.")

        image_col = headers.index("image_path") + 1
        for row in range(2, sheet.max_row + 1):
            cell = sheet.cell(row=row, column=image_col)
            raw_value = str(cell.value or "").strip()
            if not raw_value:
                continue
            basename = Path(raw_value).name
            if basename in image_mapping:
                cell.value = str(image_mapping[basename])
        workbook.save(workbook_path)

    def initialize_run_inputs(
        self,
        run: RunMeta,
        workbook_stream: BinaryIO | None,
        image_uploads: list[tuple[str, BinaryIO]],
    ) -> RunMeta:
        image_mapping = self.save_images(run.id, image_uploads) if image_uploads else {}
        if workbook_stream is not None:
            workbook_path = self.save_workbook(run.id, workbook_stream)
            if image_mapping:
                self.normalize_workbook(workbook_path, image_mapping)
        else:
            if not image_mapping:
                raise ValueError("Provide either a workbook or at least one image.")
            workbook_path = self.create_workbook_from_images(run.id, image_mapping)

        total_products = len(load_products(workbook_path, max_products=run.max_products))
        run.total_products = total_products
        self.store.save_meta(run)
        return run

    def clone_run_inputs(self, source_run_id: str) -> RunMeta:
        source = self.store.load_meta(source_run_id)
        source_workbook = self.store.workbook_path(source_run_id)
        source_images_dir = self.store.images_dir(source_run_id)

        if not source_workbook.exists():
            raise FileNotFoundError(f"Source workbook for run {source_run_id} was not found.")

        new_run = self.store.create_run(
            name=source.name,
            company_name=source.company_name,
            catalog_title=source.catalog_title,
            skip_vendor_fetch=source.skip_vendor_fetch,
            max_products=source.max_products,
            workbook_name=source.workbook_name,
        )

        target_workbook = self.store.workbook_path(new_run.id)
        copy2(source_workbook, target_workbook)

        target_images_dir = self.store.images_dir(new_run.id)
        image_mapping: dict[str, Path] = {}
        if source_images_dir.exists():
            for image_path in source_images_dir.iterdir():
                if not image_path.is_file():
                    continue
                copied_path = target_images_dir / image_path.name
                copy2(image_path, copied_path)
                image_mapping[copied_path.name] = copied_path.resolve()

        if image_mapping:
            self.normalize_workbook(target_workbook, image_mapping)

        total_products = len(load_products(target_workbook, max_products=new_run.max_products))
        new_run.total_products = total_products
        self.store.save_meta(new_run)
        return new_run

    def process_run_async(self, run_id: str) -> None:
        future = self.executor.submit(self._process_run, run_id)
        self._futures[run_id] = future

    def _process_run(self, run_id: str) -> None:
        meta = self.store.load_meta(run_id)
        meta.status = "processing"
        meta.error_message = None
        meta.processed_products = 0
        meta.flagged_products = 0
        meta.average_confidence = 0.0
        meta.completed_at = None
        self.store.save_meta(meta)

        try:
            run_settings = self.settings.with_overrides(
                company_name=meta.company_name,
                catalog_title=meta.catalog_title,
            )
            workbook_path = self.store.workbook_path(run_id)
            output_dir = self.store.output_dir(run_id)

            def on_progress(processed: int, total: int, record: CatalogRecord) -> None:
                current = self.store.load_meta(run_id)
                current.status = "processing"
                current.total_products = total
                current.processed_products = processed
                current.flagged_products += 1 if record.source.needs_review else 0
                self.store.save_meta(current)

            records = run_pipeline(
                input_path=workbook_path,
                output_dir=output_dir,
                settings=run_settings,
                max_products=meta.max_products,
                skip_vendor_fetch=meta.skip_vendor_fetch,
                progress_callback=on_progress,
            )
            self.store.save_records(run_id, records)
            meta = self.store.refresh_run_metrics(run_id)
            meta.completed_at = datetime.now(timezone.utc)
            self.store.save_meta(meta)
        except Exception as exc:
            failed = self.store.load_meta(run_id)
            failed.status = "failed"
            failed.error_message = str(exc)
            failed.completed_at = datetime.now(timezone.utc)
            self.store.save_meta(failed)
            raise

    def update_product(self, run_id: str, product_id: str, payload: ProductUpdatePayload) -> CatalogRecord:
        record = self.store.update_record(run_id, product_id, payload)
        records = self.store.load_records(run_id)
        meta = self.store.load_meta(run_id)
        run_settings = self.settings.with_overrides(
            company_name=meta.company_name,
            catalog_title=meta.catalog_title,
        )
        output_dir = self.store.output_dir(run_id)
        write_json_exports(records, output_dir)
        write_excel(records, output_dir / "catalog_data.xlsx")
        write_powerpoint(records, output_dir / "catalog_slides.pptx", run_settings)
        self.store.refresh_run_metrics(run_id)
        return record
