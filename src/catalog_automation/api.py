from __future__ import annotations

from contextlib import asynccontextmanager

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import uvicorn

from .config import Settings, ensure_dir
from .models import CatalogRecord
from .runtime_models import DashboardResponse, ProductReviewView, ProductUpdatePayload, RunDetailResponse, RunMeta
from .service import CatalogService
from .store import RunStore


settings = Settings.from_env()
store = RunStore(settings.data_dir)
service = CatalogService(store, settings)


@asynccontextmanager
async def lifespan(app: FastAPI):
    app.state.settings = settings
    app.state.store = store
    app.state.service = service
    yield


origins = ["*"] if settings.frontend_origin == "*" else [origin.strip() for origin in settings.frontend_origin.split(",") if origin.strip()]
app = FastAPI(title="Catalog Automation API", version="0.1.0", lifespan=lifespan)
app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=origins != ["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/dashboard", response_model=DashboardResponse)
def dashboard() -> DashboardResponse:
    return store.dashboard()


@app.get("/runs", response_model=list[RunMeta])
def list_runs() -> list[RunMeta]:
    return store.list_runs()


@app.get("/runs/{run_id}", response_model=RunDetailResponse)
def get_run(run_id: str) -> RunDetailResponse:
    try:
        run = store.load_meta(run_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    return RunDetailResponse(run=run, products=store.load_records(run_id), exports=store.list_exports(run_id))


@app.get("/runs/{run_id}/products", response_model=list[CatalogRecord])
def list_products(run_id: str) -> list[CatalogRecord]:
    return store.load_records(run_id)


@app.get("/review", response_model=list[ProductReviewView])
def review_queue(run_id: str | None = None) -> list[ProductReviewView]:
    return store.review_queue(run_id)


@app.post("/runs", response_model=RunMeta)
async def create_run(
    name: str = Form(...),
    company_name: str = Form("Catalog Automation"),
    catalog_title: str = Form("Product Catalog"),
    skip_vendor_fetch: bool = Form(False),
    max_products: int | None = Form(default=None),
    workbook: UploadFile | None = File(default=None),
    images: list[UploadFile] | None = File(default=None),
) -> RunMeta:
    workbook = workbook if workbook and (workbook.filename or "").strip() else None
    image_files = [item for item in (images or []) if (item.filename or "").strip()]

    if workbook is None and not image_files:
        raise HTTPException(status_code=400, detail="Provide a workbook, at least one image, or both.")

    workbook_name = workbook.filename if workbook and workbook.filename else "products_input.xlsx"
    run = store.create_run(
        name=name,
        company_name=company_name,
        catalog_title=catalog_title,
        skip_vendor_fetch=skip_vendor_fetch,
        max_products=max_products,
        workbook_name=workbook_name,
    )

    try:
        workbook_stream = workbook.file if workbook is not None else None
        image_payloads = [(item.filename or f"image-{index}.jpg", item.file) for index, item in enumerate(image_files, start=1)]
        run = service.initialize_run_inputs(run, workbook_stream, image_payloads)
        service.process_run_async(run.id)
        return run
    except Exception as exc:
        failed = store.load_meta(run.id)
        failed.status = "failed"
        failed.error_message = str(exc)
        store.save_meta(failed)
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        if workbook is not None:
            await workbook.close()
        for item in image_files:
            await item.close()


@app.post("/runs/{run_id}/rerun", response_model=RunMeta)
def rerun(run_id: str) -> RunMeta:
    try:
        run = service.clone_run_inputs(run_id)
        service.process_run_async(run.id)
        return run
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.patch("/runs/{run_id}/products/{product_id}", response_model=CatalogRecord)
def update_product(run_id: str, product_id: str, payload: ProductUpdatePayload) -> CatalogRecord:
    try:
        return service.update_product(run_id, product_id, payload)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.get("/runs/{run_id}/exports")
def list_exports(run_id: str):
    return store.list_exports(run_id)


@app.get("/runs/{run_id}/exports/{export_type}/download")
def download_export(run_id: str, export_type: str):
    try:
        path = store.export_path(run_id, export_type)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    if not path.exists():
        raise HTTPException(status_code=404, detail="Export is not ready yet.")
    media_type = {
        "excel": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "powerpoint": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "json": "application/json",
    }.get(export_type, "application/octet-stream")
    return FileResponse(path, media_type=media_type, filename=path.name)


@app.get("/runs/{run_id}/products/{product_id}/image")
def product_image(run_id: str, product_id: str):
    path = store.image_path_for_product(run_id, product_id)
    if path is None or not path.exists():
        raise HTTPException(status_code=404, detail="Image not found")
    media_type = f"image/{path.suffix.lstrip('.').lower() or 'jpeg'}"
    return FileResponse(path, media_type=media_type, filename=path.name)


def run() -> None:
    ensure_dir(settings.data_dir)
    uvicorn.run("catalog_automation.api:app", host="0.0.0.0", port=8000, reload=False)
