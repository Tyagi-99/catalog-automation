# Catalog Automation

A deployable OCR-first catalog automation stack for product-card images.

## What is included

- Python pipeline for OCR, AI structuring, JSON, Excel, and PowerPoint exports
- FastAPI backend for uploads, run tracking, review queue, and export downloads
- Next.js frontend for dashboard, run creation, review, and exports
- Docker files for backend and frontend

## Architecture

1. Upload workbook and product images from the frontend
2. FastAPI stores the run under `data/runs/<run_id>`
3. Background processing starts the OCR-first pipeline
4. Product records are written to JSON, Excel, and PowerPoint outputs
5. Low-confidence records appear in the review queue
6. Reviewer approvals regenerate exports from the updated record set

## Backend setup

PowerShell:

```powershell
cd D:\catalog_automation
Copy-Item .env.example .env
```

Fill in `OPENAI_API_KEY` inside `.env`.

Install backend dependencies:

```powershell
$env:UV_CACHE_DIR="$PWD\.uv-cache"
uv sync
```

Run the backend API:

```powershell
.\.venv\Scripts\catalog-api.exe
```

Backend URL:

- `http://localhost:8000`
- Swagger docs: `http://localhost:8000/docs`

## Frontend setup

```powershell
cd D:\catalog_automation\frontend
Copy-Item .env.example .env.local
npm.cmd install
npm.cmd run dev
```

Frontend URL:

- `http://localhost:3000`

## Upload flow

The `New Run` screen accepts:

- workbook only
- images only
- workbook + images

If you upload only images, the backend auto-generates a workbook.

## API endpoints

- `GET /health`
- `GET /dashboard`
- `GET /runs`
- `GET /runs/{run_id}`
- `GET /review`
- `POST /runs`
- `PATCH /runs/{run_id}/products/{product_id}`
- `GET /runs/{run_id}/exports`
- `GET /runs/{run_id}/exports/{export_type}/download`
- `GET /runs/{run_id}/products/{product_id}/image`

## Local deployment with Docker

Create `.env` first, then run:

```powershell
docker compose up --build
```

Services:

- frontend: `http://localhost:3000`
- backend: `http://localhost:8000`

## Notes

- Runs and generated outputs are stored under `data/`
- Review approvals regenerate Excel, PowerPoint, and JSON exports
- The frontend falls back gracefully if the backend has no runs yet
- Existing legacy scripts were left in place, but the deployable stack is the FastAPI backend plus the `frontend/` app
