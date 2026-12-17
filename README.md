# AI Catalog Automation

An AI-assisted pipeline that turns raw product data (Excel files and product images) into ready-to-use PowerPoint catalog slides. Built at Avon International to automate repetitive catalog preparation.

![Dashboard](docs/screenshots/home.png)

## Problem

Preparing product catalogs by hand means copying data out of spreadsheets, writing descriptions, cleaning up images, and laying out slides one product at a time. It is slow, repetitive, and easy to get wrong.

## Solution

1. Upload an Excel product sheet and product images (or vendor files).
2. The pipeline extracts product fields, using OCR (RapidOCR) where data only exists inside images.
3. The OpenAI API writes and improves product descriptions.
4. Images are processed and normalized.
5. A PowerPoint catalog is exported, and each run can be reviewed, edited, and re-run from the web UI.

## How it works

```text
Excel sheet + product images
        │
        ▼
  1. Read rows        openpyxl: image_path, short_description, vendor_url
  2. Extract text     RapidOCR reads specs printed on the product images
  3. Write content    OpenAI API turns raw fields into clean titles, overviews and features
  4. Score + route    low-confidence or failed items go to a human review queue
  5. Export           Excel workbook, PowerPoint deck and JSON from the same approved records
```

| Review queue | Exports |
| --- | --- |
| ![Review queue](docs/screenshots/review.png) | ![Exports](docs/screenshots/exports.png) |

Screenshots use the frontend's built-in sample data (`frontend/lib/mock-data.ts`).

## Features

- Excel-based product input (`openpyxl`)
- OCR for image-based product data (`rapidocr-onnxruntime`)
- AI-generated and improved product descriptions (OpenAI API)
- Image processing and normalization (Pillow)
- PowerPoint catalog export (`python-pptx`)
- Run history, review queue, product edits, and re-runs through a FastAPI backend
- Export downloads (catalog and data exports)
- Docker Compose setup for backend and frontend

## Tech Stack

| Layer | Technology |
| --- | --- |
| Backend | Python 3.11+, FastAPI, Pydantic, Uvicorn |
| AI / OCR | OpenAI API, RapidOCR |
| Data & export | openpyxl (Excel), python-pptx (PowerPoint), Pillow (images) |
| Frontend | Next.js 15, React 19, TypeScript |
| Packaging | Docker, Docker Compose, uv (`pyproject.toml`) |

## Repository Layout

```text
src/catalog_automation/   Core pipeline: OCR, AI, pipeline, exporters, FastAPI app, CLI
frontend/                 Next.js web UI for review and re-runs
images/                   Sample product images
catalog_openai.py         Standalone catalog generation script
product_catalog_automation_v2.py
docs/screenshots/         README screenshots
docker-compose.yml        Backend (port 8000) + frontend (port 3000)
Dockerfile.backend
.env.example              Environment variable template
```

## API Overview (FastAPI)

| Method | Endpoint | Purpose |
| --- | --- | --- |
| GET | `/health` | Health check |
| GET | `/dashboard` | Dashboard summary |
| POST | `/runs` | Start a new catalog run |
| GET | `/runs` | List runs |
| GET | `/runs/{run_id}` | Run details |
| GET | `/runs/{run_id}/products` | Products in a run |
| POST | `/runs/{run_id}/rerun` | Re-run a catalog |
| GET | `/review` | Review queue |
| GET | `/runs/{run_id}/exports` | List exports |
| GET | `/runs/{run_id}/exports/{export_type}/download` | Download an export |

## Getting Started

### Option A: Docker Compose

```bash
git clone https://github.com/Tyagi-99/catalog-automation.git
cd catalog-automation
cp .env.example .env      # set OPENAI_API_KEY
docker compose up --build
```

- Frontend: http://localhost:3000
- Backend API: http://localhost:8000

### Option B: Local Python

```bash
git clone https://github.com/Tyagi-99/catalog-automation.git
cd catalog-automation
python -m venv .venv && source .venv/bin/activate
pip install .
cp .env.example .env      # set OPENAI_API_KEY
catalog-api               # start the FastAPI backend
# or
catalog-pipeline          # run the pipeline from the command line
```

Frontend:

```bash
cd frontend
npm install
npm run dev
```

## Input format

Create `products_input.xlsx` with one product per row and the columns `image_path`, `short_description` and `vendor_url` (optional). Put the images in `images/`. Generated files (`catalog_data.xlsx`, `catalog_slides.pptx`) and logs are git-ignored.

## Environment Variables

See `.env.example`. The main one is `OPENAI_API_KEY`; other settings control the model, catalog title, image size limits, and the allowed frontend origin.

## Author

**Husain Ahmed** · [github.com/Tyagi-99](https://github.com/Tyagi-99) · [husain@erhusain.com](mailto:husain@erhusain.com)
