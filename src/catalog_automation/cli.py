from __future__ import annotations

import argparse
from pathlib import Path

from .config import Settings
from .pipeline import run_pipeline


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="OCR-first catalog automation pipeline.")
    parser.add_argument("--input", default="products_input.xlsx", help="Path to the input workbook.")
    parser.add_argument("--output-dir", default="outputs", help="Directory for JSON, Excel, and PPT exports.")
    parser.add_argument("--max-products", type=int, default=None, help="Optional limit for pilot runs.")
    parser.add_argument("--skip-vendor-fetch", action="store_true", help="Skip vendor URL fetching and use image + OCR only.")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    settings = Settings.from_env()
    input_path = Path(args.input).resolve()
    output_dir = Path(args.output_dir).resolve()

    records = run_pipeline(
        input_path=input_path,
        output_dir=output_dir,
        settings=settings,
        max_products=args.max_products,
        skip_vendor_fetch=args.skip_vendor_fetch,
    )

    print(f"Processed {len(records)} products.")
    print(f"Excel: {output_dir / 'catalog_data.xlsx'}")
    print(f"PowerPoint: {output_dir / 'catalog_slides.pptx'}")
    print(f"JSON: {output_dir / 'catalog_products.json'}")
