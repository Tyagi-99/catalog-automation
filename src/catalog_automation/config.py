from __future__ import annotations

import os
from dataclasses import dataclass, replace
from pathlib import Path

from dotenv import load_dotenv


load_dotenv()


@dataclass(slots=True)
class Settings:
    openai_api_key: str
    openai_model: str = "gpt-5-mini"
    request_timeout: int = 20
    vendor_text_char_limit: int = 4000
    max_image_side: int = 1400
    company_name: str = "Catalog Automation"
    catalog_title: str = "Product Catalog"
    data_dir: Path = Path("data")
    frontend_origin: str = "*"

    @classmethod
    def from_env(cls) -> "Settings":
        api_key = os.getenv("OPENAI_API_KEY", "").strip()
        if not api_key:
            raise ValueError("OPENAI_API_KEY is required. Add it to .env before running the pipeline.")

        data_dir_value = os.getenv("DATA_DIR", "data").strip() or "data"
        return cls(
            openai_api_key=api_key,
            openai_model=os.getenv("OPENAI_MODEL", "gpt-5-mini").strip() or "gpt-5-mini",
            request_timeout=int(os.getenv("REQUEST_TIMEOUT", "20")),
            vendor_text_char_limit=int(os.getenv("VENDOR_TEXT_CHAR_LIMIT", "4000")),
            max_image_side=int(os.getenv("MAX_IMAGE_SIDE", "1400")),
            company_name=os.getenv("COMPANY_NAME", "Catalog Automation").strip() or "Catalog Automation",
            catalog_title=os.getenv("CATALOG_TITLE", "Product Catalog").strip() or "Product Catalog",
            data_dir=Path(data_dir_value).resolve(),
            frontend_origin=os.getenv("FRONTEND_ORIGIN", "*").strip() or "*",
        )

    def with_overrides(self, *, company_name: str | None = None, catalog_title: str | None = None) -> "Settings":
        return replace(
            self,
            company_name=company_name or self.company_name,
            catalog_title=catalog_title or self.catalog_title,
        )


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path
