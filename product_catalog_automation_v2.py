"""
============================================================
  PRODUCT CATALOG AUTOMATION PIPELINE  v2
  =========================================
  NO SerpAPI needed — fully free URL routing.

  INPUT EXCEL columns (any combination works per row):
    image_path        — local path to product image
    short_description — a few words describing the product
    vendor_url        — can be:
                        (a) exact product page URL  → scraped directly
                        (b) vendor homepage URL     → script searches within site
                        (c) blank / missing         → free Google text search

  OUTPUTS:
    catalog_data.xlsx   — structured product data, one row per item
    catalog_slides.pptx — professional slide deck, one slide per item

  HOW TO RUN:
    1. pip install anthropic openpyxl python-pptx requests beautifulsoup4 \
                  googlesearch-python playwright
    2. playwright install chromium
    3. Fill in CLAUDE_API_KEY below
    4. Prepare your input Excel (run create_sample_input() first if needed)
    5. python product_catalog_automation_v2.py
============================================================
"""

import os, time, json, base64, logging, traceback, re
from pathlib import Path
from urllib.parse import urlparse, urljoin

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import anthropic

# ─────────────────────────────────────────────
#  CONFIG
# ─────────────────────────────────────────────
CLAUDE_API_KEY  = "YOUR_CLAUDE_API_KEY"   # https://console.anthropic.com

INPUT_EXCEL     = "products_input.xlsx"
OUTPUT_EXCEL    = "catalog_data.xlsx"
OUTPUT_PPTX     = "catalog_slides.pptx"

DELAY_SECONDS   = 2       # between products — be polite to websites
MAX_CHARS       = 5000    # max scraped text sent to Claude
USE_PLAYWRIGHT  = False   # set True for JS-heavy sites (Alibaba, AliExpress)

# ─────────────────────────────────────────────
#  LOGGING
# ─────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[logging.FileHandler("pipeline.log"), logging.StreamHandler()]
)
log = logging.getLogger(__name__)

client = anthropic.Anthropic(api_key=CLAUDE_API_KEY)


# ══════════════════════════════════════════════════════════
#  STEP 1 — READ INPUT EXCEL
# ══════════════════════════════════════════════════════════

def read_input_excel(path: str) -> list[dict]:
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip().lower().replace(" ", "_") if c.value else "" for c in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue
        rows.append(dict(zip(headers, row)))
    log.info(f"Loaded {len(rows)} products from {path}")
    return rows


# ══════════════════════════════════════════════════════════
#  STEP 2 — SMART URL ROUTING  (zero cost, no SerpAPI)
# ══════════════════════════════════════════════════════════

def is_exact_product_url(url: str) -> bool:
    """
    Heuristic: an exact product URL usually has a long path with
    an ID, slug, or multiple segments — not just a domain.
    Examples:
      Exact:   https://www.alibaba.com/product-detail/Steel-Mug_1234567.html
      Website: https://www.alibaba.com
               https://supplier.com/products
    """
    parsed = urlparse(url)
    path = parsed.path.rstrip("/")
    segments = [s for s in path.split("/") if s]

    # Likely a product page if path has 2+ segments OR contains digits/hyphens
    if len(segments) >= 2:
        return True
    if segments and re.search(r"[\d\-_]{4,}", segments[-1]):
        return True
    return False


def google_search(query: str, num: int = 5) -> list[str]:
    """Free Google search using googlesearch-python. Returns URLs."""
    try:
        from googlesearch import search
        results = list(search(query, num_results=num, lang="en", sleep_interval=1))
        log.info(f"  Google search returned {len(results)} URLs")
        return results
    except ImportError:
        log.error("  googlesearch-python not installed. Run: pip install googlesearch-python")
        return []
    except Exception as e:
        log.warning(f"  Google search failed: {e}")
        return []


def find_product_urls(vendor_url: str, description: str, image_path: str) -> list[str]:
    """
    Smart routing — decide how to find the right product URL:

    Case A: vendor_url is an exact product page  → use it directly
    Case B: vendor_url is a vendor homepage       → site-scoped search
    Case C: no URL at all                         → free Google text search
    """
    vendor_url = (vendor_url or "").strip()

    # ── Case A: Exact product URL ──────────────────────────
    if vendor_url and is_exact_product_url(vendor_url):
        log.info("  Input type: EXACT product URL — scraping directly")
        return [vendor_url]

    # ── Case B: Vendor website (homepage/category) ─────────
    if vendor_url:
        domain = urlparse(vendor_url).netloc or urlparse("https://" + vendor_url).netloc
        query = f'site:{domain} {description}'
        log.info(f"  Input type: VENDOR SITE — searching within {domain}")
        urls = google_search(query, num=5)
        if urls:
            return urls
        # Fallback: try the vendor URL itself as a starting point
        return [vendor_url]

    # ── Case C: No URL — free Google search ───────────────
    log.info("  Input type: NO URL — free Google search by description")
    # Try multiple query variations for better coverage
    queries = [
        f"{description} product specifications",
        f"{description} alibaba supplier",
        f"{description} manufacturer details",
    ]
    seen, urls = set(), []
    for q in queries:
        for u in google_search(q, num=3):
            if u not in seen:
                seen.add(u)
                urls.append(u)
        if len(urls) >= 5:
            break
    return urls


# ══════════════════════════════════════════════════════════
#  STEP 3 — SCRAPE PRODUCT PAGE
# ══════════════════════════════════════════════════════════

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/120.0.0.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}


def clean_html(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header",
                     "iframe", "noscript", "aside", "form"]):
        tag.decompose()
    lines = [l.strip() for l in soup.get_text("\n").splitlines() if l.strip()]
    return "\n".join(lines)[:MAX_CHARS]


def scrape_requests(url: str) -> str:
    resp = requests.get(url, headers=HEADERS, timeout=15)
    resp.raise_for_status()
    return clean_html(resp.text)


def scrape_playwright(url: str) -> str:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        page.set_extra_http_headers({"User-Agent": HEADERS["User-Agent"]})
        page.goto(url, timeout=30000, wait_until="networkidle")
        time.sleep(2)
        html = page.content()
        browser.close()
    return clean_html(html)


def scrape_page(url: str) -> str:
    """Try primary scraper, fall back to the other on failure."""
    primary   = scrape_playwright if USE_PLAYWRIGHT else scrape_requests
    secondary = scrape_requests   if USE_PLAYWRIGHT else scrape_playwright
    try:
        text = primary(url)
        if len(text) > 200:
            return text
        raise ValueError("Too little content")
    except Exception as e:
        log.warning(f"  Primary scrape failed ({e}), trying fallback...")
        try:
            return secondary(url)
        except Exception as e2:
            log.error(f"  Both scrapers failed: {e2}")
            return ""


def get_best_page_text(urls: list[str]) -> tuple[str, str]:
    """Scrape URLs in order; return first good result and its URL."""
    for url in urls:
        log.info(f"  Scraping: {url[:90]}...")
        text = scrape_page(url)
        if len(text) > 300:
            return text, url
        time.sleep(1)
    return "", ""


# ══════════════════════════════════════════════════════════
#  ALIBABA / ALIEXPRESS  — site-specific helpers
# ══════════════════════════════════════════════════════════

def is_alibaba_like(url: str) -> bool:
    return any(d in url for d in ["alibaba.com", "aliexpress.com", "1688.com"])

def is_made_in_china(url: str) -> bool:
    return "made-in-china.com" in url

def handle_alibaba(url: str, description: str) -> tuple[str, str]:
    """
    Alibaba blocks most scrapers. Strategy:
    1. Try Playwright (handles JS rendering + cookies)
    2. If that fails, search for the product on alibaba.com using
       their open search endpoint and pick the first match
    """
    log.info("  Alibaba/AliExpress detected — using Playwright")
    try:
        text = scrape_playwright(url)
        if len(text) > 300:
            return text, url
    except Exception as e:
        log.warning(f"  Playwright failed on Alibaba: {e}")

    # Fallback: search alibaba directly
    log.info("  Falling back to Alibaba keyword search")
    search_url = f"https://www.alibaba.com/trade/search?SearchText={requests.utils.quote(description)}"
    try:
        resp = requests.get(search_url, headers=HEADERS, timeout=15)
        soup = BeautifulSoup(resp.text, "html.parser")
        # Find first product link
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/product-detail/" in href or "product_detail" in href:
                full = href if href.startswith("http") else "https://www.alibaba.com" + href
                text = scrape_playwright(full)
                if len(text) > 200:
                    return text, full
    except Exception as e:
        log.warning(f"  Alibaba search fallback also failed: {e}")
    return "", url


# ══════════════════════════════════════════════════════════
#  STEP 4 — AI EXTRACTION  (Claude API)
# ══════════════════════════════════════════════════════════

SYSTEM_PROMPT = """You are a product data extraction specialist for a procurement catalog.
Always return ONLY valid JSON — no markdown fences, no preamble, no explanation.
If a field cannot be found, use "N/A"."""

USER_PROMPT = """Extract product details from the content below and return a JSON object with EXACTLY these fields:
{{
  "title": "full product name",
  "overview": "2-3 sentence product summary",
  "features": ["feature 1", "feature 2", "feature 3", "feature 4", "feature 5"],
  "dimensions": "e.g. 30cm x 20cm x 10cm",
  "material": "e.g. Stainless Steel 304",
  "weight": "e.g. 1.5 kg",
  "color_options": "e.g. Black, Silver, White",
  "moq": "minimum order quantity if available",
  "price_range": "price range if available",
  "additional_info": "certifications, warranty, packaging, or other key specs"
}}

Short description hint: {description}

Content:
{content}"""


def load_image_b64(image_path: str) -> tuple[str, str]:
    """Return (base64_data, media_type) for a local image file."""
    with open(image_path, "rb") as f:
        data = base64.standard_b64encode(f.read()).decode()
    ext = Path(image_path).suffix.lstrip(".").lower()
    mime = {"jpg": "image/jpeg", "jpeg": "image/jpeg",
            "png": "image/png", "webp": "image/webp"}.get(ext, "image/jpeg")
    return data, mime


def extract_with_claude(scraped_text: str, description: str, image_path: str) -> dict:
    """
    Send content to Claude and get structured JSON back.
    - If scraped_text is rich  → text-only call (cheaper)
    - If scraped_text is poor  → include image for Claude vision
    """
    content_text = scraped_text if len(scraped_text) > 400 else (
        description + "\n\n(No webpage content retrieved — please infer from image and description)"
    )

    prompt = USER_PROMPT.format(description=description, content=content_text)

    # Build message content
    if image_path and os.path.exists(image_path) and len(scraped_text) < 400:
        # Attach image when we have little text
        img_data, mime = load_image_b64(image_path)
        message_content = [
            {"type": "image", "source": {"type": "base64", "media_type": mime, "data": img_data}},
            {"type": "text", "text": prompt}
        ]
        log.info("  Sending image + description to Claude (no page text available)")
    else:
        message_content = prompt
        log.info("  Sending scraped text to Claude")

    response = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=1024,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": message_content}]
    )

    raw = response.content[0].text.strip()
    # Strip any accidental markdown fences
    raw = re.sub(r"^```(?:json)?", "", raw).rstrip("`").strip()
    return json.loads(raw)


# ══════════════════════════════════════════════════════════
#  STEP 5 — WRITE TO EXCEL
# ══════════════════════════════════════════════════════════

EXCEL_COLS = [
    "No.", "Title", "Overview", "Features", "Dimensions",
    "Material", "Weight", "Colors", "MOQ", "Price Range",
    "Additional Info", "Source URL", "Image Path"
]
HDR_FILL = PatternFill("solid", fgColor="1E3A5F")
HDR_FONT = Font(color="FFFFFF", bold=True, size=11)
ALT_FILL = PatternFill("solid", fgColor="EEF2F7")


def init_excel(path: str) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Catalog"
    for col, h in enumerate(EXCEL_COLS, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    widths = [6, 30, 45, 48, 20, 20, 12, 20, 10, 18, 40, 45, 30]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, col).column_letter].width = w
    wb.save(path)
    return wb


def append_row(wb: openpyxl.Workbook, path: str, num: int,
               data: dict, source_url: str, image_path: str):
    ws = wb.active
    row = ws.max_row + 1
    vals = [
        num,
        data.get("title", ""),
        data.get("overview", ""),
        "\n".join(f"• {f}" for f in data.get("features", [])),
        data.get("dimensions", "N/A"),
        data.get("material", "N/A"),
        data.get("weight", "N/A"),
        data.get("color_options", "N/A"),
        data.get("moq", "N/A"),
        data.get("price_range", "N/A"),
        data.get("additional_info", ""),
        source_url,
        image_path,
    ]
    for col, val in enumerate(vals, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.alignment = Alignment(vertical="top", wrap_text=True)
        if row % 2 == 0:
            c.fill = ALT_FILL
    ws.row_dimensions[row].height = 90
    wb.save(path)


# ══════════════════════════════════════════════════════════
#  STEP 6 — GENERATE PPTX SLIDES
# ══════════════════════════════════════════════════════════

SW, SH   = Inches(13.33), Inches(7.5)
C_DARK   = RGBColor(0x1E, 0x3A, 0x5F)
C_ACCENT = RGBColor(0x2E, 0x86, 0xAB)
C_LIGHT  = RGBColor(0xF5, 0xF7, 0xFA)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_TEXT   = RGBColor(0x33, 0x33, 0x33)
C_MUTED  = RGBColor(0x77, 0x77, 0x77)


def add_shape(slide, l, t, w, h, color):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = color
    s.line.fill.background()
    return s


def add_text(slide, text, l, t, w, h,
             size=13, bold=False, color=C_TEXT, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    p  = tf.paragraphs[0]; p.alignment = align
    r  = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color
    return tb


def build_slide(prs, num, data, image_path):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(slide, 0, 0, SW, SH, C_LIGHT)

    # Left panel
    PW = Inches(4.6)
    add_shape(slide, 0, 0, PW, SH, C_DARK)

    # Badge
    add_shape(slide, Inches(0.3), Inches(0.28), Inches(1.0), Inches(0.46), C_ACCENT)
    add_text(slide, f"#{num:03d}", Inches(0.3), Inches(0.28),
             Inches(1.0), Inches(0.46), size=12, bold=True,
             color=C_WHITE, align=PP_ALIGN.CENTER)

    # Image
    IL, IT, IW, IH = Inches(0.35), Inches(0.9), Inches(3.9), Inches(4.7)
    if image_path and os.path.exists(str(image_path)):
        try:
            slide.shapes.add_picture(str(image_path), IL, IT, IW, IH)
        except Exception:
            add_shape(slide, IL, IT, IW, IH, C_ACCENT)
            add_text(slide, "Image", IL, IT, IW, IH,
                     size=14, color=C_WHITE, align=PP_ALIGN.CENTER)
    else:
        add_shape(slide, IL, IT, IW, IH, C_ACCENT)
        add_text(slide, "No Image", IL, IT, IW, IH,
                 size=13, color=C_WHITE, align=PP_ALIGN.CENTER)

    # Right panel content
    RX = PW + Inches(0.35)
    RW = SW - PW - Inches(0.5)

    # Title
    title = (data.get("title") or "Unknown Product")[:80]
    add_text(slide, title, RX, Inches(0.25), RW, Inches(0.85),
             size=21, bold=True, color=C_DARK)

    # Divider
    ln = slide.shapes.add_connector(1, RX, Inches(1.18), RX + RW, Inches(1.18))
    ln.line.color.rgb = C_ACCENT; ln.line.width = Pt(1.5)

    # Overview
    add_text(slide, "Overview", RX, Inches(1.25), RW, Inches(0.32),
             size=10, bold=True, color=C_ACCENT)
    add_text(slide, data.get("overview", ""), RX, Inches(1.57), RW, Inches(1.0),
             size=10, color=C_TEXT)

    # Features
    add_text(slide, "Key Features", RX, Inches(2.65), RW, Inches(0.32),
             size=10, bold=True, color=C_ACCENT)
    feats = "\n".join(f"  {f}" for f in (data.get("features") or [])[:5])
    add_text(slide, feats, RX, Inches(2.97), RW, Inches(1.35),
             size=9, color=C_TEXT)

    # Spec boxes — 4 boxes
    specs = [
        ("Dimensions", data.get("dimensions", "N/A")),
        ("Material",   data.get("material",   "N/A")),
        ("Weight",     data.get("weight",     "N/A")),
        ("MOQ",        data.get("moq",        "N/A")),
    ]
    BW = RW / 4
    for i, (lbl, val) in enumerate(specs):
        bx = RX + BW * i
        add_shape(slide, bx, Inches(4.5), BW - Inches(0.08), Inches(0.92), C_DARK)
        add_text(slide, lbl, bx + Inches(0.04), Inches(4.52),
                 BW - Inches(0.1), Inches(0.3),
                 size=8, bold=True, color=C_ACCENT, align=PP_ALIGN.CENTER)
        add_text(slide, str(val)[:30], bx + Inches(0.04), Inches(4.82),
                 BW - Inches(0.1), Inches(0.52),
                 size=9, color=C_WHITE, align=PP_ALIGN.CENTER)

    # Price range + additional info
    price = data.get("price_range", "")
    if price and price != "N/A":
        add_text(slide, f"Price: {price}", RX, Inches(5.55), RW, Inches(0.3),
                 size=10, bold=True, color=C_ACCENT)

    add_text(slide, data.get("additional_info", ""),
             RX, Inches(5.88), RW, Inches(0.7),
             size=8, color=C_MUTED)

    # Footer
    add_shape(slide, 0, SH - Inches(0.38), SW, Inches(0.38), C_DARK)
    add_text(slide, f"Product Catalog  |  Item {num}",
             Inches(0.3), SH - Inches(0.38), SW - Inches(0.6), Inches(0.38),
             size=8, color=C_WHITE, align=PP_ALIGN.CENTER)


def generate_pptx(all_data: list[dict], path: str):
    prs = Presentation()
    prs.slide_width, prs.slide_height = SW, SH

    # Cover
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    add_shape(cover, 0, 0, SW, SH, C_DARK)
    add_text(cover, "PRODUCT CATALOG",
             Inches(1), Inches(2.4), SW - Inches(2), Inches(1.2),
             size=44, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_text(cover, f"{len(all_data)} Products",
             Inches(1), Inches(3.7), SW - Inches(2), Inches(0.6),
             size=20, color=C_ACCENT, align=PP_ALIGN.CENTER)

    for item in all_data:
        build_slide(prs, item["num"], item["data"], item["image_path"])

    prs.save(path)
    log.info(f"Saved {len(all_data)} product slides → {path}")


# ══════════════════════════════════════════════════════════
#  MAIN PIPELINE
# ══════════════════════════════════════════════════════════

def run_pipeline():
    log.info("=" * 60)
    log.info("  PRODUCT CATALOG AUTOMATION  v2  — STARTING")
    log.info("=" * 60)

    products  = read_input_excel(INPUT_EXCEL)
    wb        = init_excel(OUTPUT_EXCEL)
    slide_data = []
    ok = fail = 0

    for idx, product in enumerate(products, 1):
        image_path  = str(product.get("image_path") or "").strip()
        description = str(product.get("short_description") or "").strip()
        vendor_url  = str(product.get("vendor_url") or "").strip()

        log.info(f"\n[{idx}/{len(products)}]  {description[:70] or image_path}")
        log.info(f"  vendor_url = '{vendor_url or '(none)'}'")

        try:
            # ── Step 2: Find product URLs ──────────────────
            if vendor_url and is_exact_product_url(vendor_url) and is_alibaba_like(vendor_url):
                # Special handling for exact Alibaba URLs
                scraped_text, source_url = handle_alibaba(vendor_url, description)
            else:
                urls = find_product_urls(vendor_url, description, image_path)
                if not urls:
                    log.warning("  No URLs found — will use image + description only")
                    scraped_text, source_url = "", vendor_url

                # ── Step 3: Scrape ─────────────────────────
                else:
                    # Site-specific routing
                    alibaba_urls = [u for u in urls if is_alibaba_like(u)]
                    mic_urls     = [u for u in urls if is_made_in_china(u)]
                    other_urls   = [u for u in urls if not is_alibaba_like(u) and not is_made_in_china(u)]

                    scraped_text, source_url = "", ""

                    # Try non-Alibaba URLs first (easier to scrape)
                    if other_urls:
                        scraped_text, source_url = get_best_page_text(other_urls)

                    # Try Alibaba if still no good text
                    if not scraped_text and alibaba_urls:
                        scraped_text, source_url = handle_alibaba(alibaba_urls[0], description)

                    # Try Made-in-China
                    if not scraped_text and mic_urls:
                        scraped_text, source_url = get_best_page_text(mic_urls)

            # ── Step 4: Claude extraction ──────────────────
            log.info("  Extracting with Claude...")
            extracted = extract_with_claude(scraped_text, description, image_path)
            log.info(f"  Title: {extracted.get('title', '?')}")

            # ── Step 5: Save to Excel ──────────────────────
            append_row(wb, OUTPUT_EXCEL, idx, extracted, source_url, image_path)

            slide_data.append({"num": idx, "data": extracted, "image_path": image_path})
            ok += 1

        except Exception as e:
            log.error(f"  FAILED: {e}")
            log.debug(traceback.format_exc())
            err = {
                "title":           f"ERROR — {description[:40]}",
                "overview":        str(e),
                "features":        [],
                "dimensions":      "N/A", "material": "N/A",
                "weight":          "N/A", "color_options": "N/A",
                "moq":             "N/A", "price_range": "N/A",
                "additional_info": "Check pipeline.log for details"
            }
            append_row(wb, OUTPUT_EXCEL, idx, err, vendor_url, image_path)
            slide_data.append({"num": idx, "data": err, "image_path": image_path})
            fail += 1

        if idx < len(products):
            time.sleep(DELAY_SECONDS)

    # ── Step 6: Generate slides ────────────────────────────
    log.info("\nGenerating PowerPoint catalog...")
    generate_pptx(slide_data, OUTPUT_PPTX)

    log.info("\n" + "=" * 60)
    log.info(f"  DONE   ✓ {ok} succeeded   ✗ {fail} failed")
    log.info(f"  Excel  → {OUTPUT_EXCEL}")
    log.info(f"  Slides → {OUTPUT_PPTX}")
    log.info(f"  Log    → pipeline.log")
    log.info("=" * 60)


# ══════════════════════════════════════════════════════════
#  HELPER — create sample input Excel
# ══════════════════════════════════════════════════════════

def create_sample_input():
    """
    Run once to generate a template input file.
    Fill in your own rows before running run_pipeline().
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Products"

    # Headers
    ws.append(["image_path", "short_description", "vendor_url"])

    # Example rows covering all 3 input scenarios
    ws.append([
        "images/product1.jpg",
        "Stainless steel insulated water bottle 500ml",
        "https://www.alibaba.com/product-detail/Insulated-Water-Bottle_1234567890.html"
        # ↑ Scenario A: exact product URL
    ])
    ws.append([
        "images/product2.jpg",
        "Bamboo cutting board with juice groove",
        "https://www.alibaba.com"
        # ↑ Scenario B: vendor website only — script will search within site
    ])
    ws.append([
        "images/product3.jpg",
        "Wireless Bluetooth earbuds with charging case",
        ""
        # ↑ Scenario C: no URL — script does free Google search
    ])
    ws.append([
        "images/product4.jpg",
        "Ceramic coffee mug 350ml dishwasher safe",
        "https://www.made-in-china.com"
        # ↑ Scenario B on Made-in-China
    ])

    # Style headers
    from openpyxl.styles import Font, PatternFill
    for col in range(1, 4):
        c = ws.cell(row=1, column=col)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E3A5F")

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 60

    wb.save("products_input.xlsx")
    print("Created products_input.xlsx")
    print("Fill in your rows, then run: run_pipeline()")


if __name__ == "__main__":
    # First time? Uncomment the line below to create a sample input file:
    create_sample_input()
    # run_pipeline()
