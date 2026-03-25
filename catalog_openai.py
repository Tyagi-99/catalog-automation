"""
â•”â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•—
â•‘   PRODUCT CATALOG AUTOMATION â€” OpenAI API                    â•‘
â•‘   Uses: Official OpenAI API (gpt-4o-mini with vision)        â•‘
â• â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•£
â•‘  INPUTS  : products_input.xlsx                               â•‘
â•‘            columns: image_path, short_description,           â•‘
â•‘                     vendor_url                               â•‘
â•‘  OUTPUTS : catalog_data.xlsx   (structured product data)     â•‘
â•‘            catalog_slides.pptx (one slide per product)       â•‘
â•‘                                                              â•‘
â•‘  HOW TO RUN:                                                 â•‘
â•‘  1. pip install openai openpyxl python-pptx requests         â•‘
â•‘                beautifulsoup4 Pillow                         â•‘
â•‘  2. Paste your OpenAI API key below (starts with sk-...)     â•‘
â•‘  3. python catalog_openai.py                                 â•‘
â•šâ•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
"""

import os, re, json, time, base64, logging, traceback, io
from pathlib import Path

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from PIL import Image as PILImage
from openai import OpenAI

# â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
#  CONFIG â€” only change OPENAI_API_KEY
# â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€

OPENAI_API_KEY  = os.getenv("OPENAI_API_KEY", "YOUR_OPENAI_API_KEY")   # read from environment
OPENAI_MODEL    = "gpt-4o-mini"            # supports images, cheap (~$0.23 per 1000 products)

INPUT_EXCEL     = "products_input.xlsx"
OUTPUT_EXCEL    = "catalog_data.xlsx"
OUTPUT_PPTX     = "catalog_slides.pptx"

DELAY_SECONDS   = 2    # short delay between products

# Sites that block scraping â€” skip and use image + description only
BLOCKED_DOMAINS = ["concentsa.com", "noon.com", "amazon.sa", "jarir.com", "alibaba.com"]

# â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
#  LOGGING
# â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€â”€
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.FileHandler("catalog.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)
log = logging.getLogger(__name__)


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  AI CLIENT SETUP
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

_client = None

def init_client():
    global _client
    try:
        # Official OpenAI API â€” no base_url needed
        _client = OpenAI(api_key=OPENAI_API_KEY)
        log.info("  AI client ready (Official OpenAI API â€” gpt-4o-mini)")
        return True
    except Exception as e:
        log.error(f"  Client init failed: {e}")
        return False


def call_ai(prompt_text, image_path=None):
    """
    Call OpenAI with text and optional image.
    gpt-4o-mini supports vision (images) â€” fully works with official API.
    Automatically retries on rate limit.
    """
    content = []

    # Add image if available
    if image_path and os.path.exists(str(image_path)):
        try:
            # Resize image to save tokens
            img = PILImage.open(str(image_path))
            img.thumbnail((800, 800), PILImage.LANCZOS)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=85)
            img_b64 = base64.b64encode(buf.getvalue()).decode()
            content.append({
                "type": "image_url",
                "image_url": {
                    "url": f"data:image/jpeg;base64,{img_b64}",
                    "detail": "low"   # low = cheaper, still great for product images
                }
            })
            log.info("  Image included")
        except Exception as e:
            log.warning(f"  Image load failed: {e}")

    content.append({"type": "text", "text": prompt_text})

    # Retry up to 3 times on rate limit
    for attempt in range(3):
        try:
            response = _client.chat.completions.create(
                model=OPENAI_MODEL,
                messages=[{"role": "user", "content": content}],
                max_tokens=1000,
                temperature=0.1
            )
            return response.choices[0].message.content
        except Exception as e:
            err = str(e)
            if "429" in err or "rate" in err.lower() or "quota" in err.lower():
                wait = 30 + attempt * 20
                log.warning(f"  Rate limit â€” waiting {wait}s (attempt {attempt+1}/3)")
                time.sleep(wait)
            else:
                raise

    raise Exception("API failed after 3 retries")


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  SCRAPING
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

HTTP_HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
}

def is_blocked(url):
    return any(d in url for d in BLOCKED_DOMAINS)

def scrape(url):
    if not url:
        return ""
    if is_blocked(url):
        log.info("  Blocked site â€” using image + description only")
        return ""
    try:
        r = requests.get(url, headers=HTTP_HEADERS, timeout=12)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")
        for t in soup(["script","style","nav","footer","header","iframe","noscript"]):
            t.decompose()
        lines = [l.strip() for l in soup.get_text("\n").splitlines() if l.strip()]
        text = "\n".join(lines)[:4000]
        log.info(f"  Scraped {len(text)} chars")
        return text
    except Exception as e:
        log.warning(f"  Scrape failed: {e}")
        return ""


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  AI EXTRACTION
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

PROMPT_TEMPLATE = """You are a product catalog specialist.
Look at the product image (if provided) and the information below.
Extract all product details and return ONLY valid JSON â€” no markdown, no extra text.

{{
  "title": "clean professional product name",
  "overview": "2-3 sentence product description",
  "features": ["feature 1", "feature 2", "feature 3", "feature 4", "feature 5"],
  "dimensions": "e.g. 60 x 40 x 75 cm or N/A",
  "material": "e.g. Steel frame with plastic seat or N/A",
  "weight": "e.g. 8 kg or N/A",
  "color_options": "available colors or N/A",
  "additional_info": "certifications, MOQ, warranty, or other useful specs"
}}

Rules:
- Use image as the primary source of information
- If a field is not available, write N/A
- Keep features short â€” one line each
- Title must be clean with no colons or dashes

Product hint: {description}
Webpage text: {content}
"""

def extract(description, url, image_path):
    """Extract product data using AI."""
    content = scrape(url)
    prompt = PROMPT_TEMPLATE.format(
        description=description,
        content=content if content else "(not available â€” use image and description hint)"
    )
    raw = call_ai(prompt, image_path)
    # Strip markdown fences if present
    raw = re.sub(r'^```(?:json)?', '', raw.strip()).rstrip('`').strip()
    return json.loads(raw)


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  EXCEL OUTPUT
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

COLS = ["No.","Title","Overview","Features","Dimensions",
        "Material","Weight","Colors","Additional Info","Source URL","Image Path"]

def init_excel(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Product Catalog"

    hfill = PatternFill("solid", fgColor="1E3A5F")
    hfont = Font(color="FFFFFF", bold=True, size=11, name="Arial")

    for col, h in enumerate(COLS, 1):
        c = ws.cell(1, col, h)
        c.font = hfont
        c.fill = hfill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.row_dimensions[1].height = 28
    widths = [5, 30, 45, 50, 20, 25, 12, 20, 40, 50, 25]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

    wb.save(path)
    return wb


def save_row(wb, path, idx, data, url, img):
    ws = wb.active
    row = [
        idx,
        data.get("title",           ""),
        data.get("overview",         ""),
        "\n".join(data.get("features", [])),
        data.get("dimensions",       "N/A"),
        data.get("material",         "N/A"),
        data.get("weight",           "N/A"),
        data.get("color_options",    "N/A"),
        data.get("additional_info",  ""),
        url,
        img,
    ]
    # Alternating row colors
    fill_color = "EEF2F7" if idx % 2 == 0 else "FFFFFF"
    rfill = PatternFill("solid", fgColor=fill_color)

    ws.append(row)
    r = ws.max_row
    for col in range(1, len(COLS) + 1):
        cell = ws.cell(r, col)
        cell.fill = rfill
        cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws.row_dimensions[r].height = 60
    wb.save(path)


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  PPTX SLIDES
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

SW, SH  = Inches(13.33), Inches(7.5)
CDARK   = RGBColor(0x1E, 0x3A, 0x5F)
CACC    = RGBColor(0x2E, 0x86, 0xAB)
CLIGHT  = RGBColor(0xF5, 0xF7, 0xFA)
CWHITE  = RGBColor(0xFF, 0xFF, 0xFF)
CTEXT   = RGBColor(0x33, 0x33, 0x33)
CMUTED  = RGBColor(0x77, 0x77, 0x77)


def shp(slide, l, t, w, h, color):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()


def txt(slide, val, l, t, w, h,
        sz=10, bold=False, clr=CTEXT, al=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = al
    r = p.add_run()
    r.text = str(val or "")
    r.font.size = Pt(sz)
    r.font.bold = bold
    r.font.color.rgb = clr


def build_slide(prs, num, data, img_path):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    shp(slide, 0, 0, SW, SH, CLIGHT)

    # Left dark panel
    PW = Inches(4.8)
    shp(slide, 0, 0, PW, SH, CDARK)

    # Item number badge
    shp(slide, Inches(.25), Inches(.25), Inches(1.0), Inches(.42), CACC)
    txt(slide, f"#{num:02d}",
        Inches(.25), Inches(.25), Inches(1.0), Inches(.42),
        sz=12, bold=True, clr=CWHITE, al=PP_ALIGN.CENTER)

    # Product image
    il, it, iw, ih = Inches(.3), Inches(.82), Inches(4.2), Inches(4.85)
    if img_path and os.path.exists(str(img_path)):
        try:
            slide.shapes.add_picture(str(img_path), il, it, iw, ih)
        except Exception:
            shp(slide, il, it, iw, ih, CACC)
            txt(slide, "Image", il, it, iw, ih,
                sz=14, clr=CWHITE, al=PP_ALIGN.CENTER)
    else:
        shp(slide, il, it, iw, ih, CACC)
        txt(slide, "No Image", il, it, iw, ih,
            sz=13, clr=CWHITE, al=PP_ALIGN.CENTER)

    # Right panel
    RX = PW + Inches(.35)
    RW = SW - PW - Inches(.5)

    # Title
    txt(slide, data.get("title", "")[:80],
        RX, Inches(.2), RW, Inches(.85),
        sz=21, bold=True, clr=CDARK)

    # Divider
    ln = slide.shapes.add_connector(1, RX, Inches(1.15), RX + RW, Inches(1.15))
    ln.line.color.rgb = CACC
    ln.line.width = Pt(2)

    # Overview
    txt(slide, "Overview", RX, Inches(1.22), RW, Inches(.28),
        sz=9, bold=True, clr=CACC)
    txt(slide, data.get("overview", ""),
        RX, Inches(1.52), RW, Inches(1.0), sz=9, clr=CTEXT)

    # Features
    txt(slide, "Key Features", RX, Inches(2.62), RW, Inches(.28),
        sz=9, bold=True, clr=CACC)
    feats = "\n".join(f"  {f}" for f in data.get("features", [])[:5])
    txt(slide, feats, RX, Inches(2.92), RW, Inches(1.35), sz=9, clr=CTEXT)

    # Spec boxes
    specs = [
        ("Dimensions", data.get("dimensions", "N/A")),
        ("Material",   data.get("material",   "N/A")),
        ("Weight",     data.get("weight",      "N/A")),
        ("Colors",     data.get("color_options","N/A")),
    ]
    BW = RW / 4
    for i, (lbl, val) in enumerate(specs):
        bx = RX + BW * i
        shp(slide, bx, Inches(4.45), BW - Inches(.08), Inches(.95), CDARK)
        txt(slide, lbl,
            bx + Inches(.03), Inches(4.47), BW - Inches(.08), Inches(.28),
            sz=8, bold=True, clr=CACC, al=PP_ALIGN.CENTER)
        txt(slide, str(val)[:30],
            bx + Inches(.03), Inches(4.75), BW - Inches(.08), Inches(.55),
            sz=9, clr=CWHITE, al=PP_ALIGN.CENTER)

    # Additional info
    txt(slide, data.get("additional_info", ""),
        RX, Inches(5.5), RW, Inches(.75), sz=8, clr=CMUTED)

    # Footer
    shp(slide, 0, SH - Inches(.32), SW, Inches(.32), CDARK)
    txt(slide, f"Product Catalog  |  Item #{num}",
        Inches(.3), SH - Inches(.32), SW - Inches(.5), Inches(.32),
        sz=8, clr=CWHITE, al=PP_ALIGN.CENTER)


def make_pptx(slides, path):
    prs = Presentation()
    prs.slide_width  = SW
    prs.slide_height = SH

    # Cover slide
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    shp(cover, 0, 0, SW, SH, CDARK)
    shp(cover, 0, Inches(2.8), SW, Inches(.05), CACC)
    shp(cover, 0, Inches(4.7), SW, Inches(.05), CACC)
    txt(cover, "PRODUCT CATALOG",
        Inches(1), Inches(1.8), SW - Inches(2), Inches(1.2),
        sz=44, bold=True, clr=CWHITE, al=PP_ALIGN.CENTER)
    txt(cover, f"{len(slides)} Products",
        Inches(1), Inches(3.1), SW - Inches(2), Inches(.6),
        sz=18, clr=CACC, al=PP_ALIGN.CENTER)

    for item in slides:
        try:
            build_slide(prs, item["num"], item["data"], item["img"])
        except Exception as e:
            log.error(f"  Slide {item['num']} failed: {e}")

    prs.save(path)
    log.info(f"Saved {len(slides)} slides to {path}")


# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
#  MAIN PIPELINE
# â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

def run():
    log.info("=" * 55)
    log.info("  CATALOG AUTOMATION â€” Official OpenAI API")
    log.info("=" * 55)

    if OPENAI_API_KEY == "YOUR_OPENAI_API_KEY":
        log.error("Paste your OpenAI API key at the top of the script!")
        log.error("Get your key at: platform.openai.com/api-keys")
        return

    # Init AI client
    if not init_client():
        return

    # Read input Excel
    wb_in = openpyxl.load_workbook(INPUT_EXCEL)
    ws_in = wb_in.active
    headers = [
        str(c.value or "").strip().lower().rstrip("/").replace(" ", "_")
        for c in ws_in[1]
    ]
    products = []
    for row in ws_in.iter_rows(min_row=2, values_only=True):
        if any(row):
            products.append(dict(zip(headers, [str(v or "").strip() for v in row])))
    log.info(f"Loaded {len(products)} products from {INPUT_EXCEL}")

    # Init output Excel
    wb_out = init_excel(OUTPUT_EXCEL)
    slides = []
    ok = fail = 0

    for idx, p in enumerate(products, 1):
        img  = p.get("image_path", "")
        desc = p.get("short_description", "")
        url  = p.get("vendor_url", "")

        log.info(f"\n[{idx}/{len(products)}]  {desc[:60]}")

        try:
            data = extract(desc, url, img)
            log.info(f"  Title: {data.get('title', '?')}")
            save_row(wb_out, OUTPUT_EXCEL, idx, data, url, img)
            slides.append({"num": idx, "data": data, "img": img})
            ok += 1
            log.info(f"  SUCCESS")

        except Exception as e:
            log.error(f"  FAILED: {e}")
            err_data = {
                "title":          f"ERROR - {desc[:40]}",
                "overview":       str(e)[:200],
                "features":       [],
                "dimensions":     "N/A",
                "material":       "N/A",
                "weight":         "N/A",
                "color_options":  "N/A",
                "additional_info": "Check catalog.log for details"
            }
            save_row(wb_out, OUTPUT_EXCEL, idx, err_data, url, img)
            slides.append({"num": idx, "data": err_data, "img": img})
            fail += 1

        # Small delay between products
        if idx < len(products):
            log.info(f"  Waiting {DELAY_SECONDS}s...")
            time.sleep(DELAY_SECONDS)

    # Generate PowerPoint
    log.info("\nGenerating PowerPoint slides...")
    make_pptx(slides, OUTPUT_PPTX)

    log.info("=" * 55)
    log.info(f"  DONE!  {ok} success   {fail} failed")
    log.info(f"  Excel  : {OUTPUT_EXCEL}")
    log.info(f"  Slides : {OUTPUT_PPTX}")
    log.info(f"  Log    : catalog.log")
    log.info("=" * 55)


if __name__ == "__main__":
    run()
