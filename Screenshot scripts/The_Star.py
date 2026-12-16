2

"""
star_screenshot_to_pdf.py – Python 3.8 compatible
Screenshots articles from The Star Malaysia, saves as compressed A4 PDFs.
Fixed FPDF compatibility – removed new_x/new_y arguments.
Generates a final Excel report with PDF filenames (only successful rows).
"""

import asyncio
import sqlite3
import uuid
import re
from pathlib import Path
from datetime import datetime
from typing import List, Tuple

from PIL import Image
from playwright.async_api import async_playwright
from fpdf import FPDF
from openpyxl import load_workbook, Workbook

# =============================================================================
# TEXT SANITIZER
# =============================================================================
def sanitize(text: str) -> str:
    replacements = {
        "‘": "'", "’": "'", "“": '"', "”": '"',
        "–": "-", "—": "-", "…": "...", "•": "-",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", errors="ignore").decode("latin-1")

# =============================================================================
# DATE FORMATTER
# =============================================================================
def format_date_for_pdf(date_str: str) -> str:
    if not date_str:
        return datetime.now().strftime("%B %d, %Y")
    try:
        if isinstance(date_str, datetime):
            dt = date_str
        else:
            dt = datetime.strptime(str(date_str), "%Y-%m-%d")
        return dt.strftime("%B %d, %Y")
    except Exception:
        return str(date_str)

# =============================================================================
# CONFIGURATION
# =============================================================================
BASE_DIR        = Path(__file__).parent
EXCEL_PATH      = BASE_DIR / "The_Star_Link_To_Screenshot.xlsx"
OUTPUT_ROOT     = BASE_DIR / "screenshots_star"
DB_PATH         = BASE_DIR / "star_screenshot_tracker.db"

MAX_CONCURRENT  = 5
MAX_RETRIES     = 3
CAPTURE_WIDTH   = 1280

_LOGO_CANDIDATES = [
    BASE_DIR.parent / "verity_logo_thumbnail.png",
    BASE_DIR / "verity_logo_thumbnail.png",
    "halocheck_logo.png",
    "thumbnail_halocheck_logo_original.png",
    "logo.png",
]
LOGO_PATH = next(
    (Path(n) if isinstance(n, Path) else BASE_DIR / n
     for n in _LOGO_CANDIDATES
     if (Path(n) if isinstance(n, Path) else BASE_DIR / n).exists()),
    None,
)

A4_W_MM, A4_H_MM = 210, 297
MARGIN_MM         = 10
HEADER_H_MM       = 32
FOOTER_H_MM       = 30
CONTENT_W_MM      = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM      = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
PX_PER_MM         = CAPTURE_WIDTH / CONTENT_W_MM
CONTENT_H_PX      = int(CONTENT_H_MM * PX_PER_MM)

JPEG_QUALITY   = 15
JPEG_OPTIMIZE  = True

REMOVE_SELECTORS = [
    ".tp-modal", ".tp-backdrop", ".modal", ".modal-backdrop",
    ".newsletter-popup", ".subscription-wall", ".paywall",
    ".cookie-banner", "#onetrust-banner-sdk",
    "header.sticky", ".sticky-header", ".mobile-sticky-header",
    "div.elementor-sticky--effects", "div.jeg_ad", "div.jeg_news_ticker",
    ".advertisement", "div[id*='ad']", "div[class*='ad']", "iframe[src*='ads']",
]

CLOSE_BUTTONS = [
    ".tp-modal-close", ".tp-close", ".modal-close",
    ".close-dialog", "[aria-label='Close']",
]

async def kill_popups_and_stickies(page):
    for selector in CLOSE_BUTTONS:
        try:
            buttons = await page.query_selector_all(selector)
            for btn in buttons:
                if await btn.is_visible():
                    await btn.click()
                    await page.wait_for_timeout(300)
        except Exception:
            pass
    for selector in REMOVE_SELECTORS:
        try:
            await page.evaluate(f"document.querySelectorAll('{selector}').forEach(el => el.remove());")
        except Exception:
            pass
    await page.evaluate("""
        document.querySelectorAll('*').forEach(el => {
            const s = window.getComputedStyle(el);
            if (s.position === 'sticky' || s.position === 'fixed') el.remove();
        });
    """)
    await page.wait_for_timeout(500)

# =============================================================================
# PDF CLASS – fixed for older fpdf (no new_x/new_y)
# =============================================================================
class PDFReport(FPDF):
    def __init__(self, title, publication, date_published, source_url):
        super().__init__()
        self.title_text = title
        self.publication = publication
        self.date = date_published
        self.url = source_url
        self.set_font("Helvetica", "", 11)
        self.compress = True

    def header(self):
        if LOGO_PATH and LOGO_PATH.exists():
            with Image.open(LOGO_PATH) as logo_image:
                logo_width_px, logo_height_px = logo_image.size
            logo_width_mm = 48
            logo_height_mm = logo_width_mm * logo_height_px / logo_width_px
            if logo_height_mm > 28:
                logo_height_mm = 28
                logo_width_mm = logo_height_mm * logo_width_px / logo_height_px
            self.image(str(LOGO_PATH),
                       x=self.w - self.r_margin - logo_width_mm,
                       y=2, w=logo_width_mm, h=logo_height_mm)
        text_width = self.w - self.l_margin - self.r_margin - (52 if LOGO_PATH else 0)
        self.set_y(5)
        self.set_font("Helvetica", "", 11)
        self.cell(text_width, 7, sanitize(self.title_text), 0, 1)
        self.cell(text_width, 7, sanitize(self.publication), 0, 1)
        self.cell(text_width, 7, sanitize(f"Date Published: {self.date}"), 0, 1)
        self.set_font("Helvetica", "I", 8)
        self.multi_cell(text_width, 4, sanitize(self.url), link=self.url)
        self.ln(2)

    def footer(self):
        self.set_y(-30)
        self.set_font("Helvetica", "", 8)
        footer_lines = [
            "Information on this site is not an exhaustive source of information on the individual/subject matter of the search.",
            "Any reports or articles contained herein are not reflective of any conclusive findings. Our database may not comprehensively",
            "reflect all or subsequent developments in any matter relating to the individual/subject searched for. You are strongly advised",
            "to conduct further inquiries for any information that post-dates the date on which the search result was last modified.",
        ]
        for line in footer_lines:
            self.cell(0, 5, line, align="C", ln=1)
        self.ln(5)
        self.set_font("Helvetica", "", 8)
        self.cell(0, 0, "www.halocheck.com.my", align="L", ln=0)
        self.cell(0, 0, "  2024 HaloCheck. All rights reserved. Terms of Use | Privacy Policy", align="R", ln=0)

    def add_strip_page(self, image_path):
        self.add_page()
        with Image.open(str(image_path)) as im:
            img_w_px, img_h_px = im.size
        scale = CONTENT_W_MM / img_w_px
        img_w_mm = CONTENT_W_MM
        img_h_mm = img_h_px * scale
        if img_h_mm > CONTENT_H_MM:
            scale = CONTENT_H_MM / img_h_px
            img_h_mm = CONTENT_H_MM
            img_w_mm = img_w_px * scale
        x = MARGIN_MM + (CONTENT_W_MM - img_w_mm) / 2
        y = HEADER_H_MM + 5
        self.image(str(image_path), x=x, y=y, w=img_w_mm, h=img_h_mm)

# =============================================================================
# IMAGE SLICING
# =============================================================================
def slice_full_page(full_png: Path, temp_dir: Path) -> List[Path]:
    with Image.open(full_png).convert("RGB") as img:
        img_w, img_h = img.size
        if img_w != CAPTURE_WIDTH:
            scale = CAPTURE_WIDTH / img_w
            img = img.resize((CAPTURE_WIDTH, int(img_h * scale)), Image.LANCZOS)
            img_w, img_h = img.size
        strips, idx, y = [], 0, 0
        while y < img_h:
            bottom = min(y + CONTENT_H_PX, img_h)
            strip = img.crop((0, y, img_w, bottom))
            if strip.height < CONTENT_H_PX:
                padded = Image.new("RGB", (img_w, CONTENT_H_PX), (255, 255, 255))
                padded.paste(strip, (0, 0))
                strip = padded
            strip_path = temp_dir / f"strip_{idx:04d}.jpg"
            strip.save(strip_path, "JPEG", quality=JPEG_QUALITY, optimize=JPEG_OPTIMIZE)
            strips.append(strip_path)
            idx += 1
            y += CONTENT_H_PX
    return strips

# =============================================================================
# CORE CAPTURE FUNCTION
# =============================================================================
async def capture_one_article(metadata: dict) -> Tuple[bool, str]:
    url = metadata["url"]
    title = metadata.get("title") or "The Star Article"
    publication = metadata.get("publication") or "The Star Malaysia"
    date_raw = str(metadata.get("date", "")).strip()
    date = format_date_for_pdf(date_raw)

    pdf_filename = f"{uuid.uuid4().hex}.pdf"
    pdf_path = OUTPUT_ROOT / pdf_filename
    temp_dir = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
    temp_dir.mkdir(exist_ok=True)

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"]
        )
        context = await browser.new_context(
            viewport={"width": CAPTURE_WIDTH, "height": 900},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        )
        page = await context.new_page()

        async def block_heavy(route):
            if route.request.resource_type in ("media", "font"):
                await route.abort()
            else:
                await route.continue_()
        await page.route("**/*", block_heavy)

        try:
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=60000)
            except Exception:
                await page.goto(url, wait_until="commit", timeout=60000)

            await page.wait_for_timeout(3000)
            for selector in ["article", ".article-body", "#content-body", "main", "div.heading-flex"]:
                try:
                    await page.wait_for_selector(selector, timeout=8000)
                    break
                except Exception:
                    continue

            await page.evaluate("""
                async () => {
                    let totalHeight = 0;
                    const distance = 500;
                    while (totalHeight < document.body.scrollHeight) {
                        window.scrollBy(0, distance);
                        totalHeight += distance;
                        await new Promise(r => setTimeout(r, 80));
                    }
                    window.scrollTo(0, 0);
                }
            """)
            await page.wait_for_timeout(2000)
            await kill_popups_and_stickies(page)
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight);")
            await page.wait_for_timeout(1000)
            await page.evaluate("window.scrollTo(0, 0);")
            await page.wait_for_timeout(500)

            full_png = temp_dir / "full_page.png"
            await page.screenshot(path=str(full_png), full_page=True, animations="disabled")
            await browser.close()

            full_h = Image.open(full_png).height
            if full_h < 500:
                raise Exception(f"Screenshot too short ({full_h}px)")

            strips = slice_full_page(full_png, temp_dir)
            if not strips:
                raise Exception("No strips generated")

            pdf = PDFReport(title, publication, date, url)
            for sp in strips:
                pdf.add_strip_page(sp)
                sp.unlink(missing_ok=True)

            from io import BytesIO
            pdf_buffer = BytesIO()
            pdf.output(pdf_buffer)
            pdf_bytes = pdf_buffer.getvalue()

            if not pdf_bytes.startswith(b'%PDF'):
                raise Exception("Generated PDF does not start with %PDF – invalid PDF")

            pdf_path.write_bytes(pdf_bytes)

            full_png.unlink(missing_ok=True)
            temp_dir.rmdir()
            print(f"   ✅ PDF: {pdf_filename} ({len(strips)} pages) – {len(pdf_bytes) / 1024:.1f} KB")
            return True, str(pdf_path)

        except Exception as e:
            try:
                await browser.close()
            except Exception:
                pass
            for f in temp_dir.glob("*"):
                f.unlink(missing_ok=True)
            try:
                temp_dir.rmdir()
            except Exception:
                pass
            return False, str(e)

# =============================================================================
# DATABASE (synchronous)
# =============================================================================
def db_init():
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("""
        CREATE TABLE IF NOT EXISTS urls (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            url TEXT UNIQUE,
            title TEXT,
            publication TEXT,
            date TEXT,
            pdf_path TEXT,
            status TEXT DEFAULT 'pending',
            retries INTEGER DEFAULT 0,
            error TEXT,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    conn.close()

def db_populate_sync(records: List[dict]):
    conn = sqlite3.connect(str(DB_PATH))
    inserted = 0
    for r in records:
        cur = conn.execute(
            "INSERT OR IGNORE INTO urls (url, title, publication, date, status) VALUES (?, ?, ?, ?, 'pending')",
            (r["url"], r.get("title",""), r.get("publication",""), r.get("date",""))
        )
        if cur.rowcount:
            inserted += 1
        else:
            conn.execute("UPDATE urls SET title=?, date=? WHERE url=?", (r.get("title",""), r.get("date",""), r["url"]))
    conn.commit()
    conn.close()
    return inserted

def db_load_pending_sync() -> List[dict]:
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute(
        "SELECT url, title, publication, date FROM urls WHERE status IN ('pending','failed') AND retries < ?",
        (MAX_RETRIES,)
    )
    rows = cur.fetchall()
    conn.close()
    return [{"url": r[0], "title": r[1], "publication": r[2], "date": r[3]} for r in rows]

def db_mark_processing_sync(url: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("UPDATE urls SET status='processing', updated_at=CURRENT_TIMESTAMP WHERE url=?", (url,))
    conn.commit()
    conn.close()

def db_mark_done_sync(url: str, pdf_path: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("UPDATE urls SET status='done', pdf_path=?, updated_at=CURRENT_TIMESTAMP WHERE url=?", (pdf_path, url))
    conn.commit()
    conn.close()

def db_mark_failed_sync(url: str, error: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "UPDATE urls SET status='failed', retries=retries+1, error=?, updated_at=CURRENT_TIMESTAMP WHERE url=?",
        (error[:500], url)
    )
    conn.commit()
    conn.close()

def db_reset_stuck_sync():
    conn = sqlite3.connect(str(DB_PATH))
    result = conn.execute("UPDATE urls SET status='pending' WHERE status='processing'")
    conn.commit()
    rows = result.rowcount
    conn.close()
    return rows

# =============================================================================
# EXCEL LOADER – skips rows without a title
# =============================================================================
def load_excel(path: Path) -> List[dict]:
    wb = load_workbook(str(path), read_only=True)
    if "Links" in wb.sheetnames:
        ws = wb["Links"]
    else:
        ws = wb.active
    print(f"📄 Using sheet: {ws.title}")

    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value:
            headers[str(cell.value).strip().lower()] = col_idx

    url_col = None
    for possible in ["url", "links", "link"]:
        if possible in headers:
            url_col = headers[possible]
            break
    if not url_col:
        raise ValueError("No URL column found. Expected 'url', 'Links', or 'link'.")

    title_col = None
    for possible in ["title", "headline"]:
        if possible in headers:
            title_col = headers[possible]
            break
    if not title_col:
        raise ValueError("No title column found. Expected 'title'.")

    date_col = None
    for possible in ["date_published", "date"]:
        if possible in headers:
            date_col = headers[possible]
            break

    records = []
    skipped_no_title = 0
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        url_cell = row[url_col - 1].value
        url = str(url_cell).strip() if url_cell else ""
        if not url.startswith("http"):
            continue

        title = str(row[title_col - 1].value).strip() if row[title_col - 1].value else ""
        if not title:
            skipped_no_title += 1
            continue

        date_val = ""
        if date_col:
            date_val = row[date_col - 1].value
            date_val = str(date_val).strip() if date_val else ""

        records.append({
            "url": url,
            "title": title,
            "publication": "The Star Malaysia",
            "date": date_val,
        })

    print(f"📥 Loaded {len(records)} rows with title. Skipped {skipped_no_title} rows without title.")
    return records

# =============================================================================
# PROCESS ONE URL (with retries)
# =============================================================================
async def process_url(metadata: dict) -> bool:
    url = metadata["url"]
    db_mark_processing_sync(url)
    last_error = "unknown error"
    for attempt in range(1, MAX_RETRIES + 1):
        print(f"   [Attempt {attempt}/{MAX_RETRIES}] {url[:80]}")
        success, result = await capture_one_article(metadata)
        if success:
            db_mark_done_sync(url, result)
            return True
        last_error = str(result)
        print(f"   ❌ Failed: {last_error[:120]}")
        if attempt < MAX_RETRIES:
            await asyncio.sleep(5)
    db_mark_failed_sync(url, last_error)
    return False

# =============================================================================
# REPORT GENERATOR – only successful rows (status='done')
# =============================================================================
def generate_report_excel():
    """Export an Excel report with URL, Publication, Title, Date, PDF Filename for successful captures."""
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute("""
        SELECT url, title, publication, date, pdf_path
        FROM urls
        WHERE status = 'done' AND pdf_path IS NOT NULL AND pdf_path != ''
        ORDER BY updated_at DESC
    """)
    rows = cur.fetchall()
    conn.close()

    if not rows:
        print("⚠️ No successful captures to report.")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Report"

    headers = ["URL", "Publication", "Title", "Date Published", "PDF Filename"]
    ws.append(headers)

    for row in rows:
        url, title, publication, date, pdf_path = row
        pdf_filename = Path(pdf_path).name if pdf_path else ""
        ws.append([url, publication, title, date, pdf_filename])

    # Auto-size columns
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[col_letter].width = adjusted_width

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_name = f"star_report_{timestamp}.xlsx"
    report_path = OUTPUT_ROOT / report_name
    wb.save(str(report_path))
    print(f"📊 Report saved: {report_path} (contains {len(rows)} successful rows)")

# =============================================================================
# MAIN
# =============================================================================
async def main():
    OUTPUT_ROOT.mkdir(exist_ok=True)
    db_init()
    stuck = db_reset_stuck_sync()
    if stuck:
        print(f"♻️  Reset {stuck} stuck 'processing' rows to 'pending'.")

    if not EXCEL_PATH.exists():
        print(f"❌ Excel file not found: {EXCEL_PATH}")
        return

    records = load_excel(EXCEL_PATH)
    inserted = db_populate_sync(records)
    if inserted:
        print(f"📥 {inserted} new URLs inserted.")

    pending = db_load_pending_sync()
    print(f"📊 Pending URLs: {len(pending)}")
    if not pending:
        print("✅ All articles already processed.")
        generate_report_excel()
        return

    semaphore = asyncio.Semaphore(MAX_CONCURRENT)
    async def bounded(meta):
        async with semaphore:
            return await process_url(meta)

    results = await asyncio.gather(*[bounded(m) for m in pending])

    total = len(pending)
    success = sum(results)
    print(f"\n{'='*50}")
    print(f"✅ Completed: {success}/{total}")
    print(f"❌ Failed   : {total - success}/{total}")
    print(f"📁 Output folder: {OUTPUT_ROOT}")

    # Generate the final report with only successful rows
    generate_report_excel()

if __name__ == "__main__":
    asyncio.run(main())