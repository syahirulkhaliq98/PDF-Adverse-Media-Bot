3

"""
nst_screenshot_to_pdf.py – Specifically for New Straits Times (NST)
Screenshots NST articles, saves as compressed A4 PDFs.
- Ensures full page load before screenshot (networkidle + container wait)
- Cleans up temp files on Ctrl+C or mid-shutdown
- Resets stuck 'processing' rows to 'pending' on every startup
- All failed/interrupted URLs are retried on next run
- Generates final Excel report with PDF filenames (successful rows only)
"""

import asyncio
import sqlite3
import uuid
import glob
import shutil
import signal
import sys
from pathlib import Path
from datetime import datetime
from typing import List, Tuple
from io import BytesIO

from PIL import Image
from playwright.async_api import async_playwright
from fpdf import FPDF
from openpyxl import load_workbook, Workbook

# =============================================================================
# CONFIGURATION
# =============================================================================
BASE_DIR        = Path(__file__).parent
EXCEL_PATH      = BASE_DIR / "NST_Links_Chi_Xian_1_FINAL.xlsx"
OUTPUT_ROOT     = BASE_DIR / "screenshots_NST"
DB_PATH         = BASE_DIR / "NST_screenshot_tracker.db"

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

A4_W_MM, A4_H_MM   = 210, 297
MARGIN_MM           = 10
HEADER_H_MM         = 32
FOOTER_H_MM         = 30
CONTENT_W_MM        = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM        = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
PX_PER_MM           = CAPTURE_WIDTH / CONTENT_W_MM
CONTENT_H_PX        = int(CONTENT_H_MM * PX_PER_MM)

JPEG_QUALITY  = 10
JPEG_OPTIMIZE = True

# =============================================================================
# TEMP FILE CLEANUP (unchanged)
# =============================================================================
def cleanup_temp_files():
    removed = 0
    if OUTPUT_ROOT.exists():
        for temp_dir in OUTPUT_ROOT.glob("temp_*"):
            if temp_dir.is_dir():
                shutil.rmtree(temp_dir, ignore_errors=True)
                removed += 1
    for pattern in ["/tmp/playwright_chromium*", "/tmp/playwright*", "/tmp/.org.chromium*"]:
        for path in glob.glob(pattern):
            try:
                shutil.rmtree(path, ignore_errors=True)
                removed += 1
            except Exception:
                pass
    if removed:
        print(f"🧹 Cleaned up {removed} temp folder(s)")

def handle_sigint(signum, frame):
    print("\n⚠️  Interrupted! Cleaning up temp files...")
    cleanup_temp_files()
    print("✅ Cleanup done. Progress saved to DB — re-run to continue.")
    sys.exit(0)

signal.signal(signal.SIGINT, handle_sigint)

# =============================================================================
# TEXT SANITIZER & DATE FORMATTER (unchanged)
# =============================================================================
def sanitize(text: str) -> str:
    replacements = {
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u2026": "...", "\u2022": "-",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", errors="ignore").decode("latin-1")

def format_date_for_pdf(date_val) -> str:
    if not date_val:
        return datetime.now().strftime("%B %d, %Y")
    if isinstance(date_val, datetime):
        return date_val.strftime("%B %d, %Y")
    s = str(date_val).strip()
    if " " in s:
        s = s.split()[0]
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%B %d, %Y")
        except ValueError:
            continue
    return s

# =============================================================================
# POPUP / STICKY KILLER (unchanged)
# =============================================================================
async def kill_popups_and_stickies(page):
    close_selectors = [
        "button:has-text('Close')", "button:has-text('close')",
        "button:has-text('Dismiss')", "button:has-text('×')",
        "button[aria-label*='close']", "button[aria-label*='Close']",
        "button[aria-label*='dismiss']", "button[aria-label*='Dismiss']",
        "[aria-label*='Close']", "[aria-label*='close']",
        ".close", ".modal-close", ".popup-close", ".dismiss",
        ".tp-close", ".tp-modal-close", "div[class*='close']",
        "button[class*='close']", "a[class*='close']",
        "#closeBtn", "#closeModal", "#dismissPopup",
    ]
    for selector in close_selectors:
        try:
            elements = await page.query_selector_all(selector)
            for el in elements:
                if await el.is_visible():
                    await el.click()
                    await page.wait_for_timeout(300)
        except Exception:
            pass

    remove_selectors = [
        ".tp-modal", ".tp-backdrop", ".modal", ".modal-backdrop",
        ".newsletter-popup", ".subscription-wall", ".paywall",
        ".cookie-banner", "#onetrust-banner-sdk",
        ".advertisement", "div[id*='ad']", "div[class*='ad']", "iframe[src*='ads']",
        "[role='dialog']", ".popup", ".overlay", ".mfp-container",
    ]
    for selector in remove_selectors:
        try:
            await page.evaluate(f"document.querySelectorAll('{selector}').forEach(el => el.remove());")
        except Exception:
            pass

    await page.evaluate("""
        document.querySelectorAll('*').forEach(el => {
            const s = window.getComputedStyle(el);
            if ((s.position === 'sticky' || s.position === 'fixed') &&
                (el.id.toLowerCase().includes('ad') ||
                 el.className.toLowerCase().includes('ad') ||
                 el.id.toLowerCase().includes('banner') ||
                 el.id.toLowerCase().includes('popup') ||
                 el.className.toLowerCase().includes('popup'))) {
                el.remove();
            }
        });
    """)
    await page.wait_for_timeout(500)

# =============================================================================
# PDF CLASS – fixed for older fpdf (no new_x/new_y)
# =============================================================================
class PDFReport(FPDF):
    def __init__(self, title, date_published, source_url):
        super().__init__()
        self.title_text   = title
        self.publication  = "New Straits Times"
        self.date         = date_published
        self.url          = source_url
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
# IMAGE SLICING (unchanged)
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
# CORE CAPTURE FUNCTION – IMPROVED LOADING
# =============================================================================
async def capture_one_article(metadata: dict) -> Tuple[bool, str]:
    url      = metadata["url"]
    title    = metadata.get("title") or "NST Article"
    date     = format_date_for_pdf(metadata.get("date", ""))

    pdf_filename = f"{uuid.uuid4().hex}.pdf"
    pdf_path     = OUTPUT_ROOT / pdf_filename
    temp_dir     = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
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
            if route.request.resource_type == "media":
                await route.abort()
            else:
                await route.continue_()
        await page.route("**/*", block_heavy)

        try:
            print(f"      Navigating to {url[:80]}...")
            # ---- IMPROVED LOADING ----
            # 1. Try networkidle first (waits for network to settle)
            try:
                response = await page.goto(url, wait_until="networkidle", timeout=60000)
                if response and response.status >= 400:
                    raise Exception(f"HTTP {response.status}")
            except Exception as e:
                print(f"      networkidle failed: {e}, falling back to 'commit'...")
                await page.goto(url, wait_until="commit", timeout=60000)

            # 2. Wait for a specific article container (NST typically uses article or .story-body)
            print("      Waiting for article container...")
            try:
                await page.wait_for_selector('article, .story-body, .article-body, #main-content, .content', timeout=30000)
            except Exception:
                # Fallback: wait for body text length
                print("      Container not found, waiting for body text...")
                await page.wait_for_function(
                    "document.body && document.body.innerText && document.body.innerText.length > 500",
                    timeout=30000
                )

            # 3. Scroll slowly and repeatedly to trigger lazy-load
            print("      Scrolling to load all content...")
            await page.evaluate("""
                async () => {
                    const distance = 300;
                    const delay = 200;
                    let totalHeight = 0;
                    while (totalHeight < document.body.scrollHeight) {
                        window.scrollBy(0, distance);
                        totalHeight += distance;
                        await new Promise(r => setTimeout(r, delay));
                    }
                    // Scroll back up to load top images
                    window.scrollTo(0, 0);
                    await new Promise(r => setTimeout(r, 1000));
                    // Scroll down again to ensure lazy-load
                    totalHeight = 0;
                    while (totalHeight < document.body.scrollHeight) {
                        window.scrollBy(0, distance);
                        totalHeight += distance;
                        await new Promise(r => setTimeout(r, delay));
                    }
                }
            """)
            await page.wait_for_timeout(3000)  # extra buffer for images

            # 4. Remove popups and stickies
            await kill_popups_and_stickies(page)

            # 5. Final scroll to bottom and top to capture everything
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight);")
            await page.wait_for_timeout(1000)
            await page.evaluate("window.scrollTo(0, 0);")
            await page.wait_for_timeout(1000)

            # 6. Take screenshot
            full_png = temp_dir / "full_page.png"
            print("      Taking screenshot...")
            await page.screenshot(path=str(full_png), full_page=True, animations="disabled")
            await browser.close()

            with Image.open(full_png) as img:
                full_h = img.height
                if full_h < 500:
                    raise Exception(f"Screenshot too short ({full_h}px)")
                print(f"      Screenshot height: {full_h}px")

            strips = slice_full_page(full_png, temp_dir)
            if not strips:
                raise Exception("No strips generated")

            pdf = PDFReport(title, date, url)
            for sp in strips:
                pdf.add_strip_page(sp)
                sp.unlink(missing_ok=True)

            pdf_buffer = BytesIO()
            pdf.output(pdf_buffer)
            pdf_bytes = pdf_buffer.getvalue()

            if not pdf_bytes.startswith(b'%PDF'):
                raise Exception("Generated PDF does not start with %PDF")

            pdf_path.write_bytes(pdf_bytes)

            # Clean up temp folder
            full_png.unlink(missing_ok=True)
            try:
                temp_dir.rmdir()
            except Exception:
                pass

            print(f"      ✅ PDF: {pdf_filename} ({len(strips)} pages) – {len(pdf_bytes) / 1024:.1f} KB")
            return True, str(pdf_path)

        except Exception as e:
            print(f"      ❌ Capture error: {type(e).__name__}: {e}")
            try:
                await browser.close()
            except Exception:
                pass
            # Clean up temp folder on failure
            for f in temp_dir.glob("*"):
                f.unlink(missing_ok=True)
            try:
                temp_dir.rmdir()
            except Exception:
                pass
            return False, str(e)

# =============================================================================
# DATABASE (unchanged)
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
            (r["url"], r.get("title", ""), "New Straits Times", r.get("date", ""))
        )
        if cur.rowcount:
            inserted += 1
        else:
            conn.execute(
                "UPDATE urls SET title=?, date=? WHERE url=? AND status != 'done'",
                (r.get("title", ""), r.get("date", ""), r["url"])
            )
    conn.commit()
    conn.close()
    return inserted

def db_load_pending_sync() -> List[dict]:
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute(
        "SELECT url, title, publication, date FROM urls WHERE status = 'pending'"
    )
    rows = cur.fetchall()
    conn.close()
    return [{"url": r[0], "title": r[1], "publication": r[2], "date": r[3]} for r in rows]

def db_mark_processing_sync(url: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "UPDATE urls SET status='processing', updated_at=CURRENT_TIMESTAMP WHERE url=?", (url,)
    )
    conn.commit()
    conn.close()

def db_mark_done_sync(url: str, pdf_path: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "UPDATE urls SET status='done', pdf_path=?, updated_at=CURRENT_TIMESTAMP WHERE url=?",
        (pdf_path, url)
    )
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
    r1 = conn.execute("UPDATE urls SET status='pending', retries=0 WHERE status='processing'")
    r2 = conn.execute("UPDATE urls SET status='pending', retries=0 WHERE status='failed'")
    conn.commit()
    stuck  = r1.rowcount
    failed = r2.rowcount
    conn.close()
    return stuck, failed

# =============================================================================
# EXCEL LOADER (unchanged)
# =============================================================================
def load_excel(path: Path) -> List[dict]:
    wb = load_workbook(str(path), read_only=True)
    ws = wb["Links"] if "Links" in wb.sheetnames else wb.active
    print(f"📄 Using sheet: {ws.title}")

    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value:
            headers[str(cell.value).strip().lower()] = col_idx

    url_col = next((headers[k] for k in ["url", "links", "link"] if k in headers), None)
    if not url_col:
        raise ValueError("No URL column found. Expected 'url', 'links', or 'link'.")

    title_col = next((headers[k] for k in ["title", "headline"] if k in headers), None)
    if not title_col:
        raise ValueError("No title column found. Expected 'title' or 'headline'.")

    date_col = next((headers[k] for k in ["date_published", "date"] if k in headers), None)

    records = []
    skipped_no_title = 0
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        url_val = row[url_col - 1].value
        url = str(url_val).strip() if url_val else ""
        if not url.startswith("http"):
            continue

        title = str(row[title_col - 1].value).strip() if row[title_col - 1].value else ""
        if not title:
            skipped_no_title += 1
            continue

        date_val = ""
        if date_col:
            raw = row[date_col - 1].value
            date_val = str(raw).strip() if raw else ""

        records.append({"url": url, "title": title, "date": date_val})

    print(f"📥 Loaded {len(records)} rows with title. Skipped {skipped_no_title} rows without title.")
    return records

# =============================================================================
# PROCESS ONE URL (unchanged)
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
# REPORT GENERATOR (unchanged)
# =============================================================================
def generate_report_excel():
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
    report_name = f"NST_report_{timestamp}.xlsx"
    report_path = OUTPUT_ROOT / report_name
    wb.save(str(report_path))
    print(f"📊 Report saved: {report_path} (contains {len(rows)} successful rows)")

# =============================================================================
# MAIN
# =============================================================================
async def main():
    OUTPUT_ROOT.mkdir(exist_ok=True)
    db_init()
    cleanup_temp_files()
    stuck, failed_reset = db_reset_stuck_sync()
    if stuck:
        print(f"♻️  Reset {stuck} stuck 'processing' URL(s) to 'pending' — will retry.")
    if failed_reset:
        print(f"♻️  Reset {failed_reset} previously failed URL(s) to 'pending' — will retry.")

    if not EXCEL_PATH.exists():
        print(f"❌ Excel file not found: {EXCEL_PATH}")
        return

    records = load_excel(EXCEL_PATH)
    inserted = db_populate_sync(records)
    if inserted:
        print(f"📥 {inserted} new URL(s) inserted.")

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

    total   = len(pending)
    success = sum(results)

    cleanup_temp_files()
    print(f"\n{'='*50}")
    print(f"✅ Completed : {success}/{total}")
    print(f"❌ Failed    : {total - success}/{total}")
    if total - success:
        print("   Re-run the script to retry failed URLs.")
    print(f"📁 Output    : {OUTPUT_ROOT}")
    generate_report_excel()

if __name__ == "__main__":
    asyncio.run(main())