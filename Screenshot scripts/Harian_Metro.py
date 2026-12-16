import asyncio
import sqlite3
import uuid
import glob
import shutil
import signal
import sys
from pathlib import Path
from datetime import datetime
from typing import List, Tuple, Set
from io import BytesIO

from PIL import Image
from playwright.async_api import async_playwright
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from openpyxl import load_workbook

# =============================================================================
# CONFIGURATION
# =============================================================================
BASE_DIR        = Path(__file__).parent
EXCEL_PATH      = BASE_DIR / "ScreenshotTask_CX_Harian_Metro_1.xlsx"
OUTPUT_ROOT     = BASE_DIR / "screenshots_Harian_Metro"
DB_PATH         = BASE_DIR / "Harian_Metro_screenshot_tracker.db"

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
# TEMP FILE CLEANUP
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
# TEXT SANITIZER
# =============================================================================
def sanitize(text: str) -> str:
    replacements = {
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u2026": "...", "\u2022": "-",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", errors="ignore").decode("latin-1")

# =============================================================================
# DATE FORMATTER – day‑first (plain text dates)
# =============================================================================
def format_date_for_pdf(date_val) -> str:
    if not date_val:
        return datetime.now().strftime("%B %d, %Y")
    if isinstance(date_val, datetime):
        return date_val.strftime("%B %d, %Y")
    s = str(date_val).strip()
    if " " in s:
        s = s.split()[0]
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%B %d, %Y")
        except ValueError:
            continue
    for fmt in ("%m/%d/%Y", "%m-%d-%Y", "%m.%d.%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%B %d, %Y")
        except ValueError:
            continue
    return s

# =============================================================================
# POPUP / STICKY KILLER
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
# PDF CLASS – Fixed header height, adaptive font size for long titles
# =============================================================================
class PDFReport(FPDF):
    def __init__(self, title, date_published, source_url):
        super().__init__()
        self.title_text   = title
        self.publication  = "Harian Metro"
        self.date         = date_published
        self.url          = source_url
        self.set_font("Helvetica", "", 11)
        self.compress = True

    def header(self):
        # Choose font size based on title length
        max_title_len_normal = 90
        normal_font_size = 11
        small_font_size = 10
        
        if len(self.title_text) > max_title_len_normal:
            font_size = small_font_size
        else:
            font_size = normal_font_size
        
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
        self.set_font("Helvetica", "", font_size)
        self.cell(text_width, 7, sanitize(self.title_text),
                  new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.set_font("Helvetica", "", 11)
        self.cell(text_width, 7, sanitize(self.publication),
                  new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.cell(text_width, 7, sanitize(f"Date Published: {self.date}"),
                  new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.set_font("Helvetica", "I", 8)
        self.multi_cell(text_width, 4, sanitize(self.url),
                        new_x=XPos.LMARGIN, new_y=YPos.NEXT, link=self.url)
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
            self.cell(0, 5, line, align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.ln(5)
        self.set_font("Helvetica", "", 8)
        self.cell(0, 0, "www.verityintel.com", align="L")
        self.cell(0, 0, "  2025 Verity Intelligence. All rights reserved. Terms of Use | Privacy Policy", align="R")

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
# IMAGE SLICING (fixed height)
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
            try:
                response = await page.goto(url, wait_until="domcontentloaded", timeout=60000)
                if response and response.status >= 400:
                    raise Exception(f"HTTP {response.status}")
            except Exception as e:
                print(f"      First attempt failed: {e}, retrying with 'commit'...")
                await page.goto(url, wait_until="commit", timeout=60000)

            print("      Waiting for content to load...")
            try:
                await page.wait_for_function(
                    "document.body && document.body.innerText && document.body.innerText.length > 500",
                    timeout=30000
                )
            except Exception:
                print("      Warning: Page may lack substantial text content.")

            await page.evaluate("""
                async () => {
                    let totalHeight = 0;
                    const distance = 500;
                    while (totalHeight < document.body.scrollHeight) {
                        window.scrollBy(0, distance);
                        totalHeight += distance;
                        await new Promise(r => setTimeout(r, 100));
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

def db_populate_sync(records: List[dict]) -> int:
    conn = sqlite3.connect(str(DB_PATH))
    inserted = 0
    for r in records:
        url = r["url"]
        title = r.get("title", "")
        pub = "Harian Metro"
        date = r.get("date", "")
        cur = conn.execute(
            "INSERT OR IGNORE INTO urls (url, title, publication, date, status) VALUES (?, ?, ?, ?, 'pending')",
            (url, title, pub, date)
        )
        if cur.rowcount:
            inserted += 1
        else:
            conn.execute(
                "UPDATE urls SET title=?, date=? WHERE url=? AND status != 'done'",
                (title, date, url)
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
# EXCEL LOADER + DEDUPLICATION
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
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        if len(row) <= max(url_col, title_col, date_col if date_col else 0) - 1:
            continue
        url_val = row[url_col - 1].value
        if not url_val:
            continue
        url = str(url_val).strip()
        if not url.startswith("http"):
            continue

        title_val = row[title_col - 1].value
        if not title_val:
            print(f"⚠️  Skipping row {row_idx} – missing title")
            continue
        title = str(title_val).strip()

        date_val = ""
        if date_col:
            raw = row[date_col - 1].value
            date_val = str(raw).strip() if raw else ""

        records.append({"url": url, "title": title, "date": date_val})

    print(f"📥 Loaded {len(records)} rows from {path.name}")
    return records

def deduplicate_records(records: List[dict]) -> List[dict]:
    seen = set()
    unique = []
    for r in records:
        key = (r["url"], r["title"], r["date"])
        if key not in seen:
            seen.add(key)
            unique.append(r)
        else:
            print(f"⏭️  Duplicate row skipped (Excel-level): {r['title'][:60]}")
    print(f"📊 Excel had {len(records)} rows, {len(unique)} unique after deduplication.")
    return unique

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
    unique_records = deduplicate_records(records)
    inserted = db_populate_sync(unique_records)
    if inserted:
        print(f"📥 {inserted} new URL(s) inserted into DB.")

    pending = db_load_pending_sync()
    print(f"📊 Pending URLs to process: {len(pending)}")
    if not pending:
        print("✅ All articles already processed (or none are pending).")
        return

    semaphore = asyncio.Semaphore(MAX_CONCURRENT)
    async def bounded(meta):
        async with semaphore:
            return await process_url(meta)

    results = await asyncio.gather(*[bounded(m) for m in pending])

    total = len(pending)
    success = sum(results)

    cleanup_temp_files()
    print(f"\n{'='*50}")
    print(f"✅ Completed : {success}/{total}")
    print(f"❌ Failed    : {total - success}/{total}")
    if total - success:
        print("   Re-run the script to retry failed URLs.")
    print(f"📁 Output    : {OUTPUT_ROOT}")

if __name__ == "__main__":
    asyncio.run(main())