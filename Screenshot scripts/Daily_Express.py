1

#!/usr/bin/env python3
"""
daily_express_screenshot.py – optimized for reliability & speed
Concurrency = 3, paywall-aware, full-page capture.
"""

import asyncio
import sqlite3
import secrets
from pathlib import Path
from datetime import datetime
from typing import List, Tuple

from PIL import Image
from playwright.async_api import async_playwright
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# VERBOSE MODE – set True for detailed logs
# =============================================================================
VERBOSE = False

# =============================================================================
# COMPRESSION QUALITY – lower = smaller PDF
# =============================================================================
JPEG_QUALITY = 15

# =============================================================================
# RANDOM NAME GENERATOR
# =============================================================================
def random_hex_name() -> str:
    return secrets.token_hex(16)

# =============================================================================
# CONFIGURATION
# =============================================================================
EXCEL_PATH        = Path("Daily_express_links_ready_2.xlsx")
OUTPUT_ROOT       = Path("screenshots_daily_express")
DB_PATH           = Path("daily_express_tracker.db")
OUTPUT_EXCEL      = Path("Daily_express_links_ready_2_with_pdf.xlsx")

MAX_CONCURRENT    = 3                      # balanced
MAX_GLOBAL_RETRIES = 3                     # total attempts per URL
CAPTURE_WIDTH     = 1280
TIMEOUT_MS        = 120000                 # 2 min for slow pages

# Paywall & ad selectors (add more as needed)
REMOVE_SELECTORS = [
    "header.sticky", "nav.top-navbar", ".cookie-banner", ".advertisement",
    "div[id*='ad']", "div[class*='ad']", "iframe[src*='ads']",
    ".newsletter-popup", ".modal", "#onetrust-banner-sdk",
    "div.elementor-location-header", "div.elementor-sticky--effects",
    "div.jeg_ad", "div.jeg_news_ticker",
    "div.jeg_nav_col.jeg_nav_left", "div.jeg_nav_col.jeg_nav_right",
    # Paywall / subscribe overlays
    ".subscribe-overlay", ".paywall", ".login-modal",
    ".subscription-prompt", "#paywall",
    "div[class*='subscribe']", "div[class*='paywall']",
    "div[class*='gate']", ".member-only", ".premium-content",
]

CLOSE_BUTTONS = [
    ".tp-modal-close", ".modal-close", ".close-dialog",
    "[aria-label='Close']", "button:has-text('No thanks')",
    "button:has-text('Continue')", "a:has-text('Continue reading')",
]

LOGO_PATH = None
BASE_DIR = Path(__file__).resolve().parent
for candidate in [
    BASE_DIR.parent / "verity_logo_thumbnail.png",
    BASE_DIR / "verity_logo_thumbnail.png",
    BASE_DIR / "halocheck_logo.png",
    BASE_DIR / "thumbnail_halocheck_logo_original.png",
    BASE_DIR / "logo.png",
]:
    if candidate.exists():
        LOGO_PATH = candidate
        break

# A4 layout
A4_W, A4_H = 210, 297
MARGIN = 10
HEADER_H = 32
FOOTER_H = 30
CONTENT_W = A4_W - 2 * MARGIN
CONTENT_H = A4_H - HEADER_H - FOOTER_H - 2 * MARGIN
PX_PER_MM = CAPTURE_WIDTH / CONTENT_W
CONTENT_H_PX = int(CONTENT_H * PX_PER_MM)

# =============================================================================
# TEXT SANITIZER & DATE FORMATTER
# =============================================================================
def sanitize(text: str) -> str:
    replacements = {
        "'": "'", "'": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u2026": "...", "\u2022": "-",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", errors="ignore").decode("latin-1")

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
# PDF CLASS – using modern FPDF API
# =============================================================================
class DailyExpressPDF(FPDF):
    def __init__(self, title, publication, date, url):
        super().__init__()
        self.title_text = title
        self.publication = publication
        self.date = date
        self.url = url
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
            self.image(
                str(LOGO_PATH),
                x=self.w - self.r_margin - logo_width_mm,
                y=2,
                w=logo_width_mm,
                h=logo_height_mm,
            )
        text_width = self.w - self.l_margin - self.r_margin - (52 if LOGO_PATH else 0)
        self.set_y(5)
        self.set_font("Helvetica", "", 11)
        self.cell(text_width, 7, sanitize(self.title_text), 0, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.cell(text_width, 7, sanitize(self.publication), 0, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.cell(text_width, 7, sanitize(f"Date Published: {self.date}"), 0, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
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
            self.cell(0, 5, line, align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.ln(5)
        self.set_font("Helvetica", "", 8)
        self.cell(0, 0, "www.verityintel.com", align="L")
        self.cell(0, 0, "  2025 Verity Intelligence. All rights reserved. Terms of Use | Privacy Policy", align="R")

    def add_strip_page(self, image_path):
        self.add_page()
        with Image.open(str(image_path)) as im:
            img_w_px, img_h_px = im.size
        scale = CONTENT_W / img_w_px
        img_w_mm = CONTENT_W
        img_h_mm = img_h_px * scale
        if img_h_mm > CONTENT_H:
            scale = CONTENT_H / img_h_px
            img_h_mm = CONTENT_H
            img_w_mm = img_w_px * scale
        x = MARGIN + (CONTENT_W - img_w_mm) / 2
        y = HEADER_H + 5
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
            strip.save(strip_path, "JPEG", quality=JPEG_QUALITY, optimize=True)
            strips.append(strip_path)
            idx += 1
            y += CONTENT_H_PX
    return strips

# =============================================================================
# STEALTH & CLEANUP (paywall‑aware)
# =============================================================================
async def apply_stealth(page):
    await page.evaluate("""
        Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
        Object.defineProperty(navigator, 'plugins', {get: () => [1,2,3,4,5]});
        Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
        window.chrome = { runtime: {} };
        delete window.cdc_adoQpoasnfa76pfcZLmcfl_Array;
        delete window.cdc_adoQpoasnfa76pfcZLmcfl_Promise;
        delete window.cdc_adoQpoasnfa76pfcZLmcfl_Symbol;
    """)

async def clean_page(page):
    # 1. Try to close popups / paywall buttons
    for selector in CLOSE_BUTTONS:
        try:
            buttons = await page.query_selector_all(selector)
            for btn in buttons:
                if await btn.is_visible():
                    await btn.click()
                    await page.wait_for_timeout(300)
        except Exception:
            pass

    # 2. Remove paywall overlays and other unwanted elements
    for selector in REMOVE_SELECTORS:
        try:
            await page.evaluate(f"""
                document.querySelectorAll('{selector}').forEach(el => el.style.display = 'none');
            """)
        except Exception:
            pass

    # 3. Remove sticky/fixed elements that might block content
    await page.evaluate("""
        document.querySelectorAll('*').forEach(el => {
            const s = getComputedStyle(el);
            if (s.position === 'sticky' || s.position === 'fixed') el.style.display = 'none';
        });
    """)
    await page.wait_for_timeout(500)

# =============================================================================
# CORE CAPTURE (optimised)
# =============================================================================
async def capture_one_article(metadata: dict, temp_dir: Path, url_index: int, total_urls: int) -> Tuple[bool, str]:
    url = metadata["url"]
    title = metadata.get("title") or "Daily Express Article"
    publication = metadata.get("publication") or "Daily Express Malaysia"
    date_raw = str(metadata.get("date", "")).strip()
    date = format_date_for_pdf(date_raw)

    pdf_filename = f"{random_hex_name()}.pdf"
    pdf_path = OUTPUT_ROOT / pdf_filename

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--disable-blink-features=AutomationControlled",
                "--disable-features=IsolateOrigins,site-per-process",
                "--ignore-certificate-errors",
                "--disable-web-security",
            ]
        )
        context = await browser.new_context(
            viewport={"width": CAPTURE_WIDTH, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            ignore_https_errors=True,
            extra_http_headers={
                "Accept-Language": "en-US,en;q=0.9",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
                "Accept-Encoding": "gzip, deflate, br",
                "DNT": "1",
                "Connection": "keep-alive",
                "Upgrade-Insecure-Requests": "1",
            }
        )
        page = await context.new_page()
        await apply_stealth(page)

        # Inner retry loop – 3 attempts per URL
        for attempt in range(1, 4):
            try:
                if VERBOSE:
                    print(f"   Connecting to {url[:80]}... (attempt {attempt})")

                # 1. Navigate – use 'load' to avoid endless network idle
                response = await page.goto(url, wait_until="load", timeout=90000)
                if response and response.status >= 400:
                    html = await page.content()
                    debug_path = OUTPUT_ROOT / f"debug_{random_hex_name()[:8]}.html"
                    debug_path.write_text(html[:5000])
                    print(f"   ⚠️ HTTP {response.status} – saved debug to {debug_path}")
                    raise Exception(f"HTTP {response.status}")

                # 2. Immediately try to close any paywall/popup
                for selector in CLOSE_BUTTONS:
                    try:
                        await page.click(selector, timeout=3000)
                        await page.wait_for_timeout(500)
                    except:
                        pass

                # 3. Remove paywall overlays (some may remain)
                await clean_page(page)

                # 4. Wait for actual article text (content length > 500 chars)
                #    This is more reliable than waiting for a specific selector.
                try:
                    await page.wait_for_function(
                        """() => {
                            // Try common article containers first
                            const selectors = [
                                '.story-content', '.article-body', '.post-content',
                                '.entry-content', 'article', '.content', '#content'
                            ];
                            for (let s of selectors) {
                                const el = document.querySelector(s);
                                if (el && el.innerText.length > 500) return true;
                            }
                            // Fallback: any text on page
                            return document.body.innerText.length > 800;
                        }""",
                        timeout=40000
                    )
                except:
                    # If still not enough text, wait a bit longer
                    await page.wait_for_timeout(10000)

                # 5. Smart scrolling until page height stabilises
                last_height = 0
                stable_count = 0
                max_scrolls = 20   # enough for most articles
                for _ in range(max_scrolls):
                    await page.evaluate("window.scrollBy(0, document.body.scrollHeight)")
                    await page.wait_for_timeout(1200)   # short wait to let content load
                    new_height = await page.evaluate("document.body.scrollHeight")
                    if new_height == last_height:
                        stable_count += 1
                        if stable_count >= 2:
                            break
                    else:
                        stable_count = 0
                    last_height = new_height
                # Scroll back to top and give extra time for lazy images
                await page.evaluate("window.scrollTo(0, 0)")
                await page.wait_for_timeout(3000)

                # 6. Final cleanup (overlays may appear after scrolling)
                await clean_page(page)
                await page.wait_for_timeout(1000)

                # 7. Take full-page screenshot
                full_png = temp_dir / "full_page.png"
                await page.screenshot(path=str(full_png), full_page=True, animations="disabled")

                # 8. Validate – only check minimum height (relaxed)
                with Image.open(full_png) as img:
                    img_h = img.height
                    if VERBOSE:
                        print(f"   Screenshot height: {img_h}px")
                    if img_h < 600:
                        raise Exception(f"Screenshot too short ({img_h}px) – page may be blocked")

                # 9. Slice and generate PDF
                strips = slice_full_page(full_png, temp_dir)
                if not strips:
                    raise Exception("No strips generated")

                pdf = DailyExpressPDF(title, publication, date, url)
                for sp in strips:
                    pdf.add_strip_page(sp)
                    sp.unlink(missing_ok=True)

                pdf.output(str(pdf_path))
                full_png.unlink(missing_ok=True)

                print(f"   ✅ [{url_index}/{total_urls}] {pdf_filename} ({len(strips)} pages)")
                await browser.close()
                return True, str(pdf_path)

            except Exception as e:
                if attempt < 3:
                    if VERBOSE:
                        print(f"   ⚠️ Attempt {attempt} failed: {str(e)[:200]}")
                    else:
                        print(f"   🔄 Retry {attempt}/3 for {url[:60]}...")
                    await asyncio.sleep(5)
                else:
                    error_msg = str(e)[:500]
                    print(f"   ❌ [{url_index}/{total_urls}] Failed after 3 attempts: {error_msg}")
                    try:
                        await browser.close()
                    except Exception:
                        pass
                    return False, error_msg

    return False, "All capture attempts failed"

# =============================================================================
# DATABASE FUNCTIONS (unchanged)
# =============================================================================
def db_init():
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("""
        CREATE TABLE IF NOT EXISTS urls (
            url TEXT PRIMARY KEY,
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
            (r["url"], r["title"], r.get("publication", ""), r.get("date", ""))
        )
        if cur.rowcount:
            inserted += 1
        else:
            conn.execute(
                "UPDATE urls SET title=?, publication=?, date=? WHERE url=? AND status != 'done'",
                (r["title"], r.get("publication", ""), r.get("date", ""), r["url"])
            )
    conn.commit()
    conn.close()
    return inserted

def db_load_pending_sync() -> List[dict]:
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute(
        "SELECT url, title, publication, date FROM urls "
        "WHERE status = 'pending' AND retries < ?",
        (MAX_GLOBAL_RETRIES,)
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

def db_reset_stuck_sync() -> int:
    conn = sqlite3.connect(str(DB_PATH))
    result = conn.execute("UPDATE urls SET status='pending' WHERE status='processing'")
    conn.commit()
    rows = result.rowcount
    conn.close()
    return rows

def db_reset_failed_sync() -> int:
    conn = sqlite3.connect(str(DB_PATH))
    result = conn.execute("UPDATE urls SET status='pending', error=NULL WHERE status='failed'")
    conn.commit()
    rows = result.rowcount
    conn.close()
    return rows

def db_get_url_to_pdf_map() -> dict:
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute(
        "SELECT url, pdf_path FROM urls WHERE status = 'done' AND pdf_path IS NOT NULL"
    )
    rows = cur.fetchall()
    conn.close()
    result = {}
    for url, pdf_path in rows:
        if pdf_path:
            result[url] = Path(pdf_path).name
    return result

def db_get_summary() -> dict:
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute("SELECT status, COUNT(*) FROM urls GROUP BY status")
    rows = cur.fetchall()
    conn.close()
    return {r[0]: r[1] for r in rows}

# =============================================================================
# EXCEL LOADER (unchanged)
# =============================================================================
def load_excel() -> List[dict]:
    wb = load_workbook(str(EXCEL_PATH), read_only=True)
    ws = wb["Links"] if "Links" in wb.sheetnames else wb.active
    print(f"📄 Using sheet: {ws.title}")

    headers = {}
    for col_idx, cell in enumerate(ws[1], start=1):
        if cell.value:
            headers[str(cell.value).strip().lower()] = col_idx

    url_col = next((headers[k] for k in ["url", "links", "link"] if k in headers), None)
    if not url_col:
        raise ValueError("No URL column found")

    title_col = next((headers[k] for k in ["title", "headline"] if k in headers), None)
    if not title_col:
        raise ValueError("No title column found")

    pub_col  = next((headers[k] for k in ["publication", "source"] if k in headers), None)
    date_col = next((headers[k] for k in ["date_published", "date"] if k in headers), None)

    records = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        url_val = row[url_col - 1].value
        url = str(url_val).strip() if url_val else ""
        if not url.startswith("http"):
            continue
        title = str(row[title_col - 1].value).strip() if row[title_col - 1].value else ""
        if not title:
            print(f"⚠️ Skipping row {row_idx} – missing title")
            continue
        pub = str(row[pub_col - 1].value).strip() if pub_col and row[pub_col - 1].value else "Daily Express Malaysia"
        date_val = str(row[date_col - 1].value).strip() if date_col and row[date_col - 1].value else ""
        records.append({"url": url, "title": title, "publication": pub, "date": date_val})
    return records

# =============================================================================
# EXPORT EXCEL (unchanged)
# =============================================================================
def export_excel_with_pdf_names():
    url_to_pdf = db_get_url_to_pdf_map()
    if not url_to_pdf:
        print("⚠️  No completed PDFs found in DB yet — skipping Excel export.")
        return

    wb_src = load_workbook(str(EXCEL_PATH))
    ws_src = wb_src["Links"] if "Links" in wb_src.sheetnames else wb_src.active

    headers = {}
    for col_idx, cell in enumerate(ws_src[1], start=1):
        if cell.value:
            headers[str(cell.value).strip().lower()] = col_idx

    url_col = next((headers[k] for k in ["url", "links", "link"] if k in headers), None)
    if not url_col:
        print("❌ Cannot export Excel — no URL column found.")
        return

    header_font     = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill     = PatternFill("solid", start_color="2E4057")
    pdf_header_fill = PatternFill("solid", start_color="1B7F4F")
    cell_font       = Font(name="Arial", size=10)
    pdf_cell_font   = Font(name="Arial", size=10, color="1155CC")
    center_align    = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align      = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin",   color="CCCCCC"),
        right=Side(style="thin",  color="CCCCCC"),
        top=Side(style="thin",    color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = ws_src.title

    total_src_cols = ws_src.max_column
    pdf_col_idx    = total_src_cols + 1
    matched        = 0

    for row_idx, src_row in enumerate(ws_src.iter_rows(), start=1):
        is_header = (row_idx == 1)

        for col_idx, src_cell in enumerate(src_row, start=1):
            dst_cell = ws_out.cell(row=row_idx, column=col_idx, value=src_cell.value)
            if is_header:
                dst_cell.font      = header_font
                dst_cell.fill      = header_fill
                dst_cell.alignment = center_align
            else:
                dst_cell.font      = cell_font
                dst_cell.alignment = left_align
            dst_cell.border = thin_border

        pdf_cell = ws_out.cell(row=row_idx, column=pdf_col_idx)
        pdf_cell.border = thin_border

        if is_header:
            pdf_cell.value     = "pdf_filename"
            pdf_cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=11)
            pdf_cell.fill      = pdf_header_fill
            pdf_cell.alignment = center_align
        else:
            url_val  = src_row[url_col - 1].value
            pdf_name = ""
            if url_val:
                pdf_name = url_to_pdf.get(str(url_val).strip(), "")
                if pdf_name:
                    matched += 1
            pdf_cell.value     = pdf_name
            pdf_cell.font      = pdf_cell_font if pdf_name else cell_font
            pdf_cell.alignment = left_align
            if url_val:
                if pdf_name:
                    pdf_cell.fill = PatternFill("solid", start_color="D6F5E3")
                else:
                    pdf_cell.fill = PatternFill("solid", start_color="FDECEA")

    col_widths = {}
    for row in ws_out.iter_rows():
        for cell in row:
            if cell.value:
                col_widths[cell.column] = max(
                    col_widths.get(cell.column, 0),
                    min(len(str(cell.value)), 60)
                )
    for col_num, width in col_widths.items():
        ws_out.column_dimensions[get_column_letter(col_num)].width = width + 4

    ws_out.freeze_panes = "A2"
    ws_out.row_dimensions[1].height = 22
    for row_idx in range(2, ws_out.max_row + 1):
        ws_out.row_dimensions[row_idx].height = 18

    wb_out.save(str(OUTPUT_EXCEL))
    total_data_rows = ws_src.max_row - 1
    print(f"📊 Excel exported: {OUTPUT_EXCEL.name}")
    print(f"   Rows: {total_data_rows} | Matched with PDF: {matched} | Missing: {total_data_rows - matched}")

# =============================================================================
# PROCESS ONE URL
# =============================================================================
async def process_url(metadata: dict, temp_dir: Path, idx: int, total: int) -> bool:
    url = metadata["url"]
    db_mark_processing_sync(url)
    if not VERBOSE:
        print(f"   📥 [{idx}/{total}] Processing {url[:70]}...")
    success, result = await capture_one_article(metadata, temp_dir, idx, total)
    if success:
        db_mark_done_sync(url, result)
        return True
    db_mark_failed_sync(url, result)
    return False

# =============================================================================
# MAIN
# =============================================================================
async def main():
    OUTPUT_ROOT.mkdir(exist_ok=True)
    db_init()

    stuck = db_reset_stuck_sync()
    if stuck:
        print(f"♻️  Reset {stuck} stuck 'processing' row(s) to 'pending'.")

    if not EXCEL_PATH.exists():
        print(f"❌ Excel file not found: {EXCEL_PATH}")
        return

    records = load_excel()
    print(f"📥 Loaded {len(records)} rows from Excel.")
    inserted = db_populate_sync(records)
    if inserted:
        print(f"📥 {inserted} new URL(s) inserted.")

    summary = db_get_summary()
    print(f"📊 DB status — " + " | ".join(f"{k}: {v}" for k, v in sorted(summary.items())))

    pending = db_load_pending_sync()
    print(f"📊 Pending URLs to process: {len(pending)}")

    if not pending:
        print("✅ All articles already processed (or none are pending).")
        failed_count = summary.get("failed", 0)
        if failed_count:
            print(f"ℹ️  {failed_count} URL(s) previously failed. To retry them, run with --retry-failed flag.")
        export_excel_with_pdf_names()
        return

    temp_run_dir = OUTPUT_ROOT / random_hex_name()
    temp_run_dir.mkdir(exist_ok=True)

    semaphore = asyncio.Semaphore(MAX_CONCURRENT)

    async def bounded(meta, idx, total):
        async with semaphore:
            url_temp = temp_run_dir / random_hex_name()
            url_temp.mkdir(exist_ok=True)
            try:
                return await process_url(meta, url_temp, idx, total)
            finally:
                for f in url_temp.glob("*"):
                    f.unlink(missing_ok=True)
                try:
                    url_temp.rmdir()
                except Exception:
                    pass

    total_pending = len(pending)
    tasks = [bounded(meta, i + 1, total_pending) for i, meta in enumerate(pending)]
    results = await asyncio.gather(*tasks)

    # Clean up
    for f in temp_run_dir.glob("*"):
        try:
            if f.is_dir():
                for sub in f.glob("*"):
                    sub.unlink(missing_ok=True)
                f.rmdir()
            else:
                f.unlink(missing_ok=True)
        except Exception:
            pass
    try:
        temp_run_dir.rmdir()
    except Exception:
        pass

    success_count = sum(results)
    print(f"\n{'='*50}")
    print(f"✅ Completed: {success_count}/{total_pending}")
    print(f"❌ Failed   : {total_pending - success_count}/{total_pending}")
    if total_pending - success_count:
        print("   To retry failed URLs, run: python daily_express_screenshot.py --retry-failed")
    print(f"📁 Output folder: {OUTPUT_ROOT.absolute()}")

    print(f"\n📝 Generating output Excel with pdf_filename column...")
    export_excel_with_pdf_names()

# =============================================================================
# ENTRY POINT
# =============================================================================
if __name__ == "__main__":
    import sys
    if "--retry-failed" in sys.argv:
        db_init()
        reset_count = db_reset_failed_sync()
        print(f"♻️  Reset {reset_count} failed URL(s) to 'pending'. Re-running...")
    asyncio.run(main())