#!/usr/bin/env python3
"""
Free Malaysia Today article screenshots and PDF generation.

This module supports both the legacy Excel workflow and the PostgreSQL
workflow used by Sorter.py.
"""

import asyncio
import glob
import shutil
import signal
import sqlite3
import sys
import uuid
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import List, Tuple

from PIL import Image
from fpdf import FPDF
from fpdf.enums import XPos, YPos
from openpyxl import load_workbook
from playwright.async_api import async_playwright


BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "FMT_Links.xlsx"
OUTPUT_ROOT = BASE_DIR / "screenshots_FMT"
DB_PATH = BASE_DIR / "FMT_screenshot_tracker.db"

MAX_CONCURRENT = 5
MAX_RETRIES = 3
CAPTURE_WIDTH = 1280

_LOGO_CANDIDATES = [
    BASE_DIR.parent / "verity_logo_thumbnail.png",
    BASE_DIR / "verity_logo_thumbnail.png",
    "halocheck_logo.png",
    "thumbnail_halocheck_logo_original.png",
    "logo.png",
]
LOGO_PATH = next(
    (Path(name) if isinstance(name, Path) else BASE_DIR / name
     for name in _LOGO_CANDIDATES
     if (Path(name) if isinstance(name, Path) else BASE_DIR / name).exists()),
    None,
)

A4_W_MM, A4_H_MM = 210, 297
MARGIN_MM = 10
HEADER_H_MM = 32
FOOTER_H_MM = 30
CONTENT_W_MM = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
PX_PER_MM = CAPTURE_WIDTH / CONTENT_W_MM
CONTENT_H_PX = int(CONTENT_H_MM * PX_PER_MM)

JPEG_QUALITY = 10
JPEG_OPTIMIZE = True

# FMT-specific selectors retained from the previous Selenium script.
FMT_STICKY_SELECTORS = [
    "section.sticky.top-0",
    "nav.top-navbar",
    "div.flex.flex-row.items-center.justify-between.py-2",
]


def cleanup_temp_files():
    removed = 0
    if OUTPUT_ROOT.exists():
        for temp_dir in OUTPUT_ROOT.glob("temp_*"):
            if temp_dir.is_dir():
                shutil.rmtree(temp_dir, ignore_errors=True)
                removed += 1
    for pattern in [
        "/tmp/playwright_chromium*",
        "/tmp/playwright*",
        "/tmp/.org.chromium*",
    ]:
        for path in glob.glob(pattern):
            try:
                shutil.rmtree(path, ignore_errors=True)
                removed += 1
            except Exception:
                pass
    if removed:
        print(f"Cleaned up {removed} temp folder(s)")


def handle_sigint(signum, frame):
    print("\nInterrupted! Cleaning up temporary files...")
    cleanup_temp_files()
    print("Cleanup complete.")
    sys.exit(0)


signal.signal(signal.SIGINT, handle_sigint)


def sanitize(text: str) -> str:
    replacements = {
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u2026": "...",
        "\u2022": "-",
    }
    if text is None:
        return ""
    for old, new in replacements.items():
        text = text.replace(old, new)
    return text.encode("latin-1", errors="ignore").decode("latin-1")


def format_date_for_pdf(date_val) -> str:
    if not date_val:
        return datetime.now().strftime("%B %d, %Y")
    if isinstance(date_val, datetime):
        return date_val.strftime("%B %d, %Y")

    value = str(date_val).strip()
    if " " in value:
        value = value.split()[0]
    for fmt in (
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%d.%m.%Y",
        "%m/%d/%Y",
        "%m-%d-%Y",
    ):
        try:
            return datetime.strptime(value, fmt).strftime("%B %d, %Y")
        except ValueError:
            continue
    return value


async def kill_popups_and_stickies(page):
    close_selectors = [
        "button:has-text('Close')",
        "button:has-text('close')",
        "button:has-text('Dismiss')",
        "button:has-text('×')",
        "button[aria-label*='close']",
        "button[aria-label*='Close']",
        "button[aria-label*='dismiss']",
        "button[aria-label*='Dismiss']",
        "[aria-label*='Close']",
        "[aria-label*='close']",
        ".close",
        ".modal-close",
        ".popup-close",
        ".dismiss",
        ".tp-close",
        ".tp-modal-close",
        "#closeBtn",
        "#closeModal",
        "#dismissPopup",
    ]
    for selector in close_selectors:
        try:
            for element in await page.query_selector_all(selector):
                if await element.is_visible():
                    await element.click(timeout=3000)
                    await page.wait_for_timeout(300)
        except Exception:
            pass

    remove_selectors = [
        ".tp-modal",
        ".tp-backdrop",
        ".modal",
        ".modal-backdrop",
        ".newsletter-popup",
        ".subscription-wall",
        ".paywall",
        ".cookie-banner",
        "#onetrust-banner-sdk",
        "[role='dialog']",
        ".popup",
        ".overlay",
        ".advertisement",
        "div[id*='ad']",
        "div[class*='ad']",
        "iframe[src*='ads']",
        *FMT_STICKY_SELECTORS,
    ]
    for selector in remove_selectors:
        try:
            await page.evaluate(
                "(selector) => document.querySelectorAll(selector).forEach(el => el.remove())",
                selector,
            )
        except Exception:
            pass

    await page.evaluate("""
        document.querySelectorAll('*').forEach(el => {
            const style = window.getComputedStyle(el);
            const marker = `${el.id} ${typeof el.className === 'string' ? el.className : ''}`.toLowerCase();
            if ((style.position === 'fixed' || style.position === 'sticky') &&
                (marker.includes('popup') ||
                 marker.includes('modal') ||
                 marker.includes('newsletter') ||
                 marker.includes('banner') ||
                 marker.includes('advert'))) {
                el.remove();
            }
        });
    """)
    await page.wait_for_timeout(500)


class PDFReport(FPDF):
    def __init__(self, title, date_published, source_url):
        super().__init__()
        self.title_text = sanitize(title or "Free Malaysia Today Article")
        self.publication = "Free Malaysia Today"
        self.date = sanitize(date_published)
        self.url = sanitize(source_url)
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
        font_size = 10 if len(self.title_text) > 90 else 11
        self.set_y(5)
        self.set_font("Helvetica", "", font_size)
        self.cell(text_width, 7, self.title_text, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.set_font("Helvetica", "", 11)
        self.cell(text_width, 7, self.publication, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        self.cell(
            text_width,
            7,
            f"Date Published: {self.date}",
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.set_font("Helvetica", "I", 8)
        self.multi_cell(
            text_width,
            4,
            self.url,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
            link=self.url,
        )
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
        self.cell(0, 0, "www.verityintel.com", align="L")
        self.cell(
            0,
            0,
            "  2025 Verity Intelligence. All rights reserved. Terms of Use | Privacy Policy",
            align="R",
        )

    def add_strip_page(self, image_path):
        self.add_page()
        with Image.open(str(image_path)) as image:
            img_w_px, img_h_px = image.size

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


def slice_full_page(full_png: Path, temp_dir: Path) -> List[Path]:
    with Image.open(full_png).convert("RGB") as image:
        img_w, img_h = image.size
        if img_w != CAPTURE_WIDTH:
            scale = CAPTURE_WIDTH / img_w
            image = image.resize(
                (CAPTURE_WIDTH, int(img_h * scale)),
                Image.Resampling.LANCZOS,
            )
            img_w, img_h = image.size

        strips = []
        index = 0
        y = 0
        while y < img_h:
            bottom = min(y + CONTENT_H_PX, img_h)
            strip = image.crop((0, y, img_w, bottom))
            if strip.height < CONTENT_H_PX:
                padded = Image.new("RGB", (img_w, CONTENT_H_PX), "white")
                padded.paste(strip, (0, 0))
                strip = padded
            strip_path = temp_dir / f"strip_{index:04d}.jpg"
            strip.save(
                strip_path,
                "JPEG",
                quality=JPEG_QUALITY,
                optimize=JPEG_OPTIMIZE,
            )
            strips.append(strip_path)
            index += 1
            y += CONTENT_H_PX
    return strips


async def capture_one_article(metadata: dict) -> Tuple[bool, str]:
    url = metadata["url"]
    title = metadata.get("title") or "Free Malaysia Today Article"
    date = format_date_for_pdf(metadata.get("date", ""))

    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    pdf_filename = f"{uuid.uuid4().hex}.pdf"
    pdf_path = OUTPUT_ROOT / pdf_filename
    temp_dir = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
    temp_dir.mkdir(parents=True, exist_ok=True)

    async with async_playwright() as playwright:
        browser = await playwright.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
        )
        context = await browser.new_context(
            viewport={"width": CAPTURE_WIDTH, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
        )
        page = await context.new_page()

        async def block_media(route):
            if route.request.resource_type == "media":
                await route.abort()
            else:
                await route.continue_()

        await page.route("**/*", block_media)

        try:
            print(f"      Navigating to {url[:80]}...")
            try:
                response = await page.goto(
                    url,
                    wait_until="domcontentloaded",
                    timeout=60000,
                )
                if response and response.status >= 400:
                    raise RuntimeError(f"HTTP {response.status}")
            except Exception as error:
                print(f"      Initial navigation failed: {error}; retrying...")
                await page.goto(url, wait_until="commit", timeout=60000)

            try:
                await page.wait_for_selector(
                    "article, main, #main, .content, .article, .story",
                    timeout=30000,
                )
            except Exception:
                await page.wait_for_function(
                    "document.body && document.body.innerText "
                    "&& document.body.innerText.length > 500",
                    timeout=30000,
                )

            await page.evaluate("""
                async () => {
                    const distance = 500;
                    const delay = 100;
                    let position = 0;
                    while (position < document.body.scrollHeight) {
                        window.scrollBy(0, distance);
                        position += distance;
                        await new Promise(resolve => setTimeout(resolve, delay));
                    }
                    window.scrollTo(0, 0);
                }
            """)
            await page.wait_for_timeout(2000)
            await kill_popups_and_stickies(page)
            await page.evaluate("window.scrollTo(0, 0)")
            await page.wait_for_timeout(500)

            full_png = temp_dir / "full_page.png"
            print("      Taking screenshot...")
            await page.screenshot(
                path=str(full_png),
                full_page=True,
                animations="disabled",
            )

            with Image.open(full_png) as image:
                full_height = image.height
                if full_height < 500:
                    raise RuntimeError(f"Screenshot too short ({full_height}px)")
                print(f"      Screenshot height: {full_height}px")

            strips = slice_full_page(full_png, temp_dir)
            if not strips:
                raise RuntimeError("No image strips generated")

            pdf = PDFReport(title, date, url)
            for strip in strips:
                pdf.add_strip_page(strip)
                strip.unlink(missing_ok=True)

            pdf_buffer = BytesIO()
            pdf.output(pdf_buffer)
            pdf_bytes = pdf_buffer.getvalue()
            if not pdf_bytes.startswith(b"%PDF"):
                raise RuntimeError("Generated file does not start with %PDF")

            pdf_path.write_bytes(pdf_bytes)
            full_png.unlink(missing_ok=True)
            try:
                temp_dir.rmdir()
            except Exception:
                pass

            print(
                f"      PDF: {pdf_filename} "
                f"({len(strips)} pages) - {len(pdf_bytes) / 1024:.1f} KB"
            )
            return True, str(pdf_path)

        except Exception as error:
            print(f"      Capture error: {type(error).__name__}: {error}")
            for file in temp_dir.glob("*"):
                file.unlink(missing_ok=True)
            try:
                temp_dir.rmdir()
            except Exception:
                pass
            return False, str(error)
        finally:
            await browser.close()


def db_init():
    with sqlite3.connect(str(DB_PATH)) as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS urls (
                url TEXT PRIMARY KEY,
                title TEXT,
                date TEXT,
                publication TEXT,
                status TEXT DEFAULT 'pending',
                pdf_filename TEXT,
                error TEXT
            )
            """
        )


async def process_url(metadata: dict) -> bool:
    url = metadata["url"]
    success, result = await capture_one_article(metadata)
    with sqlite3.connect(str(DB_PATH)) as connection:
        if success:
            connection.execute(
                """
                UPDATE urls
                SET status='done', pdf_filename=?, error=NULL
                WHERE url=?
                """,
                (Path(result).name, url),
            )
            return True
        connection.execute(
            "UPDATE urls SET status='failed', error=? WHERE url=?",
            (str(result), url),
        )
    return False


def load_excel_records(path: Path) -> list:
    workbook = load_workbook(path, read_only=True)
    sheet = workbook.active
    headers = [str(cell.value).strip().lower() if cell.value else "" for cell in next(sheet.iter_rows())]
    records = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        item = dict(zip(headers, row))
        url = item.get("links") or item.get("url") or item.get("link")
        if url:
            records.append({
                "url": str(url).strip(),
                "title": item.get("title") or "Free Malaysia Today Article",
                "date": item.get("date") or "",
                "publication": "Free Malaysia Today",
            })
    workbook.close()
    return records


async def main():
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    db_init()
    cleanup_temp_files()

    if not EXCEL_PATH.exists():
        print(f"Excel file not found: {EXCEL_PATH}")
        return

    records = load_excel_records(EXCEL_PATH)
    with sqlite3.connect(str(DB_PATH)) as connection:
        for record in records:
            connection.execute(
                """
                INSERT OR IGNORE INTO urls
                (url, title, date, publication, status)
                VALUES (?, ?, ?, ?, 'pending')
                """,
                (
                    record["url"],
                    record["title"],
                    str(record["date"]),
                    record["publication"],
                ),
            )
        pending = [
            row[0]
            for row in connection.execute(
                "SELECT url FROM urls WHERE status='pending' OR status='failed'"
            ).fetchall()
        ]

    record_by_url = {record["url"]: record for record in records}
    selected = [record_by_url[url] for url in pending if url in record_by_url]
    semaphore = asyncio.Semaphore(MAX_CONCURRENT)

    async def bounded(metadata):
        async with semaphore:
            return await process_url(metadata)

    results = await asyncio.gather(*[bounded(record) for record in selected])
    success = sum(results)
    print(
        f"\nCompleted: {success}/{len(results)}; "
        f"Output: {OUTPUT_ROOT}"
    )


if __name__ == "__main__":
    asyncio.run(main())
