#!/usr/bin/env python3
"""Borneo Post article screenshots and PDF generation."""

import asyncio
import shutil
import sqlite3
import tempfile
import uuid
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Tuple

from fpdf import FPDF
from fpdf.enums import XPos, YPos
from openpyxl import load_workbook
from PIL import Image
from playwright.async_api import TimeoutError as PlaywrightTimeoutError
from playwright.async_api import async_playwright


BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "Borneo_Post_Links.xlsx"
OUTPUT_ROOT = BASE_DIR / "screenshots_Borneo_Post"
DB_PATH = BASE_DIR / "Borneo_Post_screenshot_tracker.db"

MAX_RETRIES = 3
CAPTURE_WIDTH = 1280
VIEWPORT_HEIGHT = 900
JPEG_QUALITY = 12
NETWORK_IDLE_TIMEOUT_MS = 15000
PAGE_SETTLE_DELAY_MS = 2500
MANUAL_CHALLENGE_TIMEOUT_MS = 120000

LOGO_CANDIDATES = (
    BASE_DIR.parent / "verity_logo_thumbnail.png",
    BASE_DIR / "verity_logo_thumbnail.png",
    "halocheck_logo.png",
    "thumbnail_halocheck_logo_original.png",
    "logo.png",
)
LOGO_PATH = next(
    (
        Path(candidate)
        if isinstance(candidate, Path)
        else BASE_DIR / candidate
        for candidate in LOGO_CANDIDATES
        if (
            Path(candidate)
            if isinstance(candidate, Path)
            else BASE_DIR / candidate
        ).is_file()
    ),
    None,
)

A4_W_MM, A4_H_MM = 210, 297
MARGIN_MM = 10
HEADER_H_MM = 44
FOOTER_H_MM = 30
CONTENT_W_MM = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
PX_PER_MM = CAPTURE_WIDTH / CONTENT_W_MM
CONTENT_H_PX = int(CONTENT_H_MM * PX_PER_MM)

ARTICLE_CAPTURE_SELECTOR = "article.post"
ARTICLE_BODY_SELECTOR = "article.post .post-content.description"
ARTICLE_TITLE_SELECTOR = "article.post h1.post-title"
ARTICLE_DATE_SELECTOR = "meta[property='article:published_time']"
ARTICLE_TIME_SELECTOR = "article.post time.value-title"


class AccessDeniedError(RuntimeError):
    pass


def sanitize(text: Any) -> str:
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
    value = str(text or "")
    for old, new in replacements.items():
        value = value.replace(old, new)
    return value.encode("latin-1", errors="replace").decode("latin-1")


def format_date_for_pdf(date_value: Any) -> str:
    if not date_value:
        return "Not provided"
    if isinstance(date_value, datetime):
        return date_value.strftime("%B %d, %Y")

    value = str(date_value).strip()
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
        return parsed.strftime("%B %d, %Y")
    except ValueError:
        for date_format in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(value, date_format).strftime(
                    "%B %d, %Y"
                )
            except ValueError:
                continue
    return value


class PDFReport(FPDF):
    def __init__(self, title: str, date_published: str, source_url: str):
        super().__init__()
        self.title_text = sanitize(title)
        self.publication = "Borneo Post"
        self.date_published = sanitize(date_published)
        self.source_url = source_url
        self.compress = True

    def header(self):
        if LOGO_PATH and LOGO_PATH.is_file():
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

        logo_reserve_mm = 52 if LOGO_PATH else 0
        text_width = self.w - self.l_margin - self.r_margin - logo_reserve_mm
        self.set_y(5)
        font_size = 11 if len(self.title_text) <= 90 else 10
        while font_size > 8.5:
            self.set_font("Helvetica", "", font_size)
            if self.get_string_width(self.title_text) <= text_width:
                break
            font_size -= 0.5
        if self.get_string_width(self.title_text) <= text_width:
            self.cell(
                text_width,
                7,
                self.title_text,
                new_x=XPos.LMARGIN,
                new_y=YPos.NEXT,
            )
        else:
            self.multi_cell(
                text_width,
                7,
                self.title_text,
                new_x=XPos.LMARGIN,
                new_y=YPos.NEXT,
            )
        self.set_font("Helvetica", "", 11)
        self.cell(
            text_width,
            7,
            self.publication,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.cell(
            text_width,
            7,
            f"Date Published: {self.date_published}",
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.set_font("Helvetica", "I", 8)
        self.multi_cell(
            text_width,
            4,
            sanitize(self.source_url),
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
            link=self.source_url,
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

    def add_strip_page(self, image_path: Path):
        self.add_page()
        with Image.open(image_path) as image:
            image_width_px, image_height_px = image.size

        scale = CONTENT_W_MM / image_width_px
        output_width_mm = CONTENT_W_MM
        output_height_mm = image_height_px * scale
        if output_height_mm > CONTENT_H_MM:
            scale = CONTENT_H_MM / image_height_px
            output_height_mm = CONTENT_H_MM
            output_width_mm = image_width_px * scale

        x = MARGIN_MM + (CONTENT_W_MM - output_width_mm) / 2
        y = HEADER_H_MM + 5
        self.image(
            str(image_path),
            x=x,
            y=y,
            w=output_width_mm,
            h=output_height_mm,
        )


def slice_full_page(screenshot_path: Path, temp_dir: Path) -> List[Path]:
    with Image.open(screenshot_path) as source:
        image = source.convert("RGB")

    if image.width != CAPTURE_WIDTH:
        scale = CAPTURE_WIDTH / image.width
        image = image.resize(
            (CAPTURE_WIDTH, int(image.height * scale)),
            Image.Resampling.LANCZOS,
        )

    strips = []
    for index, top in enumerate(range(0, image.height, CONTENT_H_PX)):
        bottom = min(top + CONTENT_H_PX, image.height)
        strip = image.crop((0, top, image.width, bottom))
        if strip.height < CONTENT_H_PX:
            padded = Image.new("RGB", (image.width, CONTENT_H_PX), "white")
            padded.paste(strip, (0, 0))
            strip.close()
            strip = padded

        strip_path = temp_dir / f"strip_{index:04d}.jpg"
        strip.save(strip_path, "JPEG", quality=JPEG_QUALITY, optimize=True)
        strip.close()
        strips.append(strip_path)

    image.close()
    return strips


async def wait_for_article_images(page):
    await page.locator(ARTICLE_CAPTURE_SELECTOR).evaluate(
        """async article => {
            const images = Array.from(article.querySelectorAll("img"));
            for (const image of images) {
                image.loading = "eager";
                image.scrollIntoView({ block: "center" });
                await new Promise(resolve => setTimeout(resolve, 80));
            }
            await Promise.all(
                images.map(image => image.decode().catch(() => undefined))
            );
            window.scrollTo(0, 0);
            return images.length;
        }"""
    )


async def capture_one_article(metadata: Dict[str, Any]) -> Tuple[bool, str]:
    url = str(metadata.get("url") or "").strip()
    if not url:
        return False, "Article URL is required."

    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    pdf_path = OUTPUT_ROOT / f"{uuid.uuid4().hex}.pdf"
    temp_dir = Path(tempfile.mkdtemp(prefix="temp_", dir=OUTPUT_ROOT))
    browser = None

    try:
        async with async_playwright() as playwright:
            browser = await playwright.chromium.launch(
                headless=False,
                args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
            )
            context = await browser.new_context(
                viewport={"width": CAPTURE_WIDTH, "height": VIEWPORT_HEIGHT},
                user_agent=(
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/131.0.0.0 Safari/537.36"
                ),
            )
            page = await context.new_page()

            print(f"      Navigating to {url[:100]}...")
            response = await page.goto(
                url,
                wait_until="domcontentloaded",
                timeout=60000,
            )
            if response and response.status == 403:
                print(
                    "      HTTP 403: complete any site verification in the "
                    "browser window within 2 minutes."
                )
                try:
                    await page.wait_for_function(
                        """selectors => {
                            const title = document.querySelector(
                                selectors.title
                            );
                            const body = document.querySelector(
                                selectors.body
                            );
                            return title && title.innerText.trim() &&
                                body && body.innerText.trim().length > 100;
                        }""",
                        arg={
                            "title": ARTICLE_TITLE_SELECTOR,
                            "body": ARTICLE_BODY_SELECTOR,
                        },
                        timeout=MANUAL_CHALLENGE_TIMEOUT_MS,
                    )
                except PlaywrightTimeoutError as error:
                    raise AccessDeniedError(
                        "HTTP 403: the article did not become available after "
                        "manual verification."
                    ) from error
            elif response and response.status >= 400:
                raise RuntimeError(f"HTTP {response.status}")

            await page.locator(ARTICLE_CAPTURE_SELECTOR).wait_for(
                state="visible",
                timeout=45000,
            )
            await page.locator(ARTICLE_TITLE_SELECTOR).wait_for(
                state="visible",
                timeout=30000,
            )
            await page.wait_for_function(
                """selector => {
                    const body = document.querySelector(selector);
                    return body && body.innerText.trim().length > 100;
                }""",
                arg=ARTICLE_BODY_SELECTOR,
                timeout=45000,
            )

            try:
                await page.wait_for_load_state(
                    "networkidle",
                    timeout=NETWORK_IDLE_TIMEOUT_MS,
                )
            except PlaywrightTimeoutError:
                print("      Network idle timed out; using the loaded article.")

            title = (
                await page.locator(ARTICLE_TITLE_SELECTOR).inner_text()
            ).strip()
            if not title:
                title = str(metadata.get("title") or "").strip()
            if not title:
                title = await page.locator(
                    "meta[property='og:title']"
                ).get_attribute("content") or "Borneo Post Article"

            raw_date = metadata.get("date")
            if not raw_date:
                raw_date = await page.locator(ARTICLE_DATE_SELECTOR).get_attribute(
                    "content"
                )
            if not raw_date:
                raw_date = await page.locator(ARTICLE_TIME_SELECTOR).get_attribute(
                    "datetime"
                )
            date_published = format_date_for_pdf(raw_date)

            await wait_for_article_images(page)
            await page.wait_for_timeout(PAGE_SETTLE_DELAY_MS)

            screenshot_path = temp_dir / "article.png"
            await page.locator(ARTICLE_CAPTURE_SELECTOR).screenshot(
                path=str(screenshot_path),
                animations="disabled",
            )
            with Image.open(screenshot_path) as screenshot:
                if screenshot.height < 300:
                    raise RuntimeError(
                        f"Article screenshot too short ({screenshot.height}px)"
                    )

            strip_paths = slice_full_page(screenshot_path, temp_dir)
            if not strip_paths:
                raise RuntimeError("No screenshot slices were generated.")

            pdf = PDFReport(title, date_published, url)
            for strip_path in strip_paths:
                pdf.add_strip_page(strip_path)

            output = BytesIO()
            pdf.output(output)
            pdf_bytes = output.getvalue()
            if not pdf_bytes.startswith(b"%PDF-"):
                raise RuntimeError("Generated output is not a valid PDF.")
            pdf_path.write_bytes(pdf_bytes)

            await context.close()
            print(f"      PDF created: {pdf_path}")
            return True, str(pdf_path)
    except Exception as error:
        print(f"      Capture failed: {type(error).__name__}: {error}")
        pdf_path.unlink(missing_ok=True)
        return False, str(error)
    finally:
        if browser is not None:
            await browser.close()
        shutil.rmtree(temp_dir)


def init_tracker():
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS articles (
                url TEXT PRIMARY KEY,
                title TEXT,
                date TEXT,
                status TEXT NOT NULL DEFAULT 'pending',
                pdf_path TEXT,
                error TEXT
            )
            """
        )


def load_excel_records(path: Path) -> List[Dict[str, str]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = workbook.active
        rows = worksheet.iter_rows(values_only=True)
        headers = next(rows, ())
        header_names = [
            str(value).strip().casefold() if value is not None else ""
            for value in headers
        ]
        records = []
        for values in rows:
            row = dict(zip(header_names, values))
            url = row.get("links") or row.get("url") or row.get("link")
            if not url:
                continue
            records.append({
                "url": str(url).strip(),
                "title": str(row.get("title") or ""),
                "date": str(row.get("date") or ""),
            })
        return records
    finally:
        workbook.close()


async def process_url(metadata: Dict[str, str]) -> bool:
    url = metadata["url"]
    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            "UPDATE articles SET status='processing', error=NULL WHERE url=?",
            (url,),
        )

    last_error = "Capture failed."
    for attempt in range(1, MAX_RETRIES + 1):
        print(f"   Attempt {attempt}/{MAX_RETRIES}: {url}")
        success, result = await capture_one_article(metadata)
        if success:
            with sqlite3.connect(DB_PATH) as connection:
                connection.execute(
                    """
                    UPDATE articles
                    SET status='done', pdf_path=?, error=NULL
                    WHERE url=?
                    """,
                    (result, url),
                )
            return True

        last_error = result
        if result.startswith("HTTP 403:"):
            break
        if attempt < MAX_RETRIES:
            await asyncio.sleep(5)

    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            "UPDATE articles SET status='failed', error=? WHERE url=?",
            (last_error, url),
        )
    return False


async def main():
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    init_tracker()
    if not EXCEL_PATH.is_file():
        raise FileNotFoundError(
            f"Input workbook not found: {EXCEL_PATH}. "
            "Create it with Links, Title, and Date columns."
        )

    records = load_excel_records(EXCEL_PATH)
    with sqlite3.connect(DB_PATH) as connection:
        connection.executemany(
            """
            INSERT OR IGNORE INTO articles (url, title, date, status)
            VALUES (:url, :title, :date, 'pending')
            """,
            records,
        )
        queued_records = connection.execute(
            """
            SELECT url, title, date
            FROM articles
            WHERE status IN ('pending', 'failed')
            """
        ).fetchall()

    succeeded = 0
    for url, title, date in queued_records:
        metadata = {
            "url": url,
            "title": title,
            "date": date,
            "publication": "Borneo Post",
        }
        succeeded += await process_url(metadata)

    print(f"Completed: {succeeded}/{len(queued_records)} article(s).")
    print(f"PDF output: {OUTPUT_ROOT}")


if __name__ == "__main__":
    asyncio.run(main())
