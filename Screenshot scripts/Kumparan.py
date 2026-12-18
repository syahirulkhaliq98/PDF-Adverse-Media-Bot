#!/usr/bin/env python3
"""Kumparan article screenshots and PDF generation."""

import asyncio
import re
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
EXCEL_PATH = BASE_DIR / "Kumparan_Links.xlsx"
OUTPUT_ROOT = BASE_DIR / "screenshots_Kumparan"
DB_PATH = BASE_DIR / "Kumparan_screenshot_tracker.db"

MAX_RETRIES = 3
CAPTURE_WIDTH = 1280
VIEWPORT_HEIGHT = 900
JPEG_QUALITY = 12
PAGE_SETTLE_DELAY_MS = 2000

ARTICLE_CAPTURE_SELECTOR = "#desktop-container > div:nth-child(2)"
ARTICLE_COVER_SELECTOR = "[data-qa-id='top-cover']"
ARTICLE_TITLE_SELECTOR = "[data-qa-id='story-title']"
ARTICLE_BODY_SELECTOR = "#content-wrapper"
ARTICLE_DATE_SELECTOR = "[data-qa-id='story-author-section']"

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
HEADER_H_MM = 42
FOOTER_H_MM = 30
CONTENT_W_MM = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
PX_PER_MM = CAPTURE_WIDTH / CONTENT_W_MM
CONTENT_H_PX = int(CONTENT_H_MM * PX_PER_MM)


def sanitize(value: Any) -> str:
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
    text = str(value or "")
    for old, new in replacements.items():
        text = text.replace(old, new)
    return text.encode("latin-1", errors="replace").decode("latin-1")


def format_date_for_pdf(value: Any) -> str:
    if not value:
        return "Not provided"
    if isinstance(value, datetime):
        return value.strftime("%B %d, %Y")

    text = str(value).strip()
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).strftime(
            "%B %d, %Y"
        )
    except ValueError:
        for date_format in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(text, date_format).strftime(
                    "%B %d, %Y"
                )
            except ValueError:
                continue
    return text


class PDFReport(FPDF):
    def __init__(self, title: str, date_published: str, source_url: str):
        super().__init__()
        self.title_text = sanitize(title)
        self.publication = "Kumparan"
        self.date_published = sanitize(date_published)
        self.source_url = source_url
        self.compress = True

    def header(self):
        logo_width = 48
        if LOGO_PATH and LOGO_PATH.is_file():
            with Image.open(LOGO_PATH) as logo_image:
                logo_width_px, logo_height_px = logo_image.size
            logo_height = logo_width * logo_height_px / logo_width_px
            if logo_height > 28:
                logo_height = 28
                logo_width = logo_height * logo_width_px / logo_height_px
            self.image(
                str(LOGO_PATH),
                x=self.w - self.r_margin - logo_width,
                y=2,
                w=logo_width,
                h=logo_height,
            )

        text_width = self.w - self.l_margin - self.r_margin
        if LOGO_PATH:
            text_width -= 52
        self.set_y(5)
        self.set_font("Helvetica", "", 9 if len(self.title_text) > 90 else 10)
        self.multi_cell(
            text_width,
            5,
            self.title_text,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.set_font("Helvetica", "", 9)
        self.cell(
            text_width,
            5,
            self.publication,
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.cell(
            text_width,
            5,
            f"Date Published: {self.date_published}",
            new_x=XPos.LMARGIN,
            new_y=YPos.NEXT,
        )
        self.set_font("Helvetica", "I", 7)
        self.multi_cell(text_width, 4, self.source_url, link=self.source_url)
        self.ln(2)

    def footer(self):
        self.set_y(-FOOTER_H_MM)
        self.set_font("Helvetica", "", 7)
        footer_lines = (
            "Information on this site is not an exhaustive source of information on the individual/subject matter of the search.",
            "Any reports or articles contained herein are not reflective of any conclusive findings. Our database may not comprehensively",
            "reflect all or subsequent developments in any matter relating to the individual/subject searched for. You are strongly advised",
            "to conduct further inquiries for any information that post-dates the date on which the search result was last modified.",
        )
        for line in footer_lines:
            self.cell(
                0,
                4,
                line,
                align="C",
                new_x=XPos.LMARGIN,
                new_y=YPos.NEXT,
            )
        self.ln(3)
        self.cell(0, 0, "www.verityintel.com", align="L")
        self.cell(
            0,
            0,
            "  2025 Verity Intelligence. All rights reserved.",
            align="R",
        )

    def add_strip_page(self, image_path: Path):
        self.add_page()
        with Image.open(image_path) as image:
            image_width, image_height = image.size

        scale = CONTENT_W_MM / image_width
        image_width_mm = CONTENT_W_MM
        image_height_mm = image_height * scale
        if image_height_mm > CONTENT_H_MM:
            scale = CONTENT_H_MM / image_height
            image_height_mm = CONTENT_H_MM
            image_width_mm = image_width * scale

        x = MARGIN_MM + (CONTENT_W_MM - image_width_mm) / 2
        self.image(
            str(image_path),
            x=x,
            y=HEADER_H_MM + 5,
            w=image_width_mm,
            h=image_height_mm,
        )


def slice_full_page(full_image: Path, temp_dir: Path) -> List[Path]:
    with Image.open(full_image).convert("RGB") as image:
        image_width, image_height = image.size
        if image_width != CAPTURE_WIDTH:
            scale = CAPTURE_WIDTH / image_width
            image = image.resize(
                (CAPTURE_WIDTH, int(image_height * scale)),
                Image.Resampling.LANCZOS,
            )
            image_width, image_height = image.size

        strips = []
        for index, top in enumerate(range(0, image_height, CONTENT_H_PX)):
            bottom = min(top + CONTENT_H_PX, image_height)
            strip = image.crop((0, top, image_width, bottom))
            if strip.height < CONTENT_H_PX:
                padded = Image.new("RGB", (image_width, CONTENT_H_PX), "white")
                padded.paste(strip, (0, 0))
                strip = padded
            strip_path = temp_dir / f"strip_{index:04d}.jpg"
            strip.save(strip_path, "JPEG", quality=JPEG_QUALITY, optimize=True)
            strips.append(strip_path)
    return strips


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
                headless=True,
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
            if response and response.status >= 400:
                raise RuntimeError(f"HTTP {response.status}")

            article = page.locator(ARTICLE_CAPTURE_SELECTOR)
            await article.wait_for(state="visible", timeout=45000)
            title_locator = page.locator(ARTICLE_TITLE_SELECTOR)
            await title_locator.wait_for(state="visible", timeout=30000)
            body = page.locator(ARTICLE_BODY_SELECTOR)
            await body.wait_for(state="visible", timeout=30000)
            await page.wait_for_function(
                """selector => {
                    const body = document.querySelector(selector);
                    return body &&
                        body.querySelectorAll(
                            "[data-qa-id='story-paragraph']"
                        ).length > 0 &&
                        body.innerText.trim().length > 30;
                }""",
                arg=ARTICLE_BODY_SELECTOR,
                timeout=45000,
            )

            try:
                await page.wait_for_load_state("networkidle", timeout=15000)
            except PlaywrightTimeoutError:
                print("      Network idle timed out; using the loaded article.")

            title = (await title_locator.inner_text()).strip()
            if not title:
                raise RuntimeError("Article headline did not render.")

            raw_date = metadata.get("date")
            if not raw_date:
                date_locator = page.locator(ARTICLE_DATE_SELECTOR).first
                if await date_locator.count():
                    date_text = (await date_locator.inner_text()).strip()
                    date_match = re.search(
                        r"\b\d{1,2}\s+[A-Za-z]+\s+\d{4}\b",
                        date_text,
                    )
                    if date_match:
                        raw_date = date_match.group(0)
            date_published = format_date_for_pdf(raw_date)

            await article.evaluate(
                """async element => {
                    const images = Array.from(element.querySelectorAll("img"));
                    images.forEach(image => {
                        image.loading = "eager";
                    });
                    await Promise.all(
                        images.map(image =>
                            image.decode().catch(() => undefined)
                        )
                    );
                }"""
            )
            await page.wait_for_timeout(PAGE_SETTLE_DELAY_MS)
            await page.evaluate("window.scrollTo(0, 0)")
            article_bounds = await page.evaluate(
                """selectors => {
                    const cover = document.querySelector(selectors.cover);
                    const body = document.querySelector(selectors.body);
                    if (!cover || !body) {
                        throw new Error("Article capture bounds are missing.");
                    }
                    const coverRect = cover.getBoundingClientRect();
                    const bodyRect = body.getBoundingClientRect();
                    const left = Math.min(coverRect.left, bodyRect.left);
                    const right = Math.max(coverRect.right, bodyRect.right);
                    const top = coverRect.top + window.scrollY;
                    const bottom = bodyRect.bottom + window.scrollY;
                    return {
                        x: left + window.scrollX,
                        y: top,
                        width: right - left,
                        height: bottom - top
                    };
                }""",
                {"cover": ARTICLE_COVER_SELECTOR, "body": ARTICLE_BODY_SELECTOR},
            )
            full_page_path = temp_dir / "full_page.png"
            await page.screenshot(
                path=str(full_page_path),
                full_page=True,
                animations="disabled",
                timeout=60000,
            )
            screenshot_path = temp_dir / "article.png"
            with Image.open(full_page_path) as full_page:
                scale = full_page.width / CAPTURE_WIDTH
                left = round(article_bounds["x"] * scale)
                top = round(article_bounds["y"] * scale)
                right = round(
                    (article_bounds["x"] + article_bounds["width"]) * scale
                )
                bottom = round(
                    (article_bounds["y"] + article_bounds["height"]) * scale
                )
                if (
                    left < 0
                    or top < 0
                    or right > full_page.width
                    or bottom > full_page.height
                ):
                    raise RuntimeError(
                        "Article bounds fall outside the full-page screenshot."
                    )
                article_image = full_page.crop((left, top, right, bottom))
                article_image.save(screenshot_path)
                article_image.close()
            with Image.open(screenshot_path) as screenshot:
                if screenshot.height < 300:
                    raise RuntimeError(
                        f"Article screenshot too short ({screenshot.height}px)"
                    )

            strips = slice_full_page(screenshot_path, temp_dir)
            if not strips:
                raise RuntimeError("No screenshot slices were generated.")

            pdf = PDFReport(title, date_published, url)
            for strip_path in strips:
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
        if pdf_path.exists():
            pdf_path.unlink()
        return False, str(error)
    finally:
        if browser is not None:
            await browser.close()
        shutil.rmtree(temp_dir)


def init_tracker() -> None:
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
        rows = workbook.active.iter_rows(values_only=True)
        headers = next(rows, ())
        header_names = [
            str(value).strip().casefold() if value is not None else ""
            for value in headers
        ]
        records = []
        for values in rows:
            row = dict(zip(header_names, values))
            url = row.get("links") or row.get("url") or row.get("link")
            if url:
                records.append(
                    {
                        "url": str(url).strip(),
                        "title": str(row.get("title") or ""),
                        "date": str(row.get("date") or ""),
                    }
                )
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
        if attempt < MAX_RETRIES:
            await asyncio.sleep(5)

    with sqlite3.connect(DB_PATH) as connection:
        connection.execute(
            "UPDATE articles SET status='failed', error=? WHERE url=?",
            (last_error, url),
        )
    return False


async def main() -> None:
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
        succeeded += await process_url(
            {
                "url": url,
                "title": title,
                "date": date,
            "publication": "Kumparan",
            }
        )

    print(f"Completed: {succeeded}/{len(queued_records)} article(s).")
    print(f"PDF output: {OUTPUT_ROOT}")


if __name__ == "__main__":
    asyncio.run(main())