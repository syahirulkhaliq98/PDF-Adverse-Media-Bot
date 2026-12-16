#!/usr/bin/env python3
"""Channel NewsAsia article screenshots and PDF generation."""

import asyncio
import sqlite3
import uuid
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Tuple

from fpdf import FPDF
from fpdf.enums import XPos, YPos
from openpyxl import load_workbook
from PIL import Image
from playwright.async_api import TimeoutError as PlaywrightTimeoutError
from playwright.async_api import async_playwright


BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "Channel_News_Asia_Links.xlsx"
OUTPUT_ROOT = BASE_DIR / "screenshots_Channel_News_Asia"
DB_PATH = BASE_DIR / "Channel_News_Asia_screenshot_tracker.db"

MAX_RETRIES = 3
CAPTURE_WIDTH = 1280
VIEWPORT_HEIGHT = 900
JPEG_QUALITY = 12
NETWORK_IDLE_TIMEOUT_MS = 15000
IMAGE_LOAD_TIMEOUT_MS = 20000
PAGE_SETTLE_DELAY_MS = 2500

LOGO_CANDIDATES = (
    BASE_DIR.parent / "verity_logo_thumbnail.png",
    BASE_DIR / "verity_logo_thumbnail.png",
    "halocheck_logo.png",
    "thumbnail_halocheck_logo_original.png",
    "logo.png",
)
LOGO_PATH = None
for candidate in LOGO_CANDIDATES:
    path = Path(candidate) if isinstance(candidate, Path) else BASE_DIR / candidate
    if path.exists():
        LOGO_PATH = path
        break

A4_W_MM, A4_H_MM = 210, 297
MARGIN_MM = 10
HEADER_H_MM = 32
FOOTER_H_MM = 30
CONTENT_W_MM = A4_W_MM - 2 * MARGIN_MM
CONTENT_H_MM = A4_H_MM - HEADER_H_MM - FOOTER_H_MM - 2 * MARGIN_MM
CONTENT_H_PX = int(CAPTURE_WIDTH / CONTENT_W_MM * CONTENT_H_MM)

ARTICLE_SELECTOR = "article.node--article-content[data-node-id]"
ARTICLE_TITLE_SELECTOR = f"{ARTICLE_SELECTOR} h1.h1--page-title"
ARTICLE_TEXT_SELECTOR = (
    f"{ARTICLE_SELECTOR} section.block-field-blocknodearticlefield-content "
    ".text-long"
)
ARTICLE_DATE_SELECTOR = "meta[name='cXenseParse:recs:publishtime']"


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
    value = str(text or "")
    for old, new in replacements.items():
        value = value.replace(old, new)
    return value.encode("latin-1", errors="replace").decode("latin-1")


def format_date_for_pdf(date_value) -> str:
    if not date_value:
        return "Not provided"
    if isinstance(date_value, datetime):
        return date_value.strftime("%B %d, %Y")

    value = str(date_value).strip()
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
        return parsed.strftime("%B %d, %Y")
    except ValueError:
        pass

    for date_format in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, date_format).strftime("%B %d, %Y")
        except ValueError:
            continue
    return value


class PDFReport(FPDF):
    def __init__(self, title: str, date_published: str, source_url: str):
        super().__init__()
        self.title_text = sanitize(title)
        self.publication = "Channel NewsAsia"
        self.date_published = sanitize(date_published)
        self.source_url = source_url
        self.compress = True

    def header(self):
        if LOGO_PATH:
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
        self.set_font("Helvetica", "", 10 if len(self.title_text) > 90 else 11)
        self.cell(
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
            image_width, image_height = image.size

        scale = CONTENT_W_MM / image_width
        output_width = CONTENT_W_MM
        output_height = image_height * scale
        if output_height > CONTENT_H_MM:
            scale = CONTENT_H_MM / image_height
            output_height = CONTENT_H_MM
            output_width = image_width * scale

        x = MARGIN_MM + (CONTENT_W_MM - output_width) / 2
        self.image(
            str(image_path),
            x=x,
            y=HEADER_H_MM + 5,
            w=output_width,
            h=output_height,
        )


def slice_full_page(full_png: Path, temp_dir: Path) -> List[Path]:
    strips = []
    with Image.open(full_png) as source:
        image = source.convert("RGB")
        if image.width != CAPTURE_WIDTH:
            resized_height = round(CAPTURE_WIDTH / image.width * image.height)
            resized = image.resize(
                (CAPTURE_WIDTH, resized_height),
                Image.Resampling.LANCZOS,
            )
            image.close()
            image = resized

        for index, top in enumerate(range(0, image.height, CONTENT_H_PX)):
            strip = image.crop(
                (0, top, image.width, min(top + CONTENT_H_PX, image.height))
            )
            if strip.height < CONTENT_H_PX:
                padded = Image.new("RGB", (image.width, CONTENT_H_PX), "white")
                padded.paste(strip, (0, 0))
                strip.close()
                strip = padded

            strip_path = temp_dir / f"strip_{index:04d}.jpg"
            strip.save(strip_path, "JPEG", quality=JPEG_QUALITY, optimize=True)
            strips.append(strip_path)
            strip.close()
        image.close()
    return strips


async def prepare_article_capture(page) -> None:
    await page.add_style_tag(
        content="""
            article.node--article-content .block-ad-entity,
            article.node--article-content .programtic-ads,
            article.node--article-content [id^="browsi_adv"],
            article.node--article-content .block-title,
            article.node--article-content .advertisement__container,
            article.node--article-content iframe[title="3rd party ad content"],
            article.node--article-content section[data-title="Related Topics"],
            article.node--article-content section[data-title="Also worth reading"],
            article.node--article-content section[data-title="Outbrain Block"],
            article.node--article-content section[data-title="Text to speech"],
            article.node--article-content section[data-title="Mediacorp Fast Button"],
            article.node--article-content .referenced-card,
            article.node--article-content .in-article-games,
            article.node--article-content .new-feature-wizard,
            article.node--article-content .google-preferred__button-wrapper,
            article.node--article-content .google-preferred__tooltip-wrapper,
            article.node--article-content
                section[data-title="Content share and bookmark"] .js-popup-content,
            article.node--article-content .article__read-full-story-wrapper,
            article.node--article-content .fast-button__wrapper {
                display: none !important;
            }
        """
    )


async def wait_for_article_images(page) -> Tuple[int, int]:
    image_counts = await page.evaluate(
        """async ({ selector, timeoutMs }) => {
            const getImages = () => {
                const article = document.querySelector(selector);
                return Array.from(article ? article.querySelectorAll("img") : [])
                    .filter(image => image.getClientRects().length > 0);
            };
            const deadline = Date.now() + timeoutMs;
            let previousCount = -1;
            let stableRounds = 0;
            let images = [];

            while (Date.now() < deadline) {
                images = getImages();
                images.forEach(image => {
                    if (image.loading === "lazy") image.loading = "eager";
                });
                const pending = images.some(image => !image.complete);
                stableRounds = !pending && images.length === previousCount
                    ? stableRounds + 1
                    : 0;
                previousCount = images.length;
                if (stableRounds >= 3) break;
                await new Promise(resolve => setTimeout(resolve, 200));
            }

            images = getImages();
            let loaded = 0;
            let incomplete = 0;
            for (const image of images) {
                if (image.complete && image.naturalWidth > 0) {
                    try {
                        await image.decode();
                    } catch (_) {
                        // Loaded images remain usable if decode() rejects.
                    }
                    loaded++;
                } else {
                    incomplete++;
                }
            }
            return { total: images.length, loaded, incomplete };
        }""",
        {"selector": ARTICLE_SELECTOR, "timeoutMs": IMAGE_LOAD_TIMEOUT_MS},
    )
    if image_counts["incomplete"]:
        print(
            "      Image wait ended with "
            f"{image_counts['incomplete']}/{image_counts['total']} "
            "article image(s) unavailable."
        )
    else:
        print(
            f"      Article images ready: "
            f"{image_counts['loaded']}/{image_counts['total']}."
        )
    return image_counts["loaded"], image_counts["incomplete"]


async def capture_one_article(metadata: dict) -> Tuple[bool, str]:
    url = str(metadata.get("url") or "").strip()
    if not url:
        return False, "Article URL is required."

    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    pdf_path = OUTPUT_ROOT / f"{uuid.uuid4().hex}.pdf"
    temp_dir = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
    temp_dir.mkdir(parents=True, exist_ok=False)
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

            async def block_media(route):
                if route.request.resource_type == "media":
                    await route.abort()
                else:
                    await route.continue_()

            await page.route("**/*", block_media)
            print(f"      Navigating to {url[:100]}...")
            response = await page.goto(
                url,
                wait_until="domcontentloaded",
                timeout=60000,
            )
            if response and response.status >= 400:
                raise RuntimeError(f"HTTP {response.status}")

            await page.locator(ARTICLE_SELECTOR).wait_for(
                state="visible",
                timeout=30000,
            )
            await page.locator(ARTICLE_TITLE_SELECTOR).wait_for(
                state="visible",
                timeout=30000,
            )
            await page.wait_for_function(
                """({ articleSelector, titleSelector, textSelector }) => {
                    const article = document.querySelector(articleSelector);
                    const title = document.querySelector(titleSelector);
                    const text = Array.from(
                        document.querySelectorAll(textSelector)
                    ).map(element => element.innerText).join(" ").trim();
                    return article && title && title.innerText.trim()
                        && text.length > 300;
                }""",
                arg={
                    "articleSelector": ARTICLE_SELECTOR,
                    "titleSelector": ARTICLE_TITLE_SELECTOR,
                    "textSelector": ARTICLE_TEXT_SELECTOR,
                },
                timeout=30000,
            )

            try:
                await page.wait_for_load_state(
                    "networkidle",
                    timeout=NETWORK_IDLE_TIMEOUT_MS,
                )
            except PlaywrightTimeoutError:
                print(
                    "      Network did not become idle in time; "
                    "continuing after article content was confirmed."
                )

            try:
                await page.wait_for_function(
                    "document.fonts.status === 'loaded'",
                    timeout=10000,
                )
            except PlaywrightTimeoutError:
                print("      Font loading timed out; continuing with available fonts.")

            await prepare_article_capture(page)
            title = (await page.locator(ARTICLE_TITLE_SELECTOR).inner_text()).strip()
            raw_date = metadata.get("date")
            if not raw_date:
                raw_date = await page.locator(ARTICLE_DATE_SELECTOR).get_attribute(
                    "content"
                )
            date = format_date_for_pdf(raw_date)

            await page.wait_for_timeout(PAGE_SETTLE_DELAY_MS)
            await wait_for_article_images(page)
            await page.wait_for_timeout(500)

            await page.evaluate("window.scrollTo(0, 0)")
            article_bounds = await page.locator(ARTICLE_SELECTOR).bounding_box()
            if article_bounds is None:
                raise RuntimeError("Article container is not visible.")
            scroll_y = await page.evaluate("window.scrollY")

            full_page_path = temp_dir / "full_page.png"
            await page.screenshot(
                path=str(full_page_path),
                full_page=True,
                animations="disabled",
            )

            screenshot_path = temp_dir / "article.png"
            left = max(0, round(article_bounds["x"]))
            top = max(0, round(article_bounds["y"] + scroll_y))
            right = round(article_bounds["x"] + article_bounds["width"])
            bottom = round(
                article_bounds["y"] + scroll_y + article_bounds["height"]
            )
            with Image.open(full_page_path) as full_page:
                right = min(right, full_page.width)
                bottom = min(bottom, full_page.height)
                if right <= left or bottom - top < 50:
                    raise RuntimeError(
                        "Article screenshot bounds are invalid: "
                        f"{(left, top, right, bottom)}"
                    )
                full_page.crop((left, top, right, bottom)).save(screenshot_path)

            with Image.open(screenshot_path) as screenshot:
                if screenshot.height < 50:
                    raise RuntimeError(
                        f"Article screenshot too short ({screenshot.height}px)"
                    )

            strips = slice_full_page(screenshot_path, temp_dir)
            if not strips:
                raise RuntimeError("No screenshot slices were generated.")

            pdf = PDFReport(title, date, url)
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
        try:
            if browser is not None:
                await browser.close()
        finally:
            for temp_file in temp_dir.glob("*"):
                temp_file.unlink(missing_ok=True)
            temp_dir.rmdir()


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

    total = len(queued_records)
    succeeded = 0
    for url, title, date in queued_records:
        metadata = {
            "url": url,
            "title": title,
            "date": date,
            "publication": "Channel NewsAsia",
        }
        succeeded += await process_url(metadata)

    print(f"Completed: {succeeded}/{total} article(s).")
    print(f"PDF output: {OUTPUT_ROOT}")


if __name__ == "__main__":
    asyncio.run(main())