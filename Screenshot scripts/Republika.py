#!/usr/bin/env python3
"""Republika article screenshots and PDF generation."""

import asyncio
import shutil
import sqlite3
import tempfile
import uuid
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Tuple

from openpyxl import load_workbook
from PIL import Image
from playwright.async_api import TimeoutError as PlaywrightTimeoutError
from playwright.async_api import async_playwright

from Liputan6 import (
    PDFReport as BasePDFReport,
    format_date_for_pdf,
    slice_full_page,
)


BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "Republika_Links.xlsx"
OUTPUT_ROOT = BASE_DIR / "screenshots_Republika"
DB_PATH = BASE_DIR / "Republika_screenshot_tracker.db"

MAX_RETRIES = 3
CAPTURE_WIDTH = 1280
VIEWPORT_HEIGHT = 900
PAGE_SETTLE_DELAY_MS = 2000

ARTICLE_CAPTURE_SELECTOR = "#detail .main-content__left"
ARTICLE_TITLE_SELECTOR = "#detail .max-card__title h1"
ARTICLE_BODY_SELECTOR = "#detail .article-content article"
ARTICLE_DATE_SELECTOR = "meta[property='article:published_time']"


class PDFReport(BasePDFReport):
    def __init__(self, title: str, date_published: str, source_url: str):
        super().__init__(title, date_published, source_url)
        self.publication = "Republika"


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
                        body.querySelectorAll("p").length > 0 &&
                        body.innerText.trim().length > 30;
                }""",
                arg=ARTICLE_BODY_SELECTOR,
                timeout=45000,
            )

            title = (await title_locator.inner_text()).strip()
            if not title:
                raise RuntimeError("Article headline did not render.")

            raw_date = metadata.get("date")
            if not raw_date:
                raw_date = await page.locator(
                    ARTICLE_DATE_SELECTOR
                ).get_attribute("content")
            date_published = format_date_for_pdf(raw_date)

            await article.evaluate(
                """async element => {
                    element.querySelectorAll(
                        ".share, [id^='div-gpt-ad-'], .recreative, " +
                        ".picked-article, .wrapper-media, #next-article, " +
                        "#scroll-trigger, #loading, .footnote-wrap, " +
                        ".artikel-content, .ads, .wa-channel, .tag, " +
                        ".container-lit-terkait, .gliaplayer-container, " +
                        "#iframe-polling_widget, script"
                    ).forEach(item => item.remove());
                    element.querySelectorAll(
                        ".article-content article > div[style*='text-align:center']"
                    ).forEach(item => item.remove());

                    const images = Array.from(element.querySelectorAll("img"));
                    images.forEach(image => {
                        image.loading = "eager";
                        const original = image.getAttribute("data-original");
                        if (original) {
                            image.src = original;
                        }
                    });
                    await Promise.all(
                        images.map(image =>
                            image.decode().catch(() => undefined)
                        )
                    );
                }"""
            )

            try:
                await page.wait_for_load_state("networkidle", timeout=15000)
            except PlaywrightTimeoutError:
                print("      Network idle timed out; using the loaded article.")

            await page.wait_for_timeout(PAGE_SETTLE_DELAY_MS)
            await page.evaluate("window.scrollTo(0, 0)")
            full_page_path = temp_dir / "full_page.png"
            await page.screenshot(
                path=str(full_page_path),
                full_page=True,
                animations="disabled",
                timeout=60000,
            )
            article_bounds = await article.evaluate(
                """element => {
                    if (!element) {
                        throw new Error("Article capture bounds are missing.");
                    }
                    const rect = element.getBoundingClientRect();
                    return {
                        x: rect.left + window.scrollX,
                        y: rect.top + window.scrollY,
                        width: rect.width,
                        height: rect.height
                    };
                }"""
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
                "publication": "Republika",
            }
        )

    print(f"Completed: {succeeded}/{len(queued_records)} article(s).")
    print(f"PDF output: {OUTPUT_ROOT}")


if __name__ == "__main__":
    asyncio.run(main())
