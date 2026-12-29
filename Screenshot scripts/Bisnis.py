7

"""
Bisnis.com Screenshot to PDF
- Full-page screenshot → A4 PDF
- Waits for article hydration (<h1 class="detailsTitleCaption">)
- Uses Playwright and permits manual Cloudflare verification
- SQLite tracking + resume support
- Final Excel report with PDF filenames
"""

import asyncio
import random
import sqlite3
import uuid
import glob
import shutil
import signal
import sys
import re
from pathlib import Path
from datetime import datetime
from typing import List, Tuple, Optional
from io import BytesIO
from urllib.parse import urlparse

from PIL import Image
from playwright.async_api import (
    TimeoutError as PlaywrightTimeoutError,
    async_playwright,
    Browser,
    Playwright,
)
from fpdf import FPDF
from openpyxl import load_workbook, Workbook

# Optional stealth
try:
    from playwright_stealth import stealth_async
    STEALTH_AVAILABLE = True
except ImportError:
    STEALTH_AVAILABLE = False

# =============================================================================
# CONFIGURATION
# =============================================================================
BASE_DIR        = Path(__file__).parent
EXCEL_PATH      = BASE_DIR / "Bisnis_screenshot_CX_TITLES.xlsx"   # CHANGE TO YOUR EXCEL
OUTPUT_ROOT     = BASE_DIR / "screenshots_Bisnis"
DB_PATH         = BASE_DIR / "Bisnis_screenshot_tracker.db"

MAX_CONCURRENT   = 2
MAX_RETRIES      = 3
CAPTURE_WIDTH    = 1280
NAV_TIMEOUT_MS   = 45000
SELECTOR_TIMEOUT_MS = 30000
MANUAL_CHALLENGE_TIMEOUT_MS = 120000
PER_URL_HARD_TIMEOUT_S = 240
STAGGER_MAX_S    = 1.5

# ── Headless mode: False is more reliable for Cloudflare ──
HEADLESS = False

# ── Scroll / image load settings ──
SCROLL_MAX_DURATION_MS   = 5000
SCROLL_HEIGHT_MULTIPLIER = 2.5
SCROLL_STABLE_ROUNDS     = 3
IMAGE_LOAD_WAIT_MS       = 8000

# ── Allowed domains ──
ALLOWED_DOMAINS = {"bisnis.com", "www.bisnis.com", "foto.bisnis.com", "search.bisnis.com"}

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

# ── Blocked ad domains ──
BLOCKED_DOMAIN_FRAGMENTS = [
    "doubleclick.net", "googlesyndication.com",
    "adsystem.com",
    "taboola.com", "outbrain.com", "facebook.net", "connect.facebook.net",
    "hotjar.com", "criteo.com", "adnxs.com", "pubmatic.com", "rubiconproject.com",
    "moatads.com", "scorecardresearch.com", "quantserve.com", "chartbeat.com",
    "amazon-adsystem.com", "adform.net", "onetrust.com", "cookielaw.org",
    "casalemedia.com", "indexexchange.com", "openx.net", "contextweb.com",
    "sonobi.com", "gumgum.com", "rhythmone.com", "teads.tv", "yieldmo.com",
    "gpt", "googletag", "pubads", "securepubads", "googleadservices",
]

# ── Ad placeholder selectors (Bisnis-specific) ──
AD_PLACEHOLDER_SELECTORS = [
    'div[class^="mg-gpt-container-"]',
    'div[id^="div-gpt-ad-"]',
    'iframe[id^="google_ads_iframe_"]',
    'div[id^="div-gpt-ad"]', 'div[id*="google_ads"]', 'iframe[id*="google_ads"]',
    'ins.adsbygoogle', 'div[class*="adslot"]', 'div[class*="ad-slot"]',
    'div[class*="ad-unit"]', 'div[class*="ad-container"]', 'div[class*="ad-wrapper"]',
    'div[class*="advertisement"]', 'div[class*="banner-ad"]', 'div[data-ad-slot]',
    'div[data-ad-unit]', '[id*="taboola"]', '[id*="outbrain"]',
    '[class*="sticky-ad"]', '[class*="dfp-ad"]', '[class*="mrec"]',
    'div[class*="native-ad"]', 'div[id*="ad-slot"]', 'div[id*="adSlot"]',
]

# ── Language preference; Chromium supplies request-specific headers ──
EXTRA_HEADERS = {
    "Accept-Language": "en-US,en;q=0.9,id;q=0.8",
}

ARTICLE_CONTAINER_SELECTOR = (
    "h1.detailsTitleCaption, h1.detail-title, .detailsTitle, article, .article-content"
)

# =============================================================================
# URL HELPERS
# =============================================================================
def is_valid_bisnis_url(url: str) -> bool:
    try:
        parsed = urlparse(url)
        if parsed.scheme not in ('http', 'https'):
            return False
        return parsed.netloc.lower() in ALLOWED_DOMAINS
    except Exception:
        return False

def is_home_page(url: str) -> bool:
    try:
        parsed = urlparse(url)
        path = parsed.path or ""
        return path in ('', '/')
    except Exception:
        return False

def build_updated_bisnis_url(url: str) -> Optional[str]:
    parsed = urlparse(url)
    if (parsed.hostname or "").lower() != "kabar24.bisnis.com":
        return None
    return parsed._replace(
        netloc="foto.bisnis.com",
        query="",
        fragment="",
    ).geturl()

async def is_bisnis_404(page, response) -> bool:
    if response and response.status == 404:
        return True
    error_heading = page.locator("div.error-container h1")
    return (
        await error_heading.count() > 0
        and (await error_heading.inner_text()).strip().casefold() == "error 404"
    )

# =============================================================================
# CLEAN DATE (for Excel dates)
# =============================================================================
def clean_date(value):
    if not value:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    s = str(value).strip()
    if re.match(r'^\d{4}-\d{2}-\d{2}$', s):
        return s
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s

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

SHUTDOWN_REQUESTED = False

def handle_sigint(signum, frame):
    global SHUTDOWN_REQUESTED
    if SHUTDOWN_REQUESTED:
        print("\n⚠️  Force quitting...")
        sys.exit(1)
    SHUTDOWN_REQUESTED = True
    print("\n⚠️  Interrupted! Finishing in-flight pages, then shutting down cleanly "
          "(press Ctrl+C again to force quit)...")

signal.signal(signal.SIGINT, handle_sigint)

# =============================================================================
# TEXT SANITIZER & DATE FORMATTER (for PDF header)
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
        'span[onclick*="closeBreakingNews"]',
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
# AD PLACEHOLDER STRIPPER + OBSERVER
# =============================================================================
async def strip_ad_placeholders(page):
    try:
        await page.evaluate(
            """
            (selectors) => {
                selectors.forEach(sel => {
                    document.querySelectorAll(sel).forEach(el => el.remove());
                });
            }
            """,
            AD_PLACEHOLDER_SELECTORS,
        )
    except Exception:
        pass

async def setup_ad_observer(page):
    try:
        await page.evaluate(
            """
            (selectors) => {
                const observer = new MutationObserver(() => {
                    selectors.forEach(sel => {
                        document.querySelectorAll(sel).forEach(el => el.remove());
                    });
                });
                observer.observe(document.body, { childList: true, subtree: true });
            }
            """,
            AD_PLACEHOLDER_SELECTORS,
        )
    except Exception:
        pass

# =============================================================================
# PDF CLASS
# =============================================================================
class PDFReport(FPDF):
    def __init__(self, title, date_published, source_url, updated_url=None):
        super().__init__()
        self.title_text   = title
        self.publication  = "Bisnis.com"
        self.date         = date_published
        self.url          = (
            f"{source_url} (Updated Link: {updated_url})"
            if updated_url else source_url
        )
        self.url_target   = updated_url or source_url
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
        self.multi_cell(text_width, 4, sanitize(self.url), link=self.url_target)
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
        self.cell(0, 0, "www.verityintel.com", align="L", ln=0)
        self.cell(0, 0, "  2025 Verity Intelligence. All rights reserved. Terms of Use | Privacy Policy", align="R", ln=0)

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
# BROWSER MANAGER (uses rebrowser-playwright automatically)
# =============================================================================
class BrowserManager:
    def __init__(self):
        self._playwright: Optional[Playwright] = None
        self._browser: Optional[Browser] = None
        self._lock = asyncio.Lock()

    async def start(self):
        self._playwright = await async_playwright().start()
        self._browser = await self._launch()

    async def _launch(self) -> Browser:
        return await self._playwright.chromium.launch(
            headless=HEADLESS,
            args=[
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--no-sandbox",

            ],
        )

    async def get_browser(self) -> Browser:
        if self._browser and self._browser.is_connected():
            return self._browser
        async with self._lock:
            if self._browser and self._browser.is_connected():
                return self._browser
            print("   ♻️  Shared browser process died - relaunching...")
            try:
                if self._browser:
                    await self._browser.close()
            except Exception:
                pass
            self._browser = await self._launch()
            return self._browser

    async def new_context(self):
        browser = await self.get_browser()
        return await browser.new_context(
            viewport={"width": CAPTURE_WIDTH, "height": 900},
            locale="en-US",
            timezone_id="Asia/Jakarta",
            extra_http_headers=EXTRA_HEADERS,
            java_script_enabled=True,
        )

    async def close(self):
        try:
            if self._browser:
                await self._browser.close()
        except Exception:
            pass
        try:
            if self._playwright:
                await self._playwright.stop()
        except Exception:
            pass

def _looks_like_crash(err: Exception) -> bool:
    msg = str(err).lower()
    return any(s in msg for s in (
        "page crashed", "target closed", "browser has been closed",
        "connection closed", "target page, context or browser has been closed",
    ))

async def _route_blocker(route):
    req = route.request
    url = req.url.lower()
    if req.resource_type == "media":
        await route.abort()
        return
    if any(frag in url for frag in BLOCKED_DOMAIN_FRAGMENTS):
        await route.abort()
        return
    await route.continue_()

def is_cloudflare_challenge(response) -> bool:
    return (
        response is not None
        and response.status == 403
        and response.headers.get("cf-mitigated", "").casefold() == "challenge"
    )

async def wait_for_manual_verification(page) -> None:
    print(
        "      Cloudflare verification required. Complete it in the browser "
        f"window within {MANUAL_CHALLENGE_TIMEOUT_MS // 1000} seconds."
    )
    try:
        await page.wait_for_selector(
            ARTICLE_CONTAINER_SELECTOR,
            state="visible",
            timeout=MANUAL_CHALLENGE_TIMEOUT_MS,
        )
    except PlaywrightTimeoutError as error:
        raise RuntimeError(
            "HTTP 403: Cloudflare verification was not completed; "
            "the article did not load."
        ) from error

# =============================================================================
# CORE CAPTURE FUNCTION
# =============================================================================
async def _capture_inner(metadata: dict, browser_manager: BrowserManager) -> Tuple[bool, str, str]:
    url   = metadata["url"]
    title = metadata.get("title") or "Bisnis Article"
    date  = format_date_for_pdf(metadata.get("date", ""))
    metadata.pop("new_link", None)
    metadata.pop("status_override", None)

    pdf_filename = f"{uuid.uuid4().hex}.pdf"
    pdf_path     = OUTPUT_ROOT / pdf_filename
    temp_dir     = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
    temp_dir.mkdir(exist_ok=True)

    await asyncio.sleep(random.uniform(0, STAGGER_MAX_S))

    context = None
    try:
        context = await browser_manager.new_context()
        page = await context.new_page()
        await page.route("**/*", _route_blocker)

        if STEALTH_AVAILABLE:
            await stealth_async(page)

        print(f"      Navigating to {url[:80]}...")
        response = await page.goto(url, wait_until="networkidle", timeout=NAV_TIMEOUT_MS)
        updated_url = None
        if await is_bisnis_404(page, response):
            updated_url = build_updated_bisnis_url(url)
            if updated_url is None:
                raise Exception(f"HTTP 404: no Bisnis fallback URL for {url}")
            metadata["new_link"] = updated_url
            print(f"      ⚠️  Got 404 – retrying with {updated_url}")
            response = await page.goto(
                updated_url, wait_until="networkidle", timeout=NAV_TIMEOUT_MS
            )
            if await is_bisnis_404(page, response):
                metadata["status_override"] = 0
                raise Exception(
                    f"HTTP 404 for both original and updated URLs: {url} | {updated_url}"
                )
        if response and response.status >= 400:
            if is_cloudflare_challenge(response):
                await wait_for_manual_verification(page)
            elif response.status == 403:
                raise Exception("HTTP 403: access denied without a Cloudflare challenge")
            else:
                raise Exception(f"HTTP {response.status}")

        # ── Wait for the article to hydrate ──
        print("      Waiting for article container (hydration)...")
        try:
            await page.wait_for_selector(
                ARTICLE_CONTAINER_SELECTOR,
                timeout=SELECTOR_TIMEOUT_MS,
            )
            print("      ✅ Article container found.")
        except Exception:
            print("      ⚠️  Container not found – waiting for body text...")
            await page.wait_for_function(
                "document.body && document.body.innerText && document.body.innerText.length > 1000",
                timeout=SELECTOR_TIMEOUT_MS,
            )
        await asyncio.sleep(2)  # extra buffer

        # ── Remove ads and set observer ──
        await strip_ad_placeholders(page)
        await setup_ad_observer(page)

        # ── Scroll to load lazy content ──
        print("      Scrolling to load content (time‑boxed)...")
        scroll_result = await page.evaluate(
            """
            async ({ maxDurationMs, heightMultiplier, stableRounds }) => {
                const startHeight = Math.max(document.body.scrollHeight, 500);
                const cap = startHeight * heightMultiplier;
                const distance = 500;
                const delay = 100;
                const start = Date.now();
                let lastHeight = document.body.scrollHeight;
                let stableCount = 0;
                let reason = 'timeout';

                while (Date.now() - start < maxDurationMs) {
                    window.scrollBy(0, distance);
                    await new Promise(r => setTimeout(r, delay));

                    const currentHeight = document.body.scrollHeight;
                    const atBottom = (window.scrollY + window.innerHeight) >= (currentHeight - 100);

                    if (currentHeight >= cap) {
                        reason = 'cap';
                        break;
                    }

                    if (atBottom) {
                        if (currentHeight === lastHeight) {
                            stableCount += 1;
                            if (stableCount >= stableRounds) {
                                reason = 'stable';
                                break;
                            }
                        } else {
                            stableCount = 0;
                        }
                        lastHeight = currentHeight;
                    }
                }

                window.scrollTo(0, 0);
                return { reason, startHeight };
            }
            """,
            {
                "maxDurationMs": SCROLL_MAX_DURATION_MS,
                "heightMultiplier": SCROLL_HEIGHT_MULTIPLIER,
                "stableRounds": SCROLL_STABLE_ROUNDS,
            },
        )

        start_height  = scroll_result["startHeight"]
        scroll_reason = scroll_result["reason"]

        await strip_ad_placeholders(page)

        # ── Wait for images ──
        print("      Waiting for images to load...")
        try:
            await page.evaluate(
                """
                async (maxWaitMs) => {
                    const start = Date.now();
                    while (Date.now() - start < maxWaitMs) {
                        const imgs = Array.from(document.querySelectorAll('img'));
                        const pending = imgs.filter(img => !img.complete || img.naturalWidth === 0);
                        if (pending.length === 0) break;
                        await new Promise(r => setTimeout(r, 200));
                    }
                }
                """,
                IMAGE_LOAD_WAIT_MS,
            )
        except Exception:
            pass

        await kill_popups_and_stickies(page)

        # ── Extract the title for the PDF header ──
        # (We already have 'title' from metadata, but we can also extract fresh)
        # We'll use the one from metadata (which comes from the input Excel).
        # If you want to extract from page, you can call a function here.

        # ── Freeze page height ──
        final_height = await page.evaluate(
            """
            ({ startHeight, heightMultiplier }) => {
                const cap = startHeight * heightMultiplier;
                const finalHeight = Math.min(document.body.scrollHeight, cap);
                document.documentElement.style.height = finalHeight + 'px';
                document.body.style.height = finalHeight + 'px';
                document.documentElement.style.overflow = 'hidden';
                document.body.style.overflow = 'hidden';
                window.scrollTo(0, 0);
                return finalHeight;
            }
            """,
            {"startHeight": start_height, "heightMultiplier": SCROLL_HEIGHT_MULTIPLIER},
        )
        await page.wait_for_timeout(300)

        ratio = final_height / start_height if start_height else 0
        if scroll_reason == "stable":
            print(f"      ✅ Scroll reached natural end at ~{int(final_height)}px ({ratio:.1f}x initial)")
        else:
            print(f"      ⚠️  Scroll stopped with status '{scroll_reason}' at ~{int(final_height)}px – flagging for review")

        full_png = temp_dir / "full_page.png"
        print("      Taking screenshot...")
        await page.screenshot(path=str(full_png), full_page=True, animations="disabled")
        await context.close()
        context = None

        with Image.open(full_png) as img:
            full_h = img.height
            if full_h < 500:
                raise Exception(f"Screenshot too short ({full_h}px)")
            print(f"      Screenshot height: {full_h}px")

        strips = slice_full_page(full_png, temp_dir)
        if not strips:
            raise Exception("No strips generated")

        pdf = PDFReport(title, date, url, updated_url)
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

        print(f"      ✅ PDF: {pdf_filename} ({len(strips)} pages) - {len(pdf_bytes) / 1024:.1f} KB")
        return True, str(pdf_path), scroll_reason

    except Exception as e:
        print(f"      ❌ Capture error: {type(e).__name__}: {e}")
        if _looks_like_crash(e):
            print("      💥 Shared browser crashed – will relaunch on next attempt.")
        for f in temp_dir.glob("*"):
            f.unlink(missing_ok=True)
        try:
            temp_dir.rmdir()
        except Exception:
            pass
        return False, str(e), ""
    finally:
        if context:
            try:
                await context.close()
            except Exception:
                pass

async def capture_one_article(metadata: dict, browser_manager: BrowserManager) -> Tuple[bool, str, str]:
    try:
        return await asyncio.wait_for(
            _capture_inner(metadata, browser_manager),
            timeout=PER_URL_HARD_TIMEOUT_S,
        )
    except asyncio.TimeoutError:
        print(f"      ⏱️  Hard timeout ({PER_URL_HARD_TIMEOUT_S}s) exceeded – abandoning this attempt.")
        return False, f"Hard timeout after {PER_URL_HARD_TIMEOUT_S}s", ""

# =============================================================================
# DATABASE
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
            scroll_status TEXT,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    try:
        conn.execute("ALTER TABLE urls ADD COLUMN scroll_status TEXT")
    except sqlite3.OperationalError:
        pass
    conn.commit()
    conn.close()

def db_populate_sync(records: List[dict]):
    conn = sqlite3.connect(str(DB_PATH))
    inserted = 0
    for r in records:
        cur = conn.execute(
            "INSERT OR IGNORE INTO urls (url, title, publication, date, status) VALUES (?, ?, ?, ?, 'pending')",
            (r["url"], r.get("title", ""), "Bisnis.com", r.get("date", ""))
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

def db_mark_done_sync(url: str, pdf_path: str, scroll_status: str = ""):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "UPDATE urls SET status='done', pdf_path=?, scroll_status=?, updated_at=CURRENT_TIMESTAMP WHERE url=?",
        (pdf_path, scroll_status, url)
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

def db_mark_pending_sync(url: str):
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute(
        "UPDATE urls SET status='pending' WHERE url=? AND status='processing'", (url,)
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
# INPUT LOADER (Excel/CSV)
# =============================================================================
def load_input(path: Path) -> List[dict]:
    # Try CSV first
    if path.suffix.lower() == ".csv":
        import csv
        records = []
        try:
            with open(path, 'r', newline='', encoding='utf-8-sig') as f:
                reader = csv.reader(f)
                headers = next(reader)
                hdr_map = {h.lower(): idx for idx, h in enumerate(headers)}
                url_col = next((hdr_map[k] for k in ["url", "links", "link"] if k in hdr_map), None)
                title_col = next((hdr_map[k] for k in ["title", "headline"] if k in hdr_map), None)
                date_col = next((hdr_map[k] for k in ["date_published", "date"] if k in hdr_map), None)
                for row in reader:
                    url = row[url_col].strip() if url_col is not None and len(row) > url_col else ""
                    if not url.startswith("http"):
                        continue
                    title = row[title_col].strip() if title_col is not None and len(row) > title_col else ""
                    if not title:
                        continue
                    date_val = row[date_col].strip() if date_col is not None and len(row) > date_col else ""
                    date_clean = clean_date(date_val)
                    records.append({"url": url, "title": title, "date": date_clean})
            return records
        except Exception as e:
            print(f"⚠️  CSV read error: {e}, falling back to Excel...")

    # Excel loader
    wb = load_workbook(str(path), read_only=True)
    ws = wb.active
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
    for row in ws.iter_rows(min_row=2):
        url_val = row[url_col - 1].value
        url = str(url_val).strip() if url_val else ""
        if not url.startswith("http"):
            continue
        title = str(row[title_col - 1].value).strip() if row[title_col - 1].value else ""
        if not title:
            continue
        date_val = ""
        if date_col:
            raw = row[date_col - 1].value
            date_val = clean_date(raw) if raw else ""
        records.append({"url": url, "title": title, "date": date_val})

    wb.close()
    print(f"📥 Loaded {len(records)} rows from Excel.")
    return records

# =============================================================================
# PROCESS ONE URL
# =============================================================================
async def process_url(metadata: dict, browser_manager: BrowserManager) -> bool:
    url = metadata["url"]
    db_mark_processing_sync(url)
    last_error = "unknown error"
    for attempt in range(1, MAX_RETRIES + 1):
        if SHUTDOWN_REQUESTED:
            db_mark_pending_sync(url)
            print(f"   ⏭️  Shutdown in progress - leaving {url[:60]} as pending.")
            return False
        print(f"   [Attempt {attempt}/{MAX_RETRIES}] {url[:80]}")
        success, result, scroll_status = await capture_one_article(metadata, browser_manager)
        if success:
            db_mark_done_sync(url, result, scroll_status)
            return True
        last_error = str(result)
        print(f"   ❌ Failed: {last_error[:120]}")
        if attempt < MAX_RETRIES and not SHUTDOWN_REQUESTED:
            await asyncio.sleep(5)
    db_mark_failed_sync(url, last_error)
    return False

# =============================================================================
# REPORT GENERATOR
# =============================================================================
def generate_report_excel():
    conn = sqlite3.connect(str(DB_PATH))
    cur = conn.execute("""
        SELECT url, title, publication, date, pdf_path, scroll_status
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
    headers = ["URL", "Publication", "Title", "Date Published", "PDF Filename", "Scroll Status"]
    ws.append(headers)

    flagged_count = 0
    for row in rows:
        url, title, publication, date, pdf_path, scroll_status = row
        pdf_filename = Path(pdf_path).name if pdf_path else ""
        status_label = {
            "stable": "OK - reached natural end",
            "cap": "⚠ REVIEW - hit height cap",
            "timeout": "⚠ REVIEW - scroll timed out",
        }.get(scroll_status, scroll_status or "")
        if scroll_status in ("cap", "timeout"):
            flagged_count += 1
        ws.append([url, publication, title, date, pdf_filename, status_label])

    if flagged_count:
        print(f"⚠️  {flagged_count} PDF(s) flagged for review in the 'Scroll Status' column "
              f"(possible content truncation).")

    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[col_letter].width = adjusted_width

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_name = f"Bisnis_report_{timestamp}.xlsx"
    report_path = OUTPUT_ROOT / report_name
    wb.save(str(report_path))
    print(f"📊 Report saved: {report_path} (contains {len(rows)} successful rows)")

# =============================================================================
# MAIN
# =============================================================================
async def main():
    global SHUTDOWN_REQUESTED
    reset = "--reset" in sys.argv

    print("=" * 60)
    print("BISNIS.COM SCREENSHOT TO PDF")
    print(f"  Headless: {HEADLESS} (False recommended for Cloudflare)")
    print("=" * 60)

    OUTPUT_ROOT.mkdir(exist_ok=True)
    db_init()
    cleanup_temp_files()

    stuck, failed_reset = db_reset_stuck_sync()
    if stuck:
        print(f"♻️  Reset {stuck} stuck 'processing' URL(s) to 'pending'.")
    if failed_reset:
        print(f"♻️  Reset {failed_reset} previously failed URL(s) to 'pending'.")

    if not EXCEL_PATH.exists():
        print(f"❌ Input file not found: {EXCEL_PATH}")
        return

    records = load_input(EXCEL_PATH)

    inserted = db_populate_sync(records)
    if inserted:
        print(f"📥 {inserted} new URL(s) inserted.")

    pending = db_load_pending_sync()
    print(f"📊 Pending URLs: {len(pending)}")
    if not pending:
        print("✅ All articles already processed.")
        generate_report_excel()
        return

    browser_manager = BrowserManager()
    await browser_manager.start()

    semaphore = asyncio.Semaphore(MAX_CONCURRENT)

    async def bounded(meta):
        async with semaphore:
            if SHUTDOWN_REQUESTED:
                db_mark_pending_sync(meta["url"])
                return False
            return await process_url(meta, browser_manager)

    try:
        results = await asyncio.gather(*[bounded(m) for m in pending])
    finally:
        await browser_manager.close()

    total   = len(pending)
    success = sum(1 for r in results if r)

    cleanup_temp_files()
    print(f"\n{'='*50}")
    print(f"✅ Completed : {success}/{total}")
    print(f"❌ Failed    : {total - success}/{total}")
    if total - success:
        print("   Re-run the script to retry failed/pending URLs.")
    print(f"📁 Output    : {OUTPUT_ROOT}")
    generate_report_excel()

if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
    finally:
        cleanup_temp_files()
        print("✅ Cleanup done. Progress saved to DB - re-run to continue.")