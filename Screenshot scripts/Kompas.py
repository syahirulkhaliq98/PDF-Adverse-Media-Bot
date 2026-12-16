10 

import csv
import asyncio
import sqlite3
import uuid
import glob
import shutil
import signal
import sys
import random
import re
import os
from pathlib import Path
from datetime import datetime
from typing import List, Tuple, Optional
from io import BytesIO
import requests  # for fallback (install with pip install requests)

from PIL import Image
from playwright.async_api import async_playwright, Browser, Playwright
from fpdf import FPDF
from openpyxl import load_workbook, Workbook

# =============================================================================
# CONFIGURATION
# =============================================================================
BASE_DIR        = Path(__file__).parent
EXCEL_PATH      = BASE_DIR / "Kompas_screenshot_CX_FINAL.xlsx"
OUTPUT_ROOT     = BASE_DIR / "screenshots_Kompas"
DB_PATH         = BASE_DIR / "Kompas_screenshot_tracker.db"

MAX_CONCURRENT   = 2
MAX_RETRIES      = 3
CAPTURE_WIDTH    = 1280
NAV_TIMEOUT_MS   = 60000
SELECTOR_TIMEOUT_MS = 30000
PER_URL_HARD_TIMEOUT_S = 180
STAGGER_MAX_S    = 1.5
GOTO_RETRY_COUNT = 3
GOTO_RETRY_BASE_DELAY_MS = 2000

# ── Page load detection ──
LOAD_TIMEOUT_MS = 20000
POST_LOAD_DELAY_MS = 10000
READY_CHECK_RETRIES = 3
READY_CHECK_SELECTORS = [
    'article', '.story-body', '.article-body',
    '#main-content', '.content', '.post-content', '.entry-content'
]

# ── Infinite‑scroll handling ──
SCROLL_MAX_DURATION_MS   = 8000
SCROLL_HEIGHT_MULTIPLIER = 8
SCROLL_STABLE_ROUNDS     = 3
IMAGE_LOAD_WAIT_MS       = 12000

# ── Title font sizing ──
TITLE_CHAR_THRESHOLD = 90
TITLE_FONT_SIZE_DEFAULT = 11
TITLE_FONT_SIZE_LONG = 9

# ── Last page empty‑page removal ──
MIN_LAST_PAGE_CONTENT_RATIO = 0.10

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
    "doubleclick.net", "googlesyndication.com", "google-analytics.com",
    "googletagmanager.com", "googletagservices.com", "adsystem.com",
    "taboola.com", "outbrain.com", "facebook.net", "connect.facebook.net",
    "hotjar.com", "criteo.com", "adnxs.com", "pubmatic.com", "rubiconproject.com",
    "moatads.com", "scorecardresearch.com", "quantserve.com", "chartbeat.com",
    "amazon-adsystem.com", "adform.net", "onetrust.com", "cookielaw.org",
    "casalemedia.com", "indexexchange.com", "openx.net", "contextweb.com",
    "sonobi.com", "gumgum.com", "rhythmone.com", "teads.tv", "yieldmo.com",
    "gpt", "googletag", "pubads", "securepubads", "doubleclick", "googleadservices",
]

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
# TEXT SANITIZER & DATE FORMATTER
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

def clean_date(value):
    if not value:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    s = str(value).strip()
    if not s:
        return ""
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
# URL SANITISATION
# =============================================================================
def clean_url(url: str) -> str:
    """Remove invisible/control characters and normalise spaces."""
    if not url:
        return ""
    url = ''.join(ch for ch in url if ch.isprintable() or ch == ' ')
    url = url.strip()
    url = url.replace('\u200b', '').replace('\u200c', '').replace('\u200d', '').replace('\ufeff', '')
    return url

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
# AD PLACEHOLDER STRIPPER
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
    def __init__(self, title, date_published, source_url):
        super().__init__()
        self.title_text   = title
        self.publication  = "Kompas"
        self.date         = date_published
        self.url          = source_url
        if len(title) > TITLE_CHAR_THRESHOLD:
            self.title_font_size = TITLE_FONT_SIZE_LONG
        else:
            self.title_font_size = TITLE_FONT_SIZE_DEFAULT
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
        self.set_font("Helvetica", "", self.title_font_size)
        self.cell(text_width, 7, sanitize(self.title_text), 0, 1)
        self.set_font("Helvetica", "", 11)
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

    if len(strips) > 1:
        last = strips[-1]
        with Image.open(last) as last_img:
            gray = last_img.convert("L")
            pixels = gray.getdata()
            non_white = sum(1 for p in pixels if p < 240)
            total = len(pixels)
            ratio = non_white / total
            if ratio < MIN_LAST_PAGE_CONTENT_RATIO:
                last.unlink(missing_ok=True)
                strips.pop()
                print(f"      🗑️  Dropped last page (only {ratio*100:.1f}% non‑white pixels, threshold {MIN_LAST_PAGE_CONTENT_RATIO*100:.1f}%)")
            else:
                print(f"      ✅ Kept last page ({ratio*100:.1f}% non‑white pixels)")

    return strips

# =============================================================================
# BROWSER MANAGER (hardened with extra args)
# =============================================================================
class BrowserManager:
    def __init__(self):
        self._playwright: Optional[Playwright] = None
        self._browser: Optional[Browser] = None
        self._lock = asyncio.Lock()
        os.environ["NODE_OPTIONS"] = "--dns-result-order=ipv4first"

    async def start(self):
        self._playwright = await async_playwright().start()
        self._browser = await self._launch()

    async def _launch(self) -> Browser:
        return await self._playwright.chromium.launch(
            headless=True,
            args=[
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--disable-extensions",
                "--disable-background-networking",
                "--disable-background-timer-throttling",
                "--disable-renderer-backgrounding",
                "--disable-backgrounding-occluded-windows",
                "--mute-audio",
                "--metrics-recording-only",
                "--no-first-run",
                "--disable-http2",
                "--disable-features=IsolateOrigins,site-per-process",
                "--disable-site-isolation-trials",
                "--disable-web-security",
                "--disable-features=BlockInsecurePrivateNetworkRequests",
                "--disable-setuid-sandbox",
                "--disable-accelerated-2d-canvas",
                "--disable-accelerated-jpeg-decoding",
                "--disable-accelerated-mjpeg-decode",
                "--disable-accelerated-video-decode",
                "--disable-app-list-dismiss-on-blur",
                "--disable-breakpad",
                "--disable-crash-reporter",
                "--disable-domain-reliability",
                "--disable-features=AudioServiceOutOfProcess",
                "--disable-ipc-flooding-protection",
                "--disable-print-preview",
                "--disable-prompt-on-repost",
                "--disable-renderer-accessibility",
                "--disable-speech-api",
                "--disable-webgl",
                "--disable-webgl2",
                "--max_old_space_size=4096",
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
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36",
            ignore_https_errors=True,
            java_script_enabled=True,
            bypass_csp=True,
            locale="en-US",
            timezone_id="Asia/Jakarta",
            extra_http_headers={
                "Accept-Language": "en-US,en;q=0.9",
                "Accept-Encoding": "gzip, deflate, br",
                "Sec-Ch-Ua": '"Not_A Brand";v="114", "Chromium";v="114", "Google Chrome";v="114"',
                "Sec-Ch-Ua-Mobile": "?0",
                "Sec-Ch-Ua-Platform": '"Windows"',
                "Upgrade-Insecure-Requests": "1",
            }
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

# =============================================================================
# NAVIGATION WITH FALLBACK (requests)
# =============================================================================
async def _goto_with_retries(page, url):
    last_exception = None
    for attempt in range(1, GOTO_RETRY_COUNT + 1):
        try:
            return await page.goto(url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT_MS)
        except Exception as e:
            last_exception = e
            msg = str(e).lower()
            if attempt == GOTO_RETRY_COUNT:
                # ── Fallback: fetch with requests and set_content ──
                print(f"      ⚠️ Navigation failed after {GOTO_RETRY_COUNT} attempts. Fetching HTML with requests...")
                try:
                    headers = {
                        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36",
                        "Accept-Language": "en-US,en;q=0.9",
                        "Accept-Encoding": "gzip, deflate, br",
                        "Upgrade-Insecure-Requests": "1",
                    }
                    loop = asyncio.get_event_loop()
                    response = await loop.run_in_executor(None, requests.get, url, {"headers": headers, "timeout": 60, "verify": False})
                    if response.status_code != 200:
                        raise Exception(f"requests returned {response.status_code}")
                    html = response.text
                    await page.set_content(html, wait_until="domcontentloaded", timeout=30000)
                    return None  # success, no response object
                except Exception as e2:
                    raise Exception(f"Both page.goto and requests fallback failed: {e2}") from last_exception
            delay_ms = GOTO_RETRY_BASE_DELAY_MS * (2 ** (attempt - 1)) + random.randint(0, 500)
            if "err_connection_reset" in msg or "err_failed" in msg or "timeout" in msg:
                print(f"      ⚠️  Navigation attempt {attempt} failed with {msg[:50]}; retrying in {delay_ms/1000:.1f}s...")
                await page.wait_for_timeout(delay_ms)
            else:
                raise
    raise last_exception

# =============================================================================
# PAGE READY CHECK WITH RETRIES
# =============================================================================
async def wait_for_page_ready(page):
    for attempt in range(READY_CHECK_RETRIES):
        try:
            await page.wait_for_selector(
                ', '.join(READY_CHECK_SELECTORS),
                timeout=LOAD_TIMEOUT_MS
            )
            print("      ✅ Page content loaded (found container).")
            break
        except Exception:
            try:
                await page.wait_for_function(
                    "document.body && document.body.innerText && document.body.innerText.length > 500",
                    timeout=LOAD_TIMEOUT_MS
                )
                print("      ✅ Page content loaded (text > 500 chars).")
                break
            except Exception:
                if attempt == READY_CHECK_RETRIES - 1:
                    raise Exception("Page did not load after retries")
                print(f"      ⚠️ Page not ready on attempt {attempt+1}, refreshing...")
                await page.reload()
                await page.wait_for_timeout(1000)

    print(f"      ⏳ Waiting additional {POST_LOAD_DELAY_MS/1000}s for assets...")
    await page.wait_for_timeout(POST_LOAD_DELAY_MS)

# =============================================================================
# CORE CAPTURE FUNCTION (with manual stealth init)
# =============================================================================
async def _capture_inner(metadata: dict, browser_manager: BrowserManager) -> Tuple[bool, str, str]:
    raw_url = metadata["url"]
    url = clean_url(raw_url)
    title = metadata.get("title") or "Kompas Article"
    date = format_date_for_pdf(metadata.get("date", ""))

    pdf_filename = f"{uuid.uuid4().hex}.pdf"
    pdf_path     = OUTPUT_ROOT / pdf_filename
    temp_dir     = OUTPUT_ROOT / f"temp_{uuid.uuid4().hex[:8]}"
    temp_dir.mkdir(exist_ok=True)

    await asyncio.sleep(random.uniform(0, STAGGER_MAX_S))

    context = None
    try:
        context = await browser_manager.new_context()
        page = await context.new_page()

        # ── Manual stealth: remove webdriver flag and add chrome object ──
        await page.add_init_script("""
            Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
            Object.defineProperty(navigator, 'plugins', { get: () => [1, 2, 3, 4, 5] });
            Object.defineProperty(navigator, 'languages', { get: () => ['en-US', 'en'] });
            Object.defineProperty(navigator, 'platform', { get: () => 'Win32' });
            window.chrome = { runtime: {} };
        """)

        await page.route("**/*", _route_blocker)

        print(f"      Navigating to {url[:80]}...")
        response = await _goto_with_retries(page, url)
        # response may be None if fallback used

        print("      Waiting for page to load...")
        await wait_for_page_ready(page)

        # ── Show All detection ──
        show_all_selector = '.paging__link.paging__link--show'
        show_all_btn = await page.query_selector(show_all_selector)
        if show_all_btn:
            print("      📄 Detected 'Show All' button – clicking to load full article...")
            try:
                await show_all_btn.click()
                try:
                    await page.wait_for_navigation(timeout=10000)
                except Exception:
                    try:
                        await page.wait_for_selector('.paging.paging--article', state='detached', timeout=10000)
                    except Exception:
                        pass
                await page.wait_for_timeout(5000)
                print("      ✅ Full article content loaded via 'Show All'")
            except Exception as e:
                print(f"      ⚠️ Failed to click 'Show All': {e} – continuing with partial content")
        else:
            print("      No 'Show All' button found – continuing with normal page")

        print("      Removing existing ad placeholders...")
        await strip_ad_placeholders(page)

        print("      Starting ad‑observer (kills new ad containers)...")
        await setup_ad_observer(page)

        print("      Scrolling to load content (time‑boxed, stops on stable height)...")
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
        elif scroll_reason == "cap":
            print(f"      ⚠️  Scroll hit the {SCROLL_HEIGHT_MULTIPLIER}x cap at ~{int(final_height)}px – flagging for review")
        else:
            print(f"      ⚠️  Scroll time limit ({SCROLL_MAX_DURATION_MS}ms) reached at ~{int(final_height)}px – flagging for review")

        full_png = temp_dir / "full_page.png"
        print("      Taking screenshot...")
        await page.evaluate(
            """
            () => {
                document.documentElement.style.transform = 'scale(1.15)';
                document.documentElement.style.transformOrigin = 'top center';
            }
            """
        )
        await page.wait_for_timeout(200)
        await page.screenshot(path=str(full_png), full_page=True, animations="disabled")
        await page.evaluate("() => { document.documentElement.style.transform = 'scale(1)'; }")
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
            (r["url"], r.get("title", ""), "Kompas", r.get("date", ""))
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
# INPUT LOADER (unchanged)
# =============================================================================
def load_input(path: Path) -> List[dict]:
    if path.suffix.lower() == ".csv":
        print(f"📄 Loading CSV: {path.name}")
        records = []
        skipped_no_title = 0
        try:
            fh = path.open(newline='', encoding='utf-8-sig')
            reader = csv.reader(fh)
            try:
                headers = next(reader)
            except StopIteration:
                fh.close()
                return []
        except UnicodeDecodeError:
            fh = path.open(newline='', encoding='latin-1')
            reader = csv.reader(fh)
            try:
                headers = next(reader)
            except StopIteration:
                fh.close()
                return []

        hdr_map = {str(h).strip().lower(): idx for idx, h in enumerate(headers) if h}

        url_idx = next((hdr_map[k] for k in ["url", "links", "link"] if k in hdr_map), None)
        if url_idx is None:
            fh.close()
            raise ValueError("No URL column found. Expected 'url', 'links', or 'link'.")

        title_idx = next((hdr_map[k] for k in ["title", "headline"] if k in hdr_map), None)
        if title_idx is None:
            fh.close()
            raise ValueError("No title column found. Expected 'title' or 'headline'.")

        date_idx = next((hdr_map[k] for k in ["date_published", "date"] if k in hdr_map), None)

        for row in reader:
            url = str(row[url_idx]).strip() if len(row) > url_idx and row[url_idx] else ""
            if not url.startswith("http"):
                continue
            title = str(row[title_idx]).strip() if len(row) > title_idx and row[title_idx] else ""
            if not title:
                skipped_no_title += 1
                continue
            date_val = ""
            if date_idx is not None and len(row) > date_idx:
                raw = row[date_idx]
                date_val = clean_date(raw) if raw else ""
            records.append({"url": url, "title": title, "date": date_val})

        fh.close()
        print(f"📥 Loaded {len(records)} rows with title from CSV. Skipped {skipped_no_title} rows without title.")
        return records

    # Excel fallback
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
            date_val = clean_date(raw) if raw else ""

        records.append({"url": url, "title": title, "date": date_val})

    wb.close()
    print(f"📥 Loaded {len(records)} rows with title. Skipped {skipped_no_title} rows without title.")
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
              f"(possible content truncation from infinite-scroll pages).")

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
    report_name = f"Kompas_report_{timestamp}.xlsx"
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
        print(f"♻️  Reset {stuck} stuck 'processing' URL(s) to 'pending' - will retry.")
    if failed_reset:
        print(f"♻️  Reset {failed_reset} previously failed URL(s) to 'pending' - will retry.")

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