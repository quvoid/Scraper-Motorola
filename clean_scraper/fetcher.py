# -*- coding: utf-8 -*-
"""
Stage 1: Fetch.
HTTP with a real Chrome TLS fingerprint (curl_cffi), falling back to a headless
Playwright browser for JS-rendered pages, screenshots and wait/scroll behaviour.
"""

import asyncio
from dataclasses import dataclass, field
from typing import Dict, Optional

from loguru import logger

_DESKTOP_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)
_MOBILE_UA = (
    "Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Mobile Safari/537.36"
)


@dataclass
class RawPage:
    url: str                      # final URL after redirects
    html: str
    status_code: int
    content_type: str = "text/html"
    title: str = ""
    fetch_method: str = "http"    # 'http' | 'browser' | 'pdf'
    body: bytes = b""             # raw bytes, kept only for non-HTML (PDF) documents
    screenshot: Optional[bytes] = None
    headers: Dict[str, str] = field(default_factory=dict)


class ContentFetcher:
    """Fast HTTP fetches plus an on-demand shared headless browser."""

    def __init__(self, timeout: float = 30.0, headless: bool = True):
        self.timeout = timeout
        self.headless = headless
        self._browser = None
        self._playwright = None
        self._lock = asyncio.Lock()
        self._session = None

    # ------------------------------------------------------------------ HTTP
    def _get_session(self):
        if self._session is None:
            from curl_cffi.requests import AsyncSession
            self._session = AsyncSession(impersonate="chrome", timeout=self.timeout, verify=False)
        return self._session

    async def fetch_http(
        self, url: str, mobile: bool = False, headers: Optional[Dict[str, str]] = None
    ) -> Optional[RawPage]:
        """Plain HTTP GET. Returns the page even on 4xx/5xx so callers can report the status."""
        req_headers = {"Accept-Language": "en-US,en;q=0.9"}
        if mobile:
            req_headers["User-Agent"] = _MOBILE_UA
        req_headers.update(headers or {})
        try:
            resp = await self._get_session().get(url, headers=req_headers, allow_redirects=True)
        except Exception as e:
            logger.debug(f"[Fetcher] HTTP fetch failed for {url}: {e}")
            return None

        ctype = resp.headers.get("content-type", "").lower()
        is_pdf = "application/pdf" in ctype or resp.content[:5] == b"%PDF-"
        return RawPage(
            url=str(resp.url),
            html="" if is_pdf else resp.text,
            status_code=resp.status_code,
            content_type=ctype or "text/html",
            fetch_method="pdf" if is_pdf else "http",
            body=resp.content if is_pdf else b"",
            headers=dict(resp.headers),
        )

    # --------------------------------------------------------------- browser
    async def _get_browser(self):
        async with self._lock:
            if self._browser is None:
                from playwright.async_api import async_playwright
                self._playwright = await async_playwright().start()
                self._browser = await self._playwright.chromium.launch(
                    headless=self.headless,
                    args=[
                        "--no-sandbox",
                        "--disable-dev-shm-usage",
                        "--disable-blink-features=AutomationControlled",
                    ],
                )
            return self._browser

    async def fetch_dynamic(
        self,
        url: str,
        wait_for: int = 0,
        wait_selector: Optional[str] = None,
        screenshot: bool = False,
        full_page_screenshot: bool = False,
        mobile: bool = False,
        headers: Optional[Dict[str, str]] = None,
    ) -> Optional[RawPage]:
        """Render in headless Chromium. wait_for is extra milliseconds to wait after load."""
        try:
            browser = await self._get_browser()
        except Exception as e:
            logger.warning(f"[Fetcher] Browser unavailable ({e}). Run: playwright install chromium")
            return None

        context = await browser.new_context(
            user_agent=_MOBILE_UA if mobile else _DESKTOP_UA,
            viewport={"width": 390, "height": 844} if mobile else {"width": 1366, "height": 900},
            is_mobile=mobile,
            ignore_https_errors=True,
            extra_http_headers=headers or {},
        )
        try:
            page = await context.new_page()
            if not screenshot:
                # Images/media/fonts are not needed for text; skipping them makes pages load much faster.
                await page.route(
                    "**/*",
                    lambda route: route.abort()
                    if route.request.resource_type in ("image", "media", "font")
                    else route.continue_(),
                )
            resp = await page.goto(url, wait_until="domcontentloaded", timeout=int(self.timeout * 1000))
            try:
                await page.wait_for_load_state("networkidle", timeout=min(8000, int(self.timeout * 1000)))
            except Exception:
                pass
            if wait_selector:
                try:
                    await page.wait_for_selector(wait_selector, timeout=10000)
                except Exception:
                    logger.debug(f"[Fetcher] selector {wait_selector!r} not found on {url}")
            # Scroll through the page so lazy-loaded sections render.
            await page.evaluate(
                """async () => {
                    for (let i = 0; i < 8; i++) {
                        window.scrollBy(0, window.innerHeight);
                        await new Promise(r => setTimeout(r, 150));
                    }
                    window.scrollTo(0, 0);
                }"""
            )
            if wait_for:
                await page.wait_for_timeout(wait_for)

            shot = None
            if screenshot:
                shot = await page.screenshot(full_page=full_page_screenshot, type="png")

            return RawPage(
                url=page.url,
                html=await page.content(),
                status_code=resp.status if resp else 200,
                content_type=(resp.headers.get("content-type", "text/html") if resp else "text/html"),
                title=await page.title(),
                fetch_method="browser",
                screenshot=shot,
            )
        except Exception as e:
            logger.warning(f"[Fetcher] Browser fetch error for {url}: {e}")
            return None
        finally:
            await context.close()

    async def close(self):
        async with self._lock:
            if self._browser:
                try:
                    await self._browser.close()
                except Exception:
                    pass
                self._browser = None
            if self._playwright:
                try:
                    await self._playwright.stop()
                except Exception:
                    pass
                self._playwright = None
        if self._session is not None:
            try:
                await self._session.close()
            except Exception:
                pass
            self._session = None
