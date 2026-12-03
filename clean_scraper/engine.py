# -*- coding: utf-8 -*-
"""
CleanScraperEngine: fetch -> clean -> convert -> polish, returning a
Firecrawl-shaped document:

    {"markdown": ..., "html": ..., "rawHtml": ..., "links": [...],
     "screenshot": b"...", "metadata": {...}}

Only the formats you ask for are filled in.
"""

import asyncio
from dataclasses import dataclass, field
from typing import Any, AsyncGenerator, Dict, List, Optional

from loguru import logger

from .cleaner import DOMCleaner
from .converter import MarkdownConverter
from .fetcher import ContentFetcher, RawPage
from .postprocessor import MarkdownPostProcessor

FORMATS = ("markdown", "html", "rawHtml", "links", "screenshot", "screenshot@fullPage")

# Text that means we got a JS shell or a bot wall instead of the page.
BLOCKED_OR_JS_PHRASES = (
    "please enable javascript", "you need to enable javascript", "javascript is required",
    "enable javascript and cookies to continue", "checking your browser", "just a moment...",
    "attention required! | cloudflare", "verify you are human", "access denied",
    "press & hold to confirm you are a human",
)


@dataclass
class ScrapeOptions:
    formats: List[str] = field(default_factory=lambda: ["markdown"])
    only_main_content: bool = True
    include_tags: List[str] = field(default_factory=list)   # CSS selectors to keep (everything else dropped)
    exclude_tags: List[str] = field(default_factory=list)   # CSS selectors to drop
    mode: str = "auto"              # 'auto' | 'static' (HTTP only) | 'dynamic' (always browser)
    wait_for: int = 0               # ms to wait after page load (browser only)
    wait_selector: Optional[str] = None
    mobile: bool = False
    headers: Dict[str, str] = field(default_factory=dict)
    extractor: str = "full"         # 'full' (Firecrawl-style) | 'article' (trafilatura)


@dataclass
class ScrapeResult:
    url: str
    success: bool = True
    markdown: str = ""
    html: str = ""
    raw_html: str = ""
    links: List[str] = field(default_factory=list)
    screenshot: Optional[bytes] = None
    metadata: Dict[str, Any] = field(default_factory=dict)
    fetch_method: str = "http"
    status_code: int = 0
    error: Optional[str] = None

    @property
    def title(self) -> str:
        return self.metadata.get("title", "")

    def to_dict(self, formats: Optional[List[str]] = None) -> Dict[str, Any]:
        """Firecrawl-style document. Screenshot bytes are left out (they are saved to a file)."""
        formats = formats or ["markdown"]
        doc: Dict[str, Any] = {}
        if "markdown" in formats:
            doc["markdown"] = self.markdown
        if "html" in formats:
            doc["html"] = self.html
        if "rawHtml" in formats:
            doc["rawHtml"] = self.raw_html
        if "links" in formats:
            doc["links"] = self.links
        doc["metadata"] = {**self.metadata, "fetchMethod": self.fetch_method}
        if self.error:
            doc["metadata"]["error"] = self.error
        return doc


class CleanScraperEngine:
    """End-to-end scraper producing clean, LLM-ready markdown from arbitrary URLs."""

    def __init__(self, timeout: float = 30.0, headless: bool = True):
        self.fetcher = ContentFetcher(timeout=timeout, headless=headless)
        self.cleaner = DOMCleaner()
        self.converter = MarkdownConverter()

    async def scrape(self, url: str, options: Optional[ScrapeOptions] = None, **kw) -> ScrapeResult:
        """Scrape one URL. Keyword args override ScrapeOptions fields (e.g. mode='dynamic')."""
        opts = options or ScrapeOptions()
        for k, v in kw.items():
            setattr(opts, k, v)
        if not url.startswith(("http://", "https://")):
            url = "https://" + url

        want_shot = any(f.startswith("screenshot") for f in opts.formats)
        page: Optional[RawPage] = None

        if opts.mode != "dynamic" and not want_shot:
            page = await self.fetcher.fetch_http(url, mobile=opts.mobile, headers=opts.headers)

        if page is not None and page.fetch_method == "pdf":
            return self._pdf_result(url, page)

        if opts.mode == "dynamic" or want_shot or (opts.mode == "auto" and self._needs_browser(page, opts)):
            logger.debug(f"[Engine] browser render: {url}")
            rendered = await self.fetcher.fetch_dynamic(
                url,
                wait_for=opts.wait_for,
                wait_selector=opts.wait_selector,
                screenshot=want_shot,
                full_page_screenshot="screenshot@fullPage" in opts.formats,
                mobile=opts.mobile,
                headers=opts.headers,
            )
            if rendered and rendered.html:
                page = rendered

        if page is None or not page.html:
            return ScrapeResult(url=url, success=False, error="could not fetch page (HTTP and browser both failed)")

        return self._build(url, page, opts)

    def _needs_browser(self, page: Optional[RawPage], opts: ScrapeOptions) -> bool:
        if page is None or not page.html:
            return True
        if page.status_code in (401, 403, 429, 503):
            return True
        if opts.wait_selector or opts.wait_for:
            return True
        low = page.html[:200000].lower()
        if any(p in low for p in BLOCKED_OR_JS_PHRASES):
            return True
        cleaned, _ = self.cleaner.clean_html(page.html, page.url, opts.only_main_content,
                                             opts.include_tags, opts.exclude_tags)
        md = self.converter.convert(cleaned, page.html, opts.extractor)
        # Short output only means "JS-rendered" if the page actually ships scripts;
        # genuinely tiny static pages (example.com) stay on the fast path.
        return len(md.strip()) < 200 and "<script" in low

    def _build(self, url: str, page: RawPage, opts: ScrapeOptions) -> ScrapeResult:
        cleaned, title = self.cleaner.clean_html(
            page.html, page.url, opts.only_main_content, opts.include_tags, opts.exclude_tags
        )
        markdown = ""
        if "markdown" in opts.formats:
            markdown = MarkdownPostProcessor.clean(self.converter.convert(cleaned, page.html, opts.extractor))
        metadata = MarkdownPostProcessor.extract_metadata(
            page.html, source_url=url, final_url=page.url, status_code=page.status_code,
            content_type=page.content_type,
        )
        if not metadata.get("title") and (page.title or title):
            metadata["title"] = page.title or title
        ok = page.status_code < 400
        return ScrapeResult(
            url=url,
            success=ok,
            markdown=markdown,
            html=cleaned if "html" in opts.formats else "",
            raw_html=page.html if "rawHtml" in opts.formats else "",
            links=MarkdownPostProcessor.extract_links(page.html, page.url) if "links" in opts.formats else [],
            screenshot=page.screenshot,
            metadata=metadata,
            fetch_method=page.fetch_method,
            status_code=page.status_code,
            error=None if ok else f"HTTP {page.status_code}",
        )

    @staticmethod
    def _pdf_result(url: str, page: RawPage) -> ScrapeResult:
        try:
            import io
            from pypdf import PdfReader
            reader = PdfReader(io.BytesIO(page.body))
            parts = [(p.extract_text() or "").strip() for p in reader.pages]
            md = "\n\n---\n\n".join(p for p in parts if p)
            info = reader.metadata or {}
            meta = {"title": str(info.get("/Title") or ""), "author": str(info.get("/Author") or ""),
                    "numPages": len(reader.pages)}
        except ImportError:
            return ScrapeResult(url=url, success=False, error="PDF support needs: pip install pypdf")
        except Exception as e:
            return ScrapeResult(url=url, success=False, error=f"PDF parse failed: {e}")
        meta = {k: v for k, v in meta.items() if v}
        meta.update(sourceURL=url, url=page.url, statusCode=page.status_code, contentType=page.content_type)
        return ScrapeResult(url=url, markdown=md + "\n", metadata=meta, fetch_method="pdf",
                            status_code=page.status_code)

    def scrape_sync(self, url: str, **kw) -> ScrapeResult:
        async def _run():
            try:
                return await self.scrape(url, **kw)
            finally:
                await self.close()
        return asyncio.run(_run())

    async def scrape_batch(
        self, urls: List[str], concurrency: int = 10, options: Optional[ScrapeOptions] = None
    ) -> AsyncGenerator[ScrapeResult, None]:
        """Yields results as they finish, never more than `concurrency` in flight."""
        sem = asyncio.Semaphore(concurrency)

        async def worker(u: str) -> ScrapeResult:
            async with sem:
                try:
                    return await self.scrape(u, ScrapeOptions(**vars(options)) if options else None)
                except Exception as e:
                    return ScrapeResult(url=u, success=False, error=str(e))

        tasks = [asyncio.create_task(worker(u)) for u in urls]
        for task in asyncio.as_completed(tasks):
            yield await task

    async def close(self):
        await self.fetcher.close()
