# -*- coding: utf-8 -*-
"""
Site-level operations, modelled on Firecrawl's /map and /crawl:

  map_site()  -> fast URL discovery from robots.txt sitemaps, sitemap indexes
                 (incl. .xml.gz) and the start page's links. No page content.
  crawl()     -> breadth-first crawl from a start URL, scraping every page to
                 markdown. Stays under the start URL's path unless
                 entire_domain=True, obeys robots.txt unless told not to.
"""

import asyncio
import gzip
import re
from dataclasses import dataclass, field
from typing import AsyncGenerator, List, Optional, Set
from urllib.parse import urljoin, urlparse, urlunparse
from urllib.robotparser import RobotFileParser

from bs4 import BeautifulSoup
from loguru import logger

from .engine import CleanScraperEngine, ScrapeOptions, ScrapeResult
from .postprocessor import MarkdownPostProcessor

SKIP_EXTENSIONS = re.compile(
    r"\.(jpe?g|png|gif|webp|svg|ico|bmp|tiff?|mp[34]|m4a|wav|avi|mov|webm|mkv|zip|gz|tgz|rar|7z|"
    r"exe|dmg|apk|iso|css|js|json|xml|rss|atom|woff2?|ttf|eot|docx?|xlsx?|pptx?|csv)$",
    re.IGNORECASE,
)


def normalize_url(url: str, ignore_query: bool = False) -> str:
    p = urlparse(url)
    path = p.path or "/"
    if path != "/" and path.endswith("/"):
        path = path[:-1]
    return urlunparse((p.scheme.lower(), p.netloc.lower(), path, "", "" if ignore_query else p.query, ""))


def _host(url: str) -> str:
    h = urlparse(url).netloc.lower()
    return h[4:] if h.startswith("www.") else h


def same_site(url: str, root: str, include_subdomains: bool) -> bool:
    h, r = _host(url), _host(root)
    return h == r or (include_subdomains and h.endswith("." + r))


# ---------------------------------------------------------------------- map
async def _get_text(engine: CleanScraperEngine, url: str) -> str:
    page = await engine.fetcher.fetch_http(url)
    if not page or page.status_code >= 400:
        return ""
    if page.fetch_method == "pdf":
        return ""
    if url.endswith(".gz") and not page.html.lstrip().startswith("<"):
        try:
            resp = await engine.fetcher._get_session().get(url)
            return gzip.decompress(resp.content).decode("utf-8", "ignore")
        except Exception:
            return ""
    return page.html


async def sitemap_urls(engine: CleanScraperEngine, start_url: str, max_urls: int = 50000) -> List[str]:
    """All page URLs listed in the site's sitemaps (follows sitemap indexes)."""
    origin = f"{urlparse(start_url).scheme}://{urlparse(start_url).netloc}"
    robots = await _get_text(engine, origin + "/robots.txt")
    queue = re.findall(r"(?im)^\s*sitemap:\s*(\S+)", robots) or [
        origin + "/sitemap.xml", origin + "/sitemap_index.xml", origin + "/sitemap-index.xml"]
    seen_maps: Set[str] = set()
    found: List[str] = []
    while queue and len(found) < max_urls and len(seen_maps) < 200:
        sm = queue.pop(0)
        if sm in seen_maps:
            continue
        seen_maps.add(sm)
        xml = await _get_text(engine, sm)
        if "<" not in xml:
            continue
        locs = re.findall(r"<loc>\s*(?:<!\[CDATA\[)?\s*(.*?)\s*(?:\]\]>)?\s*</loc>", xml, re.I | re.S)
        if re.search(r"<sitemapindex", xml, re.I):
            queue.extend(locs)
        else:
            found.extend(l.replace("&amp;", "&") for l in locs)
    return found[:max_urls]


async def map_site(
    url: str,
    engine: Optional[CleanScraperEngine] = None,
    search: Optional[str] = None,
    limit: int = 5000,
    include_subdomains: bool = False,
    use_sitemap: bool = True,
    sitemap_only: bool = False,
) -> List[str]:
    """Discover URLs on a site. `search` keeps URLs containing any of its words, best matches first."""
    own = engine is None
    engine = engine or CleanScraperEngine()
    try:
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        urls: List[str] = []
        if use_sitemap:
            urls += await sitemap_urls(engine, url)
        if not sitemap_only:
            page = await engine.fetcher.fetch_http(url)
            if page and page.html:
                urls += MarkdownPostProcessor.extract_links(page.html, page.url)
            urls.insert(0, url)

        seen, out = set(), []
        for u in urls:
            if not u.startswith(("http://", "https://")) or not same_site(u, url, include_subdomains):
                continue
            key = normalize_url(u)
            if key not in seen:
                seen.add(key)
                out.append(u)

        if search:
            words = [w.lower() for w in search.split() if w]
            scored = [(sum(w in u.lower() for w in words), u) for u in out]
            out = [u for s, u in sorted(scored, key=lambda x: -x[0]) if s > 0]
        return out[:limit]
    finally:
        if own:
            await engine.close()


# -------------------------------------------------------------------- crawl
@dataclass
class CrawlOptions:
    limit: int = 100
    max_depth: int = 3
    include_paths: List[str] = field(default_factory=list)   # regexes matched against the URL path
    exclude_paths: List[str] = field(default_factory=list)
    entire_domain: bool = False       # False: only URLs under the start URL's path
    include_subdomains: bool = False
    allow_external: bool = False
    use_sitemap: bool = True
    ignore_query_params: bool = False
    respect_robots: bool = True
    concurrency: int = 5
    delay: float = 0.0                # seconds between requests per worker


class _Robots:
    def __init__(self):
        self.parsers = {}

    async def allowed(self, engine: CleanScraperEngine, url: str) -> bool:
        origin = f"{urlparse(url).scheme}://{urlparse(url).netloc}"
        if origin not in self.parsers:
            rp = RobotFileParser()
            rp.parse((await _get_text(engine, origin + "/robots.txt")).splitlines())
            self.parsers[origin] = rp
        return self.parsers[origin].can_fetch("*", url)


async def crawl(
    start_url: str,
    crawl_opts: Optional[CrawlOptions] = None,
    scrape_opts: Optional[ScrapeOptions] = None,
    engine: Optional[CleanScraperEngine] = None,
) -> AsyncGenerator[ScrapeResult, None]:
    """Breadth-first crawl. Yields one ScrapeResult per page (success or failure)."""
    co = crawl_opts or CrawlOptions()
    so = scrape_opts or ScrapeOptions()
    if "links" not in so.formats:
        so.formats = [*so.formats, "links"]
    own = engine is None
    engine = engine or CleanScraperEngine()
    if not start_url.startswith(("http://", "https://")):
        start_url = "https://" + start_url

    start_path = urlparse(start_url).path.rstrip("/")
    inc = [re.compile(p) for p in co.include_paths]
    exc = [re.compile(p) for p in co.exclude_paths]
    robots = _Robots()

    def eligible(u: str) -> bool:
        if not u.startswith(("http://", "https://")) or SKIP_EXTENSIONS.search(urlparse(u).path):
            return False
        if not co.allow_external and not same_site(u, start_url, co.include_subdomains):
            return False
        path = urlparse(u).path
        if not co.entire_domain and same_site(u, start_url, True) and start_path and \
                not (path == start_path or path.startswith(start_path + "/")):
            return False
        if inc and not any(r.search(path) for r in inc):
            return False
        if exc and any(r.search(path) for r in exc):
            return False
        return True

    seen: Set[str] = set()
    queue: asyncio.Queue = asyncio.Queue()

    def enqueue(u: str, depth: int):
        key = normalize_url(u, co.ignore_query_params)
        if key in seen or len(seen) >= co.limit:
            return
        if depth > 0 and not eligible(u):
            return
        seen.add(key)
        queue.put_nowait((u, depth))

    enqueue(start_url, 0)
    if co.use_sitemap:
        try:
            for u in await sitemap_urls(engine, start_url, max_urls=co.limit * 20):
                enqueue(u, 1)
        except Exception as e:
            logger.debug(f"[Crawl] sitemap failed: {e}")

    results: asyncio.Queue = asyncio.Queue()
    active = 0

    async def worker():
        nonlocal active
        while True:
            u, depth = await queue.get()
            active += 1
            try:
                if co.respect_robots and not await robots.allowed(engine, u):
                    res = ScrapeResult(url=u, success=False, error="disallowed by robots.txt")
                else:
                    res = await engine.scrape(u, ScrapeOptions(**vars(so)))
                    if res.success and depth < co.max_depth:
                        for link in res.links:
                            enqueue(link, depth + 1)
                res.metadata["depth"] = depth
                await results.put(res)
                if co.delay:
                    await asyncio.sleep(co.delay)
            except Exception as e:
                await results.put(ScrapeResult(url=u, success=False, error=str(e)))
            finally:
                active -= 1
                queue.task_done()

    workers = [asyncio.create_task(worker()) for _ in range(max(1, co.concurrency))]
    done = asyncio.create_task(queue.join())
    try:
        while True:
            getter = asyncio.create_task(results.get())
            finished, _ = await asyncio.wait({getter, done}, return_when=asyncio.FIRST_COMPLETED)
            if getter in finished:
                yield getter.result()
                continue
            getter.cancel()
            while not results.empty():
                yield results.get_nowait()
            break
    finally:
        for w in workers:
            w.cancel()
        done.cancel()
        if own:
            await engine.close()
