# -*- coding: utf-8 -*-
"""
Stage 2: Clean.
Firecrawl-style HTML cleaning:
  - drop scripts, styles and other non-content tags
  - optional include/exclude CSS selectors
  - "only main content": remove headers, footers, navs, sidebars, cookie banners,
    ads, share widgets... by tag / exact class / id (never by substring, so
    `class="article-header-image"` survives while `class="header"` goes)
  - make every link and image URL absolute, pick the largest srcset candidate,
    drop inline base64 images
"""

from typing import List, Optional, Tuple
from urllib.parse import urljoin

from bs4 import BeautifulSoup, Comment

# Never content.
TAGS_TO_REMOVE = [
    "script", "style", "noscript", "template", "svg", "canvas", "iframe", "object",
    "embed", "link", "meta", "head", "param", "source", "track", "dialog",
]

# Removed when only_main_content=True (mirrors Firecrawl's excludeNonMainTags).
NON_MAIN_SELECTORS = [
    "header", "footer", "nav", "aside",
    ".header", ".top", ".navbar", "#header",
    ".footer", ".bottom", "#footer",
    ".sidebar", ".side", ".aside", "#sidebar",
    ".modal", ".popup", "#modal", ".overlay",
    ".ad", ".ads", ".advert", "#ad", ".advertisement", ".sponsored",
    ".lang-selector", ".language", "#language-selector",
    ".social", ".social-media", ".social-links", "#social", ".share", "#share", ".sharing",
    ".menu", ".navigation", "#nav", ".nav",
    ".breadcrumbs", "#breadcrumbs", ".breadcrumb",
    ".widget", "#widget",
    ".cookie", "#cookie", ".cookie-banner", "#cookie-banner", ".cookies", "#onetrust-banner-sdk",
    ".newsletter", ".subscribe",
    '[role="navigation"]', '[role="banner"]', '[role="contentinfo"]', '[role="complementary"]',
    '[aria-hidden="true"]', '[hidden]',
    ".skip-link", ".skip-to-content", ".visually-hidden", ".sr-only",
    '[id^="div-gpt-ad"]', '[id^="google_ads"]', ".adsbygoogle", '[class*="ad-slot"]', '[class*="ad-container"]',
]

# Tiny elements whose whole text is one of these are ad/UI labels.
LABEL_TEXTS = {"advertisement", "advertisements", "sponsored", "sponsored content",
               "scroll to continue", "scroll to continue with content", "story continues below advertisement",
               "continue reading below", "article continues below"}

# If a non-main element contains one of these, keep it (mirrors Firecrawl's forceIncludeMainTags).
FORCE_INCLUDE_SELECTORS = ["#main", "main", "article", '[role="main"]']


class DOMCleaner:
    """Turns raw HTML into cleaned HTML ready for Markdown conversion."""

    def clean_html(
        self,
        raw_html: str,
        base_url: str = "",
        only_main_content: bool = True,
        include_tags: Optional[List[str]] = None,
        exclude_tags: Optional[List[str]] = None,
    ) -> Tuple[str, str]:
        """Returns (cleaned_html, page_title)."""
        if not raw_html or not raw_html.strip():
            return "", ""

        soup = BeautifulSoup(raw_html, "lxml")

        title = ""
        if soup.title and soup.title.string:
            title = soup.title.string.strip()
        elif og := soup.find("meta", property="og:title"):
            title = (og.get("content") or "").strip()

        # <base href> changes how relative URLs resolve.
        if base := soup.find("base", href=True):
            base_url = urljoin(base_url, base["href"])

        for c in soup.find_all(string=lambda s: isinstance(s, Comment)):
            c.extract()
        for tag in soup.find_all(TAGS_TO_REMOVE):
            tag.decompose()

        root = soup.body or soup

        if include_tags:
            picked = [el for sel in include_tags for el in soup.select(sel)]
            if picked:
                fresh = BeautifulSoup("<div></div>", "lxml")
                wrapper = fresh.div
                for el in picked:
                    wrapper.append(el.extract())
                root = wrapper

        for sel in exclude_tags or []:
            for el in root.select(sel):
                el.decompose()

        if only_main_content:
            self._remove_non_main(root)

        self._absolutize(root, base_url)
        return str(root), title

    @staticmethod
    def _remove_non_main(root) -> None:
        for sel in NON_MAIN_SELECTORS:
            try:
                matches = root.select(sel)
            except Exception:
                continue
            for el in matches:
                if el.decomposed:
                    continue
                if _wraps_main_content(el):
                    continue
                el.decompose()
        for node in root.find_all(string=True):
            label = node.strip().lower().strip(" -–—:")
            if label not in LABEL_TEXTS or node.parent is None:
                continue
            el = node.parent
            # climb to the outermost wrapper that contains nothing but this label
            while el.parent is not None and el.parent is not root and \
                    el.parent.get_text(" ", strip=True).lower().strip(" -–—:") == label:
                el = el.parent
            if not el.decomposed and el is not root:
                el.decompose()

    @staticmethod
    def _absolutize(root, base_url: str) -> None:
        if not base_url:
            return
        for a in root.find_all("a", href=True):
            href = a["href"].strip()
            if href.startswith(("javascript:", "mailto:", "tel:", "data:")) or href.startswith("#"):
                continue
            a["href"] = urljoin(base_url, href)

        for img in root.find_all("img"):
            src = img.get("src") or ""
            # Lazy-loaders keep the real URL in data-* attributes.
            for attr in ("data-src", "data-lazy-src", "data-original", "data-url"):
                if img.get(attr) and (not src or src.startswith("data:")):
                    src = img[attr]
            srcset = img.get("srcset") or img.get("data-srcset")
            if srcset:
                best = _largest_srcset(srcset)
                if best:
                    src = best
            if not src or src.startswith("data:"):
                img.decompose()
                continue
            img["src"] = urljoin(base_url, src.strip())


def _wraps_main_content(el) -> bool:
    """True when a header/sidebar-looking element actually holds the page's main content
    (e.g. a <div class="top"> wrapping <main>). Requires the main part to carry most of the text,
    so a stray role="main" inside a real header doesn't save the header."""
    total = len(el.get_text(strip=True))
    for sel in FORCE_INCLUDE_SELECTORS:
        for inner in el.select(sel):
            inner_len = len(inner.get_text(strip=True))
            if inner_len >= 200 and inner_len >= 0.5 * total:
                return True
    return False


def _largest_srcset(srcset: str) -> str:
    best_url, best_size = "", -1.0
    for part in srcset.split(","):
        bits = part.strip().split()
        if not bits:
            continue
        size = 1.0
        if len(bits) > 1:
            try:
                size = float(bits[1].rstrip("wx"))
            except ValueError:
                pass
        if size > best_size:
            best_url, best_size = bits[0], size
    return best_url
