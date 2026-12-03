# -*- coding: utf-8 -*-
"""
Stage 3: HTML -> Markdown.
Default: convert the whole cleaned DOM to GitHub-Flavored Markdown (what Firecrawl
does), so tables, code blocks, lists and headings all survive.
Optional 'article' extractor: trafilatura, for news/blog pages where you want only
the article body and are happy to lose sidebars, tables of links, etc.
"""

import re
from typing import Optional

from markdownify import MarkdownConverter as _Markdownify


_SKIP_LINK_TEXT = re.compile(r"^(skip to (main )?content|skip navigation|jump to (main )?content|skip to main)$", re.I)


class GFMConverter(_Markdownify):
    """markdownify with fenced code languages, clean links/images and GFM tables."""

    def convert_pre(self, el, text, parent_tags):
        code = el.find("code") or el
        classes = " ".join(code.get("class", []) + el.get("class", []))
        for anc in list(el.parents)[:2]:  # e.g. <div class="highlight-python3"><pre>
            classes += " " + " ".join(anc.get("class", []) or [])
        m = re.search(r"(?:lang(?:uage)?-|highlight-(?:source-)?)([\w+#.-]+)", classes)
        lang = m.group(1) if m else (el.get("data-language") or code.get("data-lang") or "")
        body = code.get_text().strip("\n")
        if not body.strip():
            return ""
        fence = "````" if "```" in body else "```"
        return f"\n\n{fence}{lang}\n{body}\n{fence}\n\n"

    def convert_a(self, el, text, parent_tags):
        href = (el.get("href") or "").strip()
        text = " ".join((text or "").split())  # link text on one line
        if not text or _SKIP_LINK_TEXT.match(text):
            return ""
        if href.startswith("#") and text in ("¶", "#", "§", "🔗", "link"):
            return ""  # heading permalink icons
        if not href or href.startswith(("javascript:", "#")):
            return text
        title = el.get("title")
        title_part = f' "{title}"' if title and title != text else ""
        return f"[{text}]({href.replace(' ', '%20')}{title_part})"

    def convert_img(self, el, text, parent_tags):
        src = (el.get("src") or "").strip()
        if not src or src.startswith("data:"):
            return ""
        alt = " ".join((el.get("alt") or "").split())
        return f"![{alt}]({src.replace(' ', '%20')})"

    def convert_button(self, el, text, parent_tags):
        return ""

    def convert_input(self, el, text, parent_tags):
        return ""


_CONVERTER = GFMConverter(
    heading_style="atx",
    bullets="-",
    code_language="",
    escape_underscores=False,
    escape_asterisks=False,
    escape_misc=False,
    table_infer_header=True,
)


class MarkdownConverter:
    def convert(self, cleaned_html: str, raw_html: Optional[str] = None, extractor: str = "full") -> str:
        """extractor: 'full' (whole cleaned DOM, Firecrawl-style) or 'article' (trafilatura)."""
        if extractor == "article":
            md = self._trafilatura(raw_html or cleaned_html)
            if md and len(md.strip()) > 200:
                return md
        if not cleaned_html:
            return ""
        return _CONVERTER.convert(cleaned_html)

    @staticmethod
    def _trafilatura(html: str) -> str:
        try:
            import trafilatura
            from trafilatura.settings import use_config
            cfg = use_config()
            cfg.set("DEFAULT", "EXTRACTION_COVERAGE", "high")
            return trafilatura.extract(
                html,
                output_format="markdown",
                include_links=True,
                include_images=True,
                include_tables=True,
                include_formatting=True,
                favor_recall=True,
                config=cfg,
            ) or ""
        except Exception:
            return ""
