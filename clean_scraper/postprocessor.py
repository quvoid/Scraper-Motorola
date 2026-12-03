# -*- coding: utf-8 -*-
"""
Stage 4: Polish + metadata + links.
Markdown cleanup (tracking params, skip links, empty links, whitespace) and
Firecrawl-shaped metadata extraction.
"""

import json
import re
from typing import Any, Dict, List
from urllib.parse import parse_qsl, urlencode, urljoin, urlparse, urlunparse

from bs4 import BeautifulSoup

TRACKING_PARAMS = re.compile(
    r"^(utm_\w+|gclid|gclsrc|dclid|fbclid|msclkid|igshid|mc_cid|mc_eid|_hsenc|_hsmi|"
    r"mkt_tok|yclid|vero_id|oly_\w+|__s|ref_src|spm)$",
    re.IGNORECASE,
)
MD_LINK = re.compile(r"(!?)\[([^\]]*)\]\(([^)\s]+)((?:\s+\"[^\"]*\")?)\)")
SKIP_LINK = re.compile(r"^\s*\[(skip to (main )?content|skip navigation|jump to content)\]\([^)]*\)\s*$",
                       re.IGNORECASE | re.MULTILINE)


def strip_tracking(url: str) -> str:
    try:
        p = urlparse(url)
        if not p.query:
            return url
        q = [(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True) if not TRACKING_PARAMS.match(k)]
        return urlunparse(p._replace(query=urlencode(q)))
    except Exception:
        return url


class MarkdownPostProcessor:
    @classmethod
    def clean(cls, markdown: str) -> str:
        if not markdown:
            return ""

        def fix_link(m):
            bang, text, url, title = m.groups()
            if not bang and not text.strip():
                return ""  # empty anchor
            return f"{bang}[{text}]({strip_tracking(url)}{title})"

        md = MD_LINK.sub(fix_link, markdown)
        md = SKIP_LINK.sub("", md)
        md = "\n".join(line.rstrip() for line in md.splitlines())
        md = re.sub(r"^(#{1,6})\s*$", "", md, flags=re.MULTILINE)          # empty headings
        md = re.sub(r"\n{3,}", "\n\n", md)
        md = re.sub(r"(\n\s*[-*_]{3,}\s*){2,}", "\n\n---\n", md)             # stacked rules
        return md.strip() + "\n"

    @staticmethod
    def extract_metadata(raw_html: str, source_url: str, final_url: str = "", status_code: int = 200,
                         content_type: str = "") -> Dict[str, Any]:
        """Firecrawl-style metadata: title, description, language, og:*, twitter:*, article:*, etc."""
        meta: Dict[str, Any] = {
            "title": "", "description": "", "language": "", "keywords": "", "robots": "",
            "author": "", "publishedTime": "", "modifiedTime": "", "canonical": "", "favicon": "",
            "ogTitle": "", "ogDescription": "", "ogImage": "", "ogUrl": "", "ogSiteName": "",
            "ogType": "", "ogLocale": "",
            "sourceURL": source_url, "url": final_url or source_url,
            "statusCode": status_code, "contentType": content_type,
        }
        if not raw_html:
            return meta
        try:
            soup = BeautifulSoup(raw_html, "lxml")
            head = soup.head or soup
            if soup.title and soup.title.string:
                meta["title"] = soup.title.string.strip()
            if soup.html and soup.html.get("lang"):
                meta["language"] = soup.html["lang"]

            name_map = {
                "description": "description", "keywords": "keywords", "robots": "robots", "author": "author",
                "og:title": "ogTitle", "og:description": "ogDescription", "og:image": "ogImage",
                "og:url": "ogUrl", "og:site_name": "ogSiteName", "og:type": "ogType", "og:locale": "ogLocale",
                "article:published_time": "publishedTime", "article:modified_time": "modifiedTime",
                "twitter:title": "twitterTitle", "twitter:description": "twitterDescription",
                "twitter:image": "twitterImage", "twitter:card": "twitterCard", "twitter:site": "twitterSite",
            }
            for tag in head.find_all("meta"):
                key = (tag.get("property") or tag.get("name") or tag.get("itemprop") or "").strip()
                content = (tag.get("content") or "").strip()
                if key.lower() in name_map and content and not meta.get(name_map[key.lower()]):
                    meta[name_map[key.lower()]] = content

            if link := head.find("link", rel="canonical"):
                meta["canonical"] = urljoin(final_url or source_url, link.get("href", ""))
            for link in head.find_all("link", rel=True):
                rels = [r.lower() for r in link.get("rel", [])]
                if "icon" in rels or "shortcut" in rels:
                    meta["favicon"] = urljoin(final_url or source_url, link.get("href", ""))
                    break

            # JSON-LD often carries author / dates when meta tags don't.
            for script in soup.find_all("script", type="application/ld+json"):
                try:
                    data = json.loads(script.string or "")
                except Exception:
                    continue
                if isinstance(data, dict):
                    data = data.get("@graph", [data])
                for item in data if isinstance(data, list) else []:
                    if not isinstance(item, dict):
                        continue
                    if not meta["publishedTime"] and item.get("datePublished"):
                        meta["publishedTime"] = item["datePublished"]
                    if not meta["modifiedTime"] and item.get("dateModified"):
                        meta["modifiedTime"] = item["dateModified"]
                    author = item.get("author")
                    if not meta["author"] and author:
                        if isinstance(author, list):
                            author = author[0]
                        meta["author"] = author.get("name", "") if isinstance(author, dict) else str(author)

            if not meta["title"]:
                meta["title"] = meta["ogTitle"]
            if not meta["description"]:
                meta["description"] = meta["ogDescription"]
        except Exception:
            pass
        always = {"sourceURL", "url", "statusCode"}
        return {k: v for k, v in meta.items() if v not in ("", None) or k in always}

    @staticmethod
    def extract_links(raw_html: str, base_url: str) -> List[str]:
        """Every unique absolute http(s) link on the page, fragments removed, in page order."""
        if not raw_html:
            return []
        soup = BeautifulSoup(raw_html, "lxml")
        if base := soup.find("base", href=True):
            base_url = urljoin(base_url, base["href"])
        seen, out = set(), []
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if href.startswith(("javascript:", "mailto:", "tel:", "#", "data:")):
                continue
            url = urljoin(base_url, href).split("#", 1)[0]
            if url.startswith(("http://", "https://")) and url not in seen:
                seen.add(url)
                out.append(url)
        return out
