#!/usr/bin/env python3
"""
High-Throughput Mobile Mentions Pipeline for India Dataset (October 31, 2026).
Scrapes 27,294 URLs using Chrome TLS impersonation (curl_cffi), extracts 7 brands:
1. Motorola
2. Samsung
3. Vivo
4. POCO
5. OPPO
6. OnePlus
7. Realme

Extracts for each brand:
- Mention indicator (Yes / No)
- Brand word frequency count
- Model versions mentioned
- Frequency of words / mentions for each model
- Full extracted content (sanitized, max 32,000 characters for Excel limit)

Stores results in SQLite checkpoint database and exports a formatted Excel report.
"""

import argparse
import asyncio
from collections import Counter
import datetime
import json
import os
import re
import sqlite3
import sys
import time
from typing import Dict, List, Optional, Set, Tuple
from urllib.parse import urlparse

from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from rich.console import Console
from rich.table import Table

HERE = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(HERE, "output")
DATA_DIR = os.path.join(HERE, "data")
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(DATA_DIR, exist_ok=True)

DEFAULT_INPUT_CSV = os.path.join(DATA_DIR, "ai_source_performance_by_url_Oct_IND.csv")
DEFAULT_DB_PATH = os.path.join(OUTPUT_DIR, "india_oct_mentions.db")
DEFAULT_EXCEL_PATH = "/home/omkar/Downloads/India_Oct_Mobile_Brands_Mentions.xlsx"

console = Console()

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-IN,en-US;q=0.9,en;q=0.8",
    "Referer": "https://www.google.co.in/",
}

BRANDS = ["Motorola", "Samsung", "Vivo", "POCO", "OPPO", "OnePlus", "Realme"]


class MultiBrandModelExtractor:
    """High-precision regex and token extraction for top 7 smartphone brands in India (2026)."""

    BRANDS = BRANDS

    BRAND_KEYWORDS = {
        "Motorola": [r"\bmotorola\b", r"\bmoto\b"],
        "Samsung": [r"\bsamsung\b", r"\bgalaxy\b"],
        "Vivo": [r"\bvivo\b", r"\biqoo\b"],
        "POCO": [r"\bpoco\b"],
        "OPPO": [r"\boppo\b"],
        "OnePlus": [r"\boneplus\b", r"\b1\+"],
        "Realme": [r"\brealme\b", r"\bnarzo\b"],
    }

    PATTERNS = {
        "Motorola": [
            re.compile(r"\b(?:Motorola|Moto)\s+Edge\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Pro|Ultra|Fusion|Neo|Plus|\+|5G|4G))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+Razr\s*(?:Fold|\d{1,2}|Plus|\+)?(?:\s+(?:Fold|Ultra|Plus|\+|5G|\(202\d\)|202\d))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola\s+)?Signature(?:\s+5G)?\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+G\s*\d{1,2}[seg]?(?:\s+(?:Power|Stylus|Play|Fast|5G|4G))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+E\s*\d{1,2}[seg]?(?:\s+(?:Power|Play|5G|4G))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola\s+)?ThinkPhone(?:\s+25)?\b", re.IGNORECASE),
            re.compile(r"\bMotorola\s+One\s+(?:Fusion|Action|Vision|Macro|Zoom|Hyper)?\b", re.IGNORECASE),
        ],
        "Samsung": [
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|Edge|Slim|5G|4G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Z\s*(?:Fold|Flip)\s*\d*(?:\s*(?:Ultra|FE|5G|Retro|Special\s*Edition))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?(?:Z\s*(?:Fold|Flip)\s*\d+)(?:\s*(?:Ultra|FE|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G|Prime|Core))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Note\s*\d{1,2}(?:\s*(?:Ultra|Plus|\+|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?(?:Galaxy\s+)?XCover\s*\d*(?:\s*(?:Pro|Plus|5G))*\b", re.IGNORECASE),
            re.compile(r"\bSamsung\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|Edge|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bSamsung\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "Vivo": [
            re.compile(r"\bVivo\s+X\s*(?:200|100|90|80|70|60|Fold\s*\d?|Flip)(?:\s*(?:Pro\s*mini|Pro\s*\+|Pro|Plus|Ultra|5G|s))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bVivo\s+V\s*\d{1,2}(?:\s*(?:Pro\s*\+|Pro|Plus|5G|4G|e))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bVivo\s+[TY]\s*\d{1,3}[a-z]?(?:\s*(?:Ultra|Pro|5G|4G|x|Lite|e))*(?!\w)", re.IGNORECASE),
            re.compile(r"\biQOO\s*(?:1[1-4]|[7-9]|Neo\s*\d*|Z\s*\d*[a-z]?)(?:\s*(?:Pro|Turbo|Legend|5G|x|s))*(?!\w)", re.IGNORECASE),
        ],
        "POCO": [
            re.compile(r"\bPOCO\s+[FMXC]\d{1,2}(?:\s*(?:Pro|GT|Neo|Plus|\+|5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "OPPO": [
            re.compile(r"\b(?:OPPO\s+)?Find\s*(?:X\d{1,2}|N\d{1,2})(?:\s*(?:Ultra|Pro|Flip|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:OPPO\s+)?Reno\s*\d{1,2}(?:\s*(?:Pro\s*\+|Pro|Plus|F|5G|4G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bOPPO\s+[FAK]\d{1,2}[a-z]?(?:\s*(?:Pro\s*\+|Pro|Plus|5G|4G|x))*(?!\w)", re.IGNORECASE),
        ],
        "OnePlus": [
            re.compile(r"\bOnePlus\s*(?:1[0-5]|[7-9])(?:\s*(?:Pro|R|T|RT|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bOnePlus\s+Open(?:\s*2)?\b", re.IGNORECASE),
            re.compile(r"\bOnePlus\s+Nord(?:\s*(?:CE\s*\d*|N\d{1,3}|\d{1,2}))(?:\s*(?:Lite|Core|5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "Realme": [
            re.compile(r"\bRealme\s+GT\s*(?:\d{1,2}|Neo\s*\d*|Master)?(?:\s*(?:Pro|Ultra|Explorer|T|5G|SE))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+\d{1,2}(?:\s*(?:Pro\s*\+|Pro|Plus|5G|4G|x|\+))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+Narzo\s*(?:\d{1,2}|N\d{1,2})?(?:\s*(?:Pro|Turbo|5G|4G|x|Prime))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+[CP]\d{1,2}[a-z]?(?:\s*(?:Pro|Speed|5G|4G))*(?!\w)", re.IGNORECASE),
        ],
    }

    @classmethod
    def canonicalize(cls, raw: str, brand: str) -> str:
        s = " ".join(raw.split())
        s = re.sub(r"(Fold|Flip|Reno|Nord|Narzo|Neo|GT|Edge|Razr)(\d+)", r"\1 \2", s, flags=re.IGNORECASE)
        b_lower = brand.lower()

        if b_lower == "samsung":
            s = re.sub(r"^(?:Samsung\s+)?(?:Galaxy\s+)?Z\s*(Fold|Flip)", r"Samsung Galaxy Z \1", s, flags=re.IGNORECASE)
            s = re.sub(r"^Z\s*(Fold|Flip)", r"Samsung Galaxy Z \1", s, flags=re.IGNORECASE)
            s = re.sub(r"^(?:Samsung\s+)?Galaxy\s+", "Samsung Galaxy ", s, flags=re.IGNORECASE)
            if not s.lower().startswith("samsung"):
                s = f"Samsung {s}"
        elif b_lower == "motorola":
            s = re.sub(r"^(?:Motorola|Moto)\s+", "Motorola ", s, flags=re.IGNORECASE)
            if not s.lower().startswith("motorola"):
                s = f"Motorola {s}"
        elif b_lower == "oppo":
            s = re.sub(r"^(?:OPPO\s+)?(Find|Reno)", r"OPPO \1", s, flags=re.IGNORECASE)
            if not s.lower().startswith("oppo"):
                s = f"OPPO {s}"
        elif b_lower == "vivo":
            if not s.lower().startswith("vivo") and not s.lower().startswith("iqoo"):
                s = f"Vivo {s}"
            elif s.lower().startswith("vivo"):
                s = re.sub(r"^vivo\s+", "Vivo ", s, flags=re.IGNORECASE)
            elif s.lower().startswith("iqoo"):
                s = re.sub(r"^iqoo\s+", "iQOO ", s, flags=re.IGNORECASE)
        elif b_lower == "poco":
            s = re.sub(r"^poco\s+", "POCO ", s, flags=re.IGNORECASE)
            if not s.lower().startswith("poco"):
                s = f"POCO {s}"
        elif b_lower == "oneplus":
            s = re.sub(r"^(?:OnePlus|1\+)\s*", "OnePlus ", s, flags=re.IGNORECASE)
            if not s.lower().startswith("oneplus"):
                s = f"OnePlus {s}"
        elif b_lower == "realme":
            s = re.sub(r"^realme\s+", "Realme ", s, flags=re.IGNORECASE)
            if not s.lower().startswith("realme"):
                s = f"Realme {s}"

        # Clean multiple spaces or awkward plus signs
        s = re.sub(r"\s*\+\s*", "+ ", s)
        s = re.sub(r"\s{2,}", " ", s)
        s = re.sub(r"\b([a-z])", lambda m: m.group(1).upper(), s)  # capitalize words
        # Preserve specific brand stylings
        s = re.sub(r"\bPoco\b", "POCO", s, flags=re.IGNORECASE)
        s = re.sub(r"\bOppo\b", "OPPO", s, flags=re.IGNORECASE)
        s = re.sub(r"\bIqoo\b", "iQOO", s, flags=re.IGNORECASE)
        s = re.sub(r"\bOneplus\b", "OnePlus", s, flags=re.IGNORECASE)
        s = re.sub(r"\bFe\b", "FE", s)
        s = re.sub(r"\b5g\b", "5G", s, flags=re.IGNORECASE)
        s = re.sub(r"\b4g\b", "4G", s, flags=re.IGNORECASE)
        s = re.sub(r"\bGt\b", "GT", s)
        s = re.sub(r"\bCe\b", "CE", s)
        return s.strip()

    @classmethod
    def extract_all(cls, text: str, page_title: str = "") -> Dict[str, Dict]:
        combined_text = f"{page_title}\n{text}" if page_title else (text or "")
        results = {}

        for brand in cls.BRANDS:
            kw_pat = r"\b(?:" + "|".join(cls.BRAND_KEYWORDS[brand]) + r")\b"
            brand_word_freq = len(re.findall(kw_pat, combined_text, re.IGNORECASE))

            matches = []
            for pat in cls.PATTERNS.get(brand, []):
                for m in pat.finditer(combined_text):
                    matches.append((m.start(), m.end(), m.group(0)))

            # Deduplicate overlapping spans (longest match wins)
            matches.sort(key=lambda x: (x[0], -(x[1] - x[0])))
            non_overlapping = []
            last_end = -1
            for start, end, val in matches:
                if start >= last_end:
                    non_overlapping.append(val)
                    last_end = end

            # Canonicalize models
            canon_models = [cls.canonicalize(v, brand) for v in non_overlapping if len(v.strip()) >= 3]
            model_counts = Counter(canon_models)

            is_mentioned = (brand_word_freq > 0) or (len(model_counts) > 0)
            models_list = list(model_counts.keys())
            freq_str = " | ".join(f"{m}: {cnt}" for m, cnt in model_counts.most_common()) if model_counts else ""

            results[brand] = {
                "mentioned": 1 if is_mentioned else 0,
                "word_freq": brand_word_freq,
                "models": ", ".join(models_list),
                "model_frequencies": freq_str,
                "model_counts_dict": dict(model_counts),
            }

        return results


class IndiaOctDB:
    """SQLite checkpoint database for India October crawl results."""

    def __init__(self, db_path: str = DEFAULT_DB_PATH):
        self.db_path = db_path
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=60.0)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._get_connection() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS crawl_results (
                    url TEXT PRIMARY KEY,
                    source_type TEXT,
                    subtype TEXT,
                    domain TEXT,
                    citations_latest INTEGER,
                    citations_change INTEGER,
                    avg_position REAL,
                    citations_date_range INTEGER,
                    status TEXT,
                    page_title TEXT,
                    is_motorola_mentioned INTEGER,
                    motorola_word_freq INTEGER,
                    motorola_models TEXT,
                    motorola_model_frequencies TEXT,
                    motorola_model_counts_json TEXT,
                    is_samsung_mentioned INTEGER,
                    samsung_word_freq INTEGER,
                    samsung_models TEXT,
                    samsung_model_frequencies TEXT,
                    samsung_model_counts_json TEXT,
                    is_vivo_mentioned INTEGER,
                    vivo_word_freq INTEGER,
                    vivo_models TEXT,
                    vivo_model_frequencies TEXT,
                    vivo_model_counts_json TEXT,
                    is_poco_mentioned INTEGER,
                    poco_word_freq INTEGER,
                    poco_models TEXT,
                    poco_model_frequencies TEXT,
                    poco_model_counts_json TEXT,
                    is_oppo_mentioned INTEGER,
                    oppo_word_freq INTEGER,
                    oppo_models TEXT,
                    oppo_model_frequencies TEXT,
                    oppo_model_counts_json TEXT,
                    is_oneplus_mentioned INTEGER,
                    oneplus_word_freq INTEGER,
                    oneplus_models TEXT,
                    oneplus_model_frequencies TEXT,
                    oneplus_model_counts_json TEXT,
                    is_realme_mentioned INTEGER,
                    realme_word_freq INTEGER,
                    realme_models TEXT,
                    realme_model_frequencies TEXT,
                    realme_model_counts_json TEXT,
                    full_content TEXT,
                    content_length INTEGER,
                    error_message TEXT,
                    scraped_at TIMESTAMP
                )
            """)
            conn.commit()

    def get_completed_urls(self) -> Set[str]:
        with self._get_connection() as conn:
            cursor = conn.execute("SELECT url FROM crawl_results")
            return {row[0] for row in cursor.fetchall()}

    def save_batch(self, records: List[Dict]):
        if not records:
            return
        with self._get_connection() as conn:
            conn.executemany("""
                INSERT OR REPLACE INTO crawl_results (
                    url, source_type, subtype, domain, citations_latest, citations_change,
                    avg_position, citations_date_range, status, page_title,
                    is_motorola_mentioned, motorola_word_freq, motorola_models, motorola_model_frequencies, motorola_model_counts_json,
                    is_samsung_mentioned, samsung_word_freq, samsung_models, samsung_model_frequencies, samsung_model_counts_json,
                    is_vivo_mentioned, vivo_word_freq, vivo_models, vivo_model_frequencies, vivo_model_counts_json,
                    is_poco_mentioned, poco_word_freq, poco_models, poco_model_frequencies, poco_model_counts_json,
                    is_oppo_mentioned, oppo_word_freq, oppo_models, oppo_model_frequencies, oppo_model_counts_json,
                    is_oneplus_mentioned, oneplus_word_freq, oneplus_models, oneplus_model_frequencies, oneplus_model_counts_json,
                    is_realme_mentioned, realme_word_freq, realme_models, realme_model_frequencies, realme_model_counts_json,
                    full_content, content_length, error_message, scraped_at
                ) VALUES (
                    :url, :source_type, :subtype, :domain, :citations_latest, :citations_change,
                    :avg_position, :citations_date_range, :status, :page_title,
                    :is_motorola_mentioned, :motorola_word_freq, :motorola_models, :motorola_model_frequencies, :motorola_model_counts_json,
                    :is_samsung_mentioned, :samsung_word_freq, :samsung_models, :samsung_model_frequencies, :samsung_model_counts_json,
                    :is_vivo_mentioned, :vivo_word_freq, :vivo_models, :vivo_model_frequencies, :vivo_model_counts_json,
                    :is_poco_mentioned, :poco_word_freq, :poco_models, :poco_model_frequencies, :poco_model_counts_json,
                    :is_oppo_mentioned, :oppo_word_freq, :oppo_models, :oppo_model_frequencies, :oppo_model_counts_json,
                    :is_oneplus_mentioned, :oneplus_word_freq, :oneplus_models, :oneplus_model_frequencies, :oneplus_model_counts_json,
                    :is_realme_mentioned, :realme_word_freq, :realme_models, :realme_model_frequencies, :realme_model_counts_json,
                    :full_content, :content_length, :error_message, :scraped_at
                )
            """, records)
            conn.commit()

    def get_stats(self) -> Dict:
        with self._get_connection() as conn:
            total = conn.execute("SELECT COUNT(*) FROM crawl_results").fetchone()[0]
            success = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status LIKE 'Success%'").fetchone()[0]
            failed = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status NOT LIKE 'Success%'").fetchone()[0]
            
            brand_hits = {}
            for b in BRANDS:
                col = f"is_{b.lower()}_mentioned"
                cnt = conn.execute(f"SELECT COUNT(*) FROM crawl_results WHERE {col} = 1").fetchone()[0]
                brand_hits[b] = cnt

            return {
                "total": total,
                "success": success,
                "failed": failed,
                "brand_hits": brand_hits,
            }


async def fetch_url(
    session: AsyncSession,
    url: str,
    meta: Dict,
    semaphore: asyncio.Semaphore,
    timeout: int = 12,
) -> Dict:
    async with semaphore:
        domain = urlparse(url).netloc
        record = {
            "url": url,
            "source_type": meta.get("Type", ""),
            "subtype": meta.get("Subtype", ""),
            "domain": domain,
            "citations_latest": meta.get("Citations (October 31, 2026)", 0),
            "citations_change": meta.get("Citations (Change)", 0),
            "avg_position": meta.get("Avg. Position (October 31, 2026)", 0.0),
            "citations_date_range": meta.get("Citations (Date Range)", 0),
            "status": "Pending",
            "page_title": "",
            "full_content": "",
            "content_length": 0,
            "error_message": "",
            "scraped_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        # Initialize brand columns
        for b in BRANDS:
            b_l = b.lower()
            record[f"is_{b_l}_mentioned"] = 0
            record[f"{b_l}_word_freq"] = 0
            record[f"{b_l}_models"] = ""
            record[f"{b_l}_model_frequencies"] = ""
            record[f"{b_l}_model_counts_json"] = "{}"

        try:
            resp = await session.get(url, timeout=timeout)
            record["status"] = f"Success ({resp.status_code})"

            if resp.status_code == 200:
                html = resp.text
                if "Please enable cookies" in html or "Sorry, you have been blocked" in html:
                    record["status"] = "Failed (Cloudflare Block)"
                    record["error_message"] = "Cloudflare challenge page detected"
                    return record

                soup = BeautifulSoup(html, "html.parser")
                record["page_title"] = soup.title.string.strip() if soup.title and soup.title.string else ""

                for element in soup(["script", "style", "nav", "footer", "noscript", "svg", "header"]):
                    element.decompose()

                raw_text = soup.get_text(separator=" ", strip=True)
                clean_text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", raw_text)

                record["full_content"] = clean_text
                record["content_length"] = len(clean_text)

                # Multi-brand extraction
                brand_data = MultiBrandModelExtractor.extract_all(clean_text, record["page_title"])
                for b in BRANDS:
                    b_l = b.lower()
                    b_info = brand_data[b]
                    record[f"is_{b_l}_mentioned"] = b_info["mentioned"]
                    record[f"{b_l}_word_freq"] = b_info["word_freq"]
                    record[f"{b_l}_models"] = b_info["models"]
                    record[f"{b_l}_model_frequencies"] = b_info["model_frequencies"]
                    record[f"{b_l}_model_counts_json"] = json.dumps(b_info["model_counts_dict"])

            else:
                record["status"] = f"HTTP {resp.status_code}"
                record["error_message"] = f"HTTP response status {resp.status_code}"

        except asyncio.TimeoutError:
            record["status"] = "Failed (Timeout)"
            record["error_message"] = f"Request timed out after {timeout}s"
        except Exception as e:
            record["status"] = "Failed (Error)"
            record["error_message"] = str(e)[:250]

        return record


def warm_start_from_cache(db: IndiaOctDB, df: pd.DataFrame) -> int:
    """Pre-populate URLs that have valid scraped content in previous databases."""
    completed = db.get_completed_urls()
    unscraped_urls = set(df["Source"].dropna()) - completed
    if not unscraped_urls:
        return 0

    cached_records = {}
    prior_dbs = ["crawl_mentions.db", "australia_mentions.db", "australia_oct15_mentions.db"]

    for pdb_name in prior_dbs:
        pdb_path = os.path.join(OUTPUT_DIR, pdb_name)
        if not os.path.exists(pdb_path):
            continue
        try:
            conn = sqlite3.connect(pdb_path)
            conn.row_factory = sqlite3.Row
            cur = conn.cursor()
            cur.execute("""
                SELECT url, page_title, full_content, content_length
                FROM crawl_results
                WHERE full_content IS NOT NULL AND length(full_content) > 100
            """)
            for row in cur.fetchall():
                u = row["url"]
                if u in unscraped_urls and u not in cached_records:
                    cached_records[u] = {
                        "page_title": row["page_title"] or "",
                        "full_content": row["full_content"] or "",
                        "content_length": row["content_length"] or len(row["full_content"] or ""),
                    }
            conn.close()
        except Exception as e:
            console.log(f"[yellow]Warning inspecting {pdb_name}: {e}[/yellow]")

    if not cached_records:
        return 0

    console.log(f"[green]Found {len(cached_records):,} previously scraped URLs in local cache. Ingesting...[/green]")
    meta_by_url = df.set_index("Source").to_dict("index")

    batch = []
    for url, cache_info in cached_records.items():
        meta = meta_by_url.get(url, {})
        domain = urlparse(url).netloc
        text = cache_info["full_content"]
        title = cache_info["page_title"]

        brand_data = MultiBrandModelExtractor.extract_all(text, title)

        rec = {
            "url": url,
            "source_type": meta.get("Type", ""),
            "subtype": meta.get("Subtype", ""),
            "domain": domain,
            "citations_latest": meta.get("Citations (October 31, 2026)", 0),
            "citations_change": meta.get("Citations (Change)", 0),
            "avg_position": meta.get("Avg. Position (October 31, 2026)", 0.0),
            "citations_date_range": meta.get("Citations (Date Range)", 0),
            "status": "Success (Cached)",
            "page_title": title,
            "full_content": text,
            "content_length": cache_info["content_length"],
            "error_message": "",
            "scraped_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        for b in BRANDS:
            b_l = b.lower()
            b_info = brand_data[b]
            rec[f"is_{b_l}_mentioned"] = b_info["mentioned"]
            rec[f"{b_l}_word_freq"] = b_info["word_freq"]
            rec[f"{b_l}_models"] = b_info["models"]
            rec[f"{b_l}_model_frequencies"] = b_info["model_frequencies"]
            rec[f"{b_l}_model_counts_json"] = json.dumps(b_info["model_counts_dict"])

        batch.append(rec)
        if len(batch) >= 500:
            db.save_batch(batch)
            batch = []

    if batch:
        db.save_batch(batch)

    console.log(f"[bold green]Successfully warmed {len(cached_records):,} URLs from cache![/bold green]")
    return len(cached_records)


async def run_crawler(
    input_csv: str = DEFAULT_INPUT_CSV,
    db_path: str = DEFAULT_DB_PATH,
    concurrency: int = 35,
    timeout: int = 12,
    batch_size: int = 50,
    limit: Optional[int] = None,
):
    """Main crawler loop with batch persistence and real-time logging."""
    if not os.path.exists(input_csv):
        raise FileNotFoundError(f"Input file not found: {input_csv}")

    df = pd.read_csv(input_csv)
    # Fill NA
    for col in ["Citations (October 31, 2026)", "Citations (Change)", "Citations (Date Range)"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    if "Avg. Position (October 31, 2026)" in df.columns:
        df["Avg. Position (October 31, 2026)"] = pd.to_numeric(df["Avg. Position (October 31, 2026)"], errors="coerce").fillna(0.0)

    db = IndiaOctDB(db_path)

    # Step 1: Warm start from previous DB caches
    warm_start_from_cache(db, df)

    completed = db.get_completed_urls()
    urls_to_crawl = []
    meta_by_url = {}

    for _, row in df.iterrows():
        url = row["Source"]
        if pd.isna(url):
            continue
        meta_by_url[url] = row.to_dict()
        if url not in completed:
            urls_to_crawl.append(url)

    if limit:
        urls_to_crawl = urls_to_crawl[:limit]

    total_crawl = len(urls_to_crawl)
    stats = db.get_stats()
    console.print(f"\n[bold blue]Dataset Total URLs:[/bold blue] {len(df):,}")
    console.print(f"[bold green]Already Completed in DB:[/bold green] {stats['total']:,}")
    console.print(f"[bold yellow]Remaining URLs to Scrape:[/bold yellow] {total_crawl:,}\n")

    if total_crawl == 0:
        console.print("[bold green]All URLs already scraped in DB! Skipping crawl.[/bold green]")
        return

    semaphore = asyncio.Semaphore(concurrency)
    session = AsyncSession(impersonate="chrome124", headers=HEADERS)

    start_time = time.time()
    processed_count = 0

    try:
        for i in range(0, total_crawl, batch_size):
            batch_urls = urls_to_crawl[i : i + batch_size]
            tasks = [
                fetch_url(session, u, meta_by_url.get(u, {}), semaphore, timeout=timeout)
                for u in batch_urls
            ]

            results = await asyncio.gather(*tasks, return_exceptions=True)
            valid_records = []
            for res in results:
                if isinstance(res, dict):
                    valid_records.append(res)
                else:
                    console.log(f"[red]Task exception: {res}[/red]")

            db.save_batch(valid_records)
            processed_count += len(valid_records)

            elapsed = time.time() - start_time
            rate = processed_count / elapsed if elapsed > 0 else 0
            eta_sec = (total_crawl - processed_count) / rate if rate > 0 else 0
            eta_min = eta_sec / 60

            current_stats = db.get_stats()
            hits_str = " | ".join(f"{b[:4]}: {cnt}" for b, cnt in current_stats["brand_hits"].items())
            console.print(
                f"[cyan]Progress: {processed_count:,}/{total_crawl:,} ({processed_count/total_crawl*100:.1f}%) | "
                f"Rate: {rate:.1f} URLs/s | ETA: {eta_min:.1f}m | "
                f"DB Total: {current_stats['total']:,} (Success: {current_stats['success']:,})[/cyan]\n"
                f"  [dim]Brands: {hits_str}[/dim]"
            )

    finally:
        await session.close()
        console.print("\n[bold green]Crawl cycle finished.[/bold green]")


XML_INVALID_RE = re.compile(r"[^\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")

def sanitize_xml(val) -> str:
    if val is None:
        return ""
    return XML_INVALID_RE.sub("", str(val))


def export_excel_report(db_path: str = DEFAULT_DB_PATH, output_excel: str = DEFAULT_EXCEL_PATH):
    """Exports SQLite crawl results to a high-end styled Excel report."""
    console.print(f"\n[bold blue]Loading data from SQLite ({db_path}) for Excel generation...[/bold blue]")
    conn = sqlite3.connect(db_path)
    df = pd.read_sql_query("SELECT * FROM crawl_results", conn)
    conn.close()

    if df.empty:
        console.print("[red]Database is empty! Nothing to export.[/red]")
        return

    console.print(f"[green]Retrieved {len(df):,} records. Generating styled Excel report...[/green]")

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Styles
    navy_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    dark_gray_fill = PatternFill(start_color="2F3542", end_color="2F3542", fill_type="solid")
    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    light_blue_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    accent_green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    accent_gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

    font_title = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    font_section = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_sub_header = Font(name="Calibri", size=11, bold=True, color="1F4E79")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11)
    font_green = Font(name="Calibri", size=11, bold=True, color="276A3C")
    font_gray = Font(name="Calibri", size=11, color="7F7F7F")

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # -------------------------------------------------------------
    # TAB 1: EXECUTIVE SUMMARY
    # -------------------------------------------------------------
    ws_sum = wb.create_sheet(title="Executive Summary")
    ws_sum.views.sheetView[0].showGridLines = True

    # Title Banner
    ws_sum.merge_cells("A1:G1")
    title_cell = ws_sum["A1"]
    title_cell.value = "India Smartphone Brand & Model Intelligence Dashboard (October 2026)"
    title_cell.font = font_title
    title_cell.fill = navy_fill
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 40

    # High-level KPIs
    total_urls = len(df)
    success_urls = len(df[df["status"].str.startswith("Success")])
    total_citations = int(df["citations_latest"].sum())
    success_rate = (success_urls / total_urls * 100) if total_urls > 0 else 0

    ws_sum["A3"] = "Dataset High-Level Metrics"
    ws_sum["A3"].font = font_section
    ws_sum["A3"].fill = header_fill
    ws_sum.merge_cells("A3:B3")

    kpis = [
        ("Total Source URLs in Dataset", f"{total_urls:,}"),
        ("Successfully Scraped URLs", f"{success_urls:,}"),
        ("Scrape Success Rate", f"{success_rate:.1f}%"),
        ("Total October Citations", f"{total_citations:,}"),
        ("Report Generation Timestamp", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]

    for idx, (label, val) in enumerate(kpis, start=4):
        ws_sum[f"A{idx}"] = label
        ws_sum[f"A{idx}"].font = font_bold
        ws_sum[f"A{idx}"].border = thin_border
        ws_sum[f"B{idx}"] = val
        ws_sum[f"B{idx}"].font = font_regular
        ws_sum[f"B{idx}"].alignment = Alignment(horizontal="right")
        ws_sum[f"B{idx}"].border = thin_border

    # Brand Performance Table
    ws_sum["D3"] = "Brand Performance & Share of Voice Overview"
    ws_sum["D3"].font = font_section
    ws_sum["D3"].fill = header_fill
    ws_sum.merge_cells("D3:I3")

    brand_cols = [
        "Brand Name",
        "URLs Mentioning Brand",
        "Share of URLs (%)",
        "Total Brand Word Mentions",
        "Total Model Mentions",
        "Unique Models Detected",
    ]

    for col_idx, b_col in enumerate(brand_cols, start=4):
        cell = ws_sum.cell(row=4, column=col_idx, value=b_col)
        cell.font = font_header
        cell.fill = dark_gray_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    brand_model_counts = {}

    for row_idx, brand in enumerate(BRANDS, start=5):
        b_l = brand.lower()
        urls_with_brand = int(df[f"is_{b_l}_mentioned"].sum())
        share_pct = (urls_with_brand / total_urls * 100) if total_urls > 0 else 0
        total_word_freq = int(df[f"{b_l}_word_freq"].sum())

        # Aggregate model counts
        all_models_counter = Counter()
        for j_str in df[f"{b_l}_model_counts_json"].dropna():
            try:
                c_dict = json.loads(j_str)
                all_models_counter.update(c_dict)
            except Exception:
                pass

        brand_model_counts[brand] = all_models_counter
        total_model_mentions = sum(all_models_counter.values())
        unique_models = len(all_models_counter)

        row_vals = [
            brand,
            f"{urls_with_brand:,}",
            f"{share_pct:.1f}%",
            f"{total_word_freq:,}",
            f"{total_model_mentions:,}",
            f"{unique_models:,}",
        ]

        for col_idx, val in enumerate(row_vals, start=4):
            c = ws_sum.cell(row=row_idx, column=col_idx, value=val)
            c.font = font_bold if col_idx == 4 else font_regular
            c.alignment = Alignment(horizontal="left" if col_idx == 4 else "right")
            c.border = thin_border

    # Top Models per Brand
    start_row = 14
    ws_sum.cell(row=start_row, column=1, value="Top Smartphone Models by Total Mention Frequency").font = font_title
    ws_sum.cell(row=start_row, column=1).fill = navy_fill
    ws_sum.merge_cells(f"A{start_row}:G{start_row}")
    ws_sum.row_dimensions[start_row].height = 28

    curr_r = start_row + 2
    for brand in BRANDS:
        ws_sum.cell(row=curr_r, column=1, value=f"{brand} - Top Models Leaderboard").font = font_section
        ws_sum.cell(row=curr_r, column=1).fill = header_fill
        ws_sum.merge_cells(f"A{curr_r}:D{curr_r}")
        curr_r += 1

        headers = ["Rank", "Model Name", "Total Mentions on Scraped Pages", "% of Brand Mentions"]
        for c_idx, h_text in enumerate(headers, start=1):
            hc = ws_sum.cell(row=curr_r, column=c_idx, value=h_text)
            hc.font = font_header
            hc.fill = dark_gray_fill
            hc.alignment = Alignment(horizontal="center")
            hc.border = thin_border
        curr_r += 1

        c_counter = brand_model_counts.get(brand, Counter())
        top_10 = c_counter.most_common(10)
        brand_tot = sum(c_counter.values())

        if top_10:
            for rank, (m_name, count) in enumerate(top_10, start=1):
                clean_m_name = sanitize_xml(m_name)
                pct = (count / brand_tot * 100) if brand_tot > 0 else 0
                ws_sum.cell(row=curr_r, column=1, value=rank).alignment = Alignment(horizontal="center")
                ws_sum.cell(row=curr_r, column=2, value=clean_m_name).alignment = Alignment(horizontal="left")
                ws_sum.cell(row=curr_r, column=3, value=f"{count:,}").alignment = Alignment(horizontal="right")
                ws_sum.cell(row=curr_r, column=4, value=f"{pct:.1f}%").alignment = Alignment(horizontal="right")
                for c_idx in range(1, 5):
                    ws_sum.cell(row=curr_r, column=c_idx).border = thin_border
                    ws_sum.cell(row=curr_r, column=c_idx).font = font_regular
                curr_r += 1
        else:
            ws_sum.cell(row=curr_r, column=1, value="No specific models detected").font = font_gray
            ws_sum.merge_cells(f"A{curr_r}:D{curr_r}")
            curr_r += 1

        curr_r += 1

    # Static widths for Summary
    sum_widths = {"A": 32, "B": 24, "C": 18, "D": 26, "E": 24, "F": 22, "G": 22, "H": 22, "I": 22}
    for col_letter, width in sum_widths.items():
        ws_sum.column_dimensions[col_letter].width = width

    # -------------------------------------------------------------
    # TAB 2: ALL URLS & MENTIONS
    # -------------------------------------------------------------
    console.print("[green]Building 'All URLs & Mentions' detailed worksheet...[/green]")
    ws_all = wb.create_sheet(title="All URLs & Mentions")
    ws_all.views.sheetView[0].showGridLines = True

    # Column Schema
    columns = [
        ("Source URL", 45),
        ("Type", 16),
        ("Subtype", 18),
        ("Citations (Oct 31, 2026)", 16),
        ("Citations (Change)", 15),
        ("Avg. Position", 14),
        ("Citations (Date Range)", 16),
        ("Domain", 22),
        ("Status", 16),
        ("Page Title", 35),
    ]

    for b in BRANDS:
        columns.extend([
            (f"{b} Mentioned", 14),
            (f"{b} Word Count", 14),
            (f"{b} Models Detected", 35),
            (f"{b} Model Frequencies", 40),
        ])

    columns.extend([
        ("Full Extracted Content (Sanitized)", 50),
        ("Content Length", 14),
        ("Scraped At", 18),
    ])

    # Header Row
    ws_all.row_dimensions[1].height = 30
    for col_idx, (col_name, col_width) in enumerate(columns, start=1):
        cell = ws_all.cell(row=1, column=col_idx, value=col_name)
        cell.font = font_header
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws_all.column_dimensions[col_letter].width = col_width

    # Write Data Rows
    brand_cols_map = {}
    for b in BRANDS:
        b_l = b.lower()
        brand_cols_map[b] = {
            "is": f"is_{b_l}_mentioned",
            "freq": f"{b_l}_word_freq",
            "models": f"{b_l}_models",
            "m_freq": f"{b_l}_model_frequencies",
        }

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        row_dict = row._asdict()

        # Sanitize full text and enforce 32,000 char Excel limit
        raw_content = row_dict.get("full_content") or ""
        clean_content = sanitize_xml(raw_content)
        if len(clean_content) > 32000:
            clean_content = clean_content[:32000] + "... [TRUNCATED FOR EXCEL CELL LIMIT]"

        row_vals = [
            sanitize_xml(row_dict.get("url", "")),
            sanitize_xml(row_dict.get("source_type", "")),
            sanitize_xml(row_dict.get("subtype", "")),
            row_dict.get("citations_latest", 0),
            row_dict.get("citations_change", 0),
            round(float(row_dict.get("avg_position", 0.0) or 0.0), 2),
            row_dict.get("citations_date_range", 0),
            sanitize_xml(row_dict.get("domain", "")),
            sanitize_xml(row_dict.get("status", "")),
            sanitize_xml(row_dict.get("page_title", "")),
        ]

        for b in BRANDS:
            m = brand_cols_map[b]
            is_m = "Yes" if row_dict.get(m["is"], 0) == 1 else "No"
            w_cnt = row_dict.get(m["freq"], 0)
            models = sanitize_xml(row_dict.get(m["models"], "") or "")
            m_freq = sanitize_xml(row_dict.get(m["m_freq"], "") or "")
            row_vals.extend([is_m, w_cnt, models, m_freq])

        row_vals.extend([
            clean_content,
            row_dict.get("content_length", 0),
            str(row_dict.get("scraped_at", "")),
        ])

        for col_idx, val in enumerate(row_vals, start=1):
            if isinstance(val, str):
                val = sanitize_xml(val)
            c = ws_all.cell(row=row_idx, column=col_idx, value=val)
            c.border = thin_border
            c.font = font_regular

            # Yes/No styling
            if val == "Yes":
                c.fill = accent_green_fill
                c.font = font_green
                c.alignment = Alignment(horizontal="center")
            elif val == "No":
                c.fill = accent_gray_fill
                c.font = font_gray
                c.alignment = Alignment(horizontal="center")
            elif col_idx in (4, 5, 6, 7, 12, 16, 20, 24, 28, 32, 36, 40):  # numeric columns
                c.alignment = Alignment(horizontal="right")

    # Freeze header & URL column, enable auto-filter
    ws_all.freeze_panes = "B2"
    ws_all.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(df) + 1}"

    console.print(f"[bold green]Saving workbook to {output_excel}...[/bold green]")
    wb.save(output_excel)
    console.print(f"[bold green]Excel report successfully generated: {output_excel} ({os.path.getsize(output_excel) / (1024*1024):.2f} MB)[/bold green]")


def main():
    parser = argparse.ArgumentParser(description="India Smartphone Brand Mentions Pipeline")
    parser.add_argument("--crawl", action="store_true", help="Run web crawler")
    parser.add_argument("--export", action="store_true", help="Export Excel report")
    parser.add_argument("--warm-only", action="store_true", help="Only run cache warm-start")
    parser.add_argument("--concurrency", type=int, default=35, help="Concurrent crawl workers")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of URLs to crawl")
    parser.add_argument("--input", type=str, default=DEFAULT_INPUT_CSV, help="Input CSV path")
    parser.add_argument("--db", type=str, default=DEFAULT_DB_PATH, help="SQLite DB path")
    parser.add_argument("--output", type=str, default=DEFAULT_EXCEL_PATH, help="Output Excel path")

    args = parser.parse_args()

    if args.warm_only:
        db = IndiaOctDB(args.db)
        df = pd.read_csv(args.input)
        warm_start_from_cache(db, df)
        return

    if args.crawl:
        asyncio.run(
            run_crawler(
                input_csv=args.input,
                db_path=args.db,
                concurrency=args.concurrency,
                limit=args.limit,
            )
        )

    if args.export:
        export_excel_report(db_path=args.db, output_excel=args.output)

    if not args.crawl and not args.export and not args.warm_only:
        # Default: run crawl then export
        asyncio.run(
            run_crawler(
                input_csv=args.input,
                db_path=args.db,
                concurrency=args.concurrency,
                limit=args.limit,
            )
        )
        export_excel_report(db_path=args.db, output_excel=args.output)


if __name__ == "__main__":
    main()
