#!/usr/bin/env python3
"""
Scrape Brand Domains from SoV CSV and Detect Smartphone Model Mentions.

Reads input CSV (web/data/sov_input.csv), scrapes full website content for each unique domain
using curl_cffi Chrome TLS impersonation, extracts smartphone models and brand mentions for:
1. Motorola
2. Samsung
3. Apple / iPhone
4. Xiaomi / POCO / Redmi
5. Realme
6. OnePlus
7. Vivo / iQOO

Outputs formatted Excel workbook and CSV in web/output/.
"""

import argparse
import asyncio
import datetime
import os
import re
import sqlite3
import sys
from typing import Dict, List, Optional, Set, Tuple
from urllib.parse import urlparse

from bs4 import BeautifulSoup
from curl_cffi.requests import AsyncSession
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from rich.console import Console

HERE = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(HERE, "output")
DATA_DIR = os.path.join(HERE, "data")
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(DATA_DIR, exist_ok=True)

console = Console()

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-IN,en-US;q=0.9,en;q=0.8",
}


class PhoneModelExtractor:
    """High-precision regex and token extraction for top smartphone brands."""

    PATTERNS = {
        "motorola": [
            re.compile(r"\b(?:Motorola|Moto)\s+Edge\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Pro|Ultra|Fusion|Neo|Plus|\+|5G|Max))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+Razr\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Ultra|Plus|\+|5G|\(202\d\)|202\d|Fold))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+G\s*\d{1,2}[seg]?(?:\s+(?:Power|Stylus|Play|Fast|5G|4G))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+E\s*\d{1,2}[seg]?(?:\s+(?:Power|Play|5G|4G))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+G\s+(?:Power|Stylus|Play|Fast)(?:\s+5G)?\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola\s+)?ThinkPhone(?:\s+25)?\b", re.IGNORECASE),
            re.compile(r"\bMotorola\s+One\s+(?:Fusion|Action|Vision|Macro|Zoom|Hyper)?\b", re.IGNORECASE),
            re.compile(r"\b(?:Motorola|Moto)\s+Signature\b", re.IGNORECASE),
        ],
        "samsung": [
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|5G|4G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Z\s*(?:Fold|Flip)\s*\d*(?:\s*(?:Ultra|FE|5G|Retro))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?(?:Z\s*(?:Fold|Flip)\s*\d+)(?:\s*(?:Ultra|FE|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G|Prime|Core))*(?!\w)", re.IGNORECASE),
            re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Note\s*\d{1,2}(?:\s*(?:Ultra|Plus|\+|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bSamsung\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bSamsung\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "apple": [
            re.compile(r"\b(?:Apple\s+)?iPhone\s*(?:1[1-6]|[6-8]|X[SR]?|SE)(?:\s*(?:Pro\s*Max|Pro|Plus|Mini))*(?!\w)", re.IGNORECASE),
            re.compile(r"\biPhone\s+SE(?:\s*(?:\(202\d\)|202\d|3rd\s*Gen|4th\s*Gen))*\b", re.IGNORECASE),
            re.compile(r"\b(?:Apple\s+)?iPhone\s*\d{1,2}\b", re.IGNORECASE),
        ],
        "xiaomi": [
            re.compile(r"\b(?:Xiaomi|Mi)\s+(?:1[1-5]|MIX|Mix\s*Fold\s*\d?)(?:\s*(?:Ultra|Pro|Lite|Civi|5G|T))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRedmi\s+(?:Note\s*)?\d{1,2}[A-Za-z]?(?:\s*(?:Pro\s*\+|Pro|Plus|Prime|Max|5G|4G|C|A))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bPOCO\s+[FMXC]\d{1,2}(?:\s*(?:Pro|GT|Neo|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRedmi\s+[A-Z]\d{1,2}(?:\s*(?:5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "realme": [
            re.compile(r"\bRealme\s+GT\s*(?:\d{1,2}|Neo\s*\d*|Master)?(?:\s*(?:Pro|Ultra|Explorer|T|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+\d{1,2}(?:\s*(?:Pro\s*\+|Pro|Plus|5G|4G|x))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+Narzo\s*(?:\d{1,2}|N\d{1,2})?(?:\s*(?:Pro|5G|4G|x|Prime))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bRealme\s+[CP]\d{1,2}(?:\s*(?:Pro|5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "oneplus": [
            re.compile(r"\bOnePlus\s*(?:1[0-3]|[7-9])(?:\s*(?:Pro|R|T|RT))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bOnePlus\s+Open\b", re.IGNORECASE),
            re.compile(r"\bOnePlus\s+Nord(?:\s*(?:CE\s*\d*|N\d{1,3}|\d{1,2}))(?:\s*(?:Lite|Core|5G|4G))*(?!\w)", re.IGNORECASE),
        ],
        "vivo": [
            re.compile(r"\bVivo\s+X\s*(?:100|90|80|70|60|Fold\s*\d?|Flip)(?:\s*(?:Pro\s*\+|Pro|Plus|Ultra|5G))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bVivo\s+V\s*\d{1,2}(?:\s*(?:Pro|Plus|5G|4G|e))*(?!\w)", re.IGNORECASE),
            re.compile(r"\bVivo\s+[TY]\s*\d{1,3}(?:\s*(?:Pro|5G|4G|x))*(?!\w)", re.IGNORECASE),
            re.compile(r"\biQOO\s*(?:1[1-3]|[7-9]|Neo\s*\d*|Z\s*\d*)(?:\s*(?:Pro|Turbo|Legend|5G|x))*(?!\w)", re.IGNORECASE),
        ],
    }

    BRAND_KEYWORDS = {
        "motorola": [r"\bmotorola\b", r"\bmoto\b"],
        "samsung": [r"\bsamsung\b", r"\bgalaxy\b"],
        "apple": [r"\bapple\b", r"\biphone\b", r"\bios\b"],
        "xiaomi": [r"\bxiaomi\b", r"\bredmi\b", r"\bpoco\b", r"\bmi\b"],
        "realme": [r"\brealme\b", r"\bnarzo\b"],
        "oneplus": [r"\boneplus\b", r"\b1\+"],
        "vivo": [r"\bvivo\b", r"\biqoo\b"],
    }

    @staticmethod
    def _prune_substrings(models: List[str]) -> List[str]:
        if not models:
            return []
        sorted_models = sorted(models, key=lambda s: len(s), reverse=True)
        result = []
        for m in sorted_models:
            is_sub = False
            for kept in result:
                if m.lower() in kept.lower() and m.lower() != kept.lower():
                    is_sub = True
                    break
            if not is_sub:
                result.append(m)
        return sorted(result)

    @classmethod
    def extract_brand(cls, text: str, brand: str) -> Tuple[bool, List[str], str]:
        """Returns (is_mentioned, list_of_models, formatted_summary_string)."""
        if not text:
            return False, [], "No"

        # Check broad mention
        keywords = cls.BRAND_KEYWORDS.get(brand, [rf"\b{brand}\b"])
        is_broad = any(re.search(kw, text, re.IGNORECASE) for kw in keywords)

        found_models: Set[str] = set()
        for pat in cls.PATTERNS.get(brand, []):
            for m in pat.finditer(text):
                val = " ".join(m.group(0).split())
                if len(val) > 2:
                    found_models.add(val)

        pruned = cls._prune_substrings(list(found_models))
        is_mentioned = is_broad or bool(pruned)

        if not is_mentioned:
            summary = "No"
        elif pruned:
            summary = f"Yes: {', '.join(pruned)}"
        else:
            summary = f"Yes (Brand mention only)"

        return is_mentioned, pruned, summary

    @classmethod
    def extract_all(cls, text: str, title: str = "") -> Dict:
        full_text = f"{title}\n{text}" if title else text
        res = {}
        for brand in ["motorola", "samsung", "apple", "xiaomi", "realme", "oneplus", "vivo"]:
            is_m, models, summary = cls.extract_brand(full_text, brand)
            res[brand] = {
                "mentioned": is_m,
                "models": models,
                "summary": summary,
            }
        return res


class SoVCheckpointDB:
    def __init__(self, db_path: str = os.path.join(OUTPUT_DIR, "sov_scrape_mentions.db")):
        self.db_path = db_path
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._get_connection() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS scraped_domains (
                    domain TEXT PRIMARY KEY,
                    scraped_url TEXT,
                    status TEXT,
                    page_title TEXT,
                    full_content TEXT,
                    content_length INTEGER,
                    motorola_summary TEXT,
                    samsung_summary TEXT,
                    apple_summary TEXT,
                    xiaomi_summary TEXT,
                    realme_summary TEXT,
                    oneplus_summary TEXT,
                    vivo_summary TEXT,
                    error_message TEXT,
                    scraped_at TIMESTAMP
                )
            """)
            conn.commit()

    def get_completed_domains(self) -> Dict[str, Dict]:
        with self._get_connection() as conn:
            cursor = conn.execute("SELECT * FROM scraped_domains")
            return {row["domain"]: dict(row) for row in cursor.fetchall()}

    def save_batch(self, records: List[Dict]):
        if not records:
            return
        with self._get_connection() as conn:
            conn.executemany("""
                INSERT OR REPLACE INTO scraped_domains (
                    domain, scraped_url, status, page_title, full_content, content_length,
                    motorola_summary, samsung_summary, apple_summary, xiaomi_summary,
                    realme_summary, oneplus_summary, vivo_summary, error_message, scraped_at
                ) VALUES (
                    :domain, :scraped_url, :status, :page_title, :full_content, :content_length,
                    :motorola_summary, :samsung_summary, :apple_summary, :xiaomi_summary,
                    :realme_summary, :oneplus_summary, :vivo_summary, :error_message, :scraped_at
                )
            """, records)
            conn.commit()


async def fetch_domain(session: AsyncSession, sem: asyncio.Semaphore, domain: str) -> Dict:
    clean_domain = domain.strip().lower()
    clean_domain = re.sub(r"^https?://", "", clean_domain).rstrip("/")
    target_url = f"https://{clean_domain}"

    async with sem:
        try:
            r = await session.get(target_url, timeout=12, allow_redirects=True)
            if r.status_code != 200:
                # Try with www.
                if not clean_domain.startswith("www."):
                    alt_url = f"https://www.{clean_domain}"
                    r_alt = await session.get(alt_url, timeout=10, allow_redirects=True)
                    if r_alt.status_code == 200:
                        r = r_alt
                        target_url = alt_url

            if r.status_code != 200:
                return {
                    "domain": domain,
                    "scraped_url": target_url,
                    "status": "Failed",
                    "page_title": "",
                    "text": "",
                    "error": f"HTTP {r.status_code}",
                }

            html = r.text
            soup = BeautifulSoup(html, "html.parser")
            title = soup.title.string.strip() if soup.title and soup.title.string else ""

            for tag in soup(["script", "style", "nav", "footer", "noscript", "svg", "header"]):
                tag.decompose()

            text = soup.get_text(separator=" ", strip=True)
            # Remove excessive whitespace
            text = re.sub(r"\s+", " ", text).strip()

            return {
                "domain": domain,
                "scraped_url": target_url,
                "status": "Success",
                "page_title": title,
                "text": text,
                "error": "",
            }
        except Exception as e:
            err_str = str(e)
            # Fallback attempt on http if ssl fails
            if "SSL" in err_str or "certificate" in err_str.lower():
                try:
                    http_url = f"http://{clean_domain}"
                    r = await session.get(http_url, timeout=10, allow_redirects=True)
                    if r.status_code == 200:
                        soup = BeautifulSoup(r.text, "html.parser")
                        title = soup.title.string.strip() if soup.title and soup.title.string else ""
                        for tag in soup(["script", "style", "nav", "footer", "noscript", "svg", "header"]):
                            tag.decompose()
                        text = re.sub(r"\s+", " ", soup.get_text(separator=" ", strip=True)).strip()
                        return {
                            "domain": domain,
                            "scraped_url": http_url,
                            "status": "Success",
                            "page_title": title,
                            "text": text,
                            "error": "",
                        }
                except Exception:
                    pass

            return {
                "domain": domain,
                "scraped_url": target_url,
                "status": "Failed",
                "page_title": "",
                "text": "",
                "error": err_str[:150],
            }


def build_excel_report(df: pd.DataFrame, output_path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Scraped Mentions"

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    yes_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    no_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )

    columns = [
        ("SoV Rank", "SoV Rank"),
        ("Brand - URL", "Brand - URL"),
        ("Brand - Label", "Brand - Label"),
        ("Share of Voice", "Share of Voice"),
        ("Scrape Status", "Scrape Status"),
        ("Page Title", "Page Title"),
        ("Full Scraped Content", "Scraped Content"),
        ("Motorola Mentioned (Models)", "Motorola"),
        ("Samsung Mentioned (Models)", "Samsung"),
        ("Apple / iPhone Mentioned (Models)", "Apple"),
        ("Xiaomi / POCO Mentioned (Models)", "Xiaomi"),
        ("Realme Mentioned (Models)", "Realme"),
        ("OnePlus Mentioned (Models)", "OnePlus"),
        ("Vivo / iQOO Mentioned (Models)", "Vivo"),
        ("Content Length (chars)", "Content Length"),
        ("Scraped At", "Scraped At"),
        ("Error Message", "Error Message"),
    ]

    ws.append([c[0] for c in columns])
    for col_idx in range(1, len(columns) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def sanitize(v):
        if v is None:
            return ""
        s = str(v)
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)

    brand_cols = [8, 9, 10, 11, 12, 13, 14]

    for _, row in df.iterrows():
        # Excel cell limit is 32767 chars
        content_snippet = sanitize(row.get("Scraped Content", ""))[:32000]

        row_vals = [
            int(row.get("SoV Rank", 0)),
            sanitize(row.get("Brand - URL")),
            sanitize(row.get("Brand - Label")),
            float(row.get("Share of Voice", 0.0)),
            sanitize(row.get("Scrape Status")),
            sanitize(row.get("Page Title")),
            content_snippet,
            sanitize(row.get("Motorola")),
            sanitize(row.get("Samsung")),
            sanitize(row.get("Apple")),
            sanitize(row.get("Xiaomi")),
            sanitize(row.get("Realme")),
            sanitize(row.get("OnePlus")),
            sanitize(row.get("Vivo")),
            int(row.get("Content Length", 0)),
            sanitize(row.get("Scraped At")),
            sanitize(row.get("Error Message")),
        ]
        ws.append(row_vals)
        r_idx = ws.max_row

        for b_col in brand_cols:
            b_cell = ws.cell(row=r_idx, column=b_col)
            val = str(b_cell.value)
            if val.startswith("Yes"):
                b_cell.fill = yes_fill
            elif val == "No":
                b_cell.fill = no_fill

        for col_idx in range(1, len(columns) + 1):
            ws.cell(row=r_idx, column=col_idx).border = thin_border

    # Adjust column widths
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 30
    ws.column_dimensions["G"].width = 45  # Scraped Content
    ws.column_dimensions["H"].width = 35  # Motorola
    ws.column_dimensions["I"].width = 35  # Samsung
    ws.column_dimensions["J"].width = 35  # Apple
    ws.column_dimensions["K"].width = 35  # Xiaomi
    ws.column_dimensions["L"].width = 35  # Realme
    ws.column_dimensions["M"].width = 35  # OnePlus
    ws.column_dimensions["N"].width = 35  # Vivo
    ws.column_dimensions["O"].width = 16
    ws.column_dimensions["P"].width = 20
    ws.column_dimensions["Q"].width = 25

    # Freeze top row
    ws.freeze_panes = "A2"

    wb.save(output_path)
    console.print(f"[bold green]✓ Excel report successfully generated:[/bold green] {output_path}")


async def main():
    parser = argparse.ArgumentParser(description="Scrape Brand URLs and detect phone models")
    parser.add_argument("--csv", default=os.path.join(DATA_DIR, "sov_input.csv"), help="Path to input CSV")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of rows from input CSV")
    parser.add_argument("--concurrency", type=int, default=20, help="Async scraping concurrency")
    args = parser.parse_args()

    df_input = pd.read_csv(args.csv)
    if args.limit:
        df_input = df_input.head(args.limit)

    console.print(f"[bold cyan]Input rows to process:[/bold cyan] {len(df_input)}")
    unique_domains = df_input["Brand - URL"].dropna().unique().tolist()
    console.print(f"[bold cyan]Unique domains to scrape:[/bold cyan] {len(unique_domains)}")

    db = SoVCheckpointDB()
    completed_domains = db.get_completed_domains()
    console.print(f"[bold green]Already scraped in DB:[/bold green] {len(completed_domains)}")

    domains_to_fetch = [d for d in unique_domains if d not in completed_domains]
    console.print(f"[bold yellow]Domains remaining to scrape:[/bold yellow] {len(domains_to_fetch)}")

    if domains_to_fetch:
        sem = asyncio.Semaphore(args.concurrency)
        batch_size = 50
        total_batches = (len(domains_to_fetch) + batch_size - 1) // batch_size

        async with AsyncSession(impersonate="chrome124", headers=HEADERS) as session:
            for b_idx in range(total_batches):
                batch = domains_to_fetch[b_idx * batch_size : (b_idx + 1) * batch_size]
                console.print(f"[blue]Scraping batch {b_idx + 1}/{total_batches} ({len(batch)} domains)...[/blue]")
                tasks = [fetch_domain(session, sem, d) for d in batch]
                results = await asyncio.gather(*tasks)

                db_records = []
                for res in results:
                    dom = res["domain"]
                    txt = res["text"]
                    title = res["page_title"]
                    status = res["status"]
                    err = res["error"]
                    now_str = datetime.datetime.now().isoformat()

                    if status == "Success":
                        extracted = PhoneModelExtractor.extract_all(txt, title)
                        db_records.append({
                            "domain": dom,
                            "scraped_url": res["scraped_url"],
                            "status": "Success",
                            "page_title": title,
                            "full_content": txt,
                            "content_length": len(txt),
                            "motorola_summary": extracted["motorola"]["summary"],
                            "samsung_summary": extracted["samsung"]["summary"],
                            "apple_summary": extracted["apple"]["summary"],
                            "xiaomi_summary": extracted["xiaomi"]["summary"],
                            "realme_summary": extracted["realme"]["summary"],
                            "oneplus_summary": extracted["oneplus"]["summary"],
                            "vivo_summary": extracted["vivo"]["summary"],
                            "error_message": "",
                            "scraped_at": now_str,
                        })
                    else:
                        db_records.append({
                            "domain": dom,
                            "scraped_url": res["scraped_url"],
                            "status": "Failed",
                            "page_title": "",
                            "full_content": "",
                            "content_length": 0,
                            "motorola_summary": "No",
                            "samsung_summary": "No",
                            "apple_summary": "No",
                            "xiaomi_summary": "No",
                            "realme_summary": "No",
                            "oneplus_summary": "No",
                            "vivo_summary": "No",
                            "error_message": err,
                            "scraped_at": now_str,
                        })

                db.save_batch(db_records)

    # Refresh completed cache
    completed_domains = db.get_completed_domains()

    # Build final mapped DataFrame for all rows in df_input
    output_rows = []
    for _, row in df_input.iterrows():
        dom = str(row["Brand - URL"]).strip()
        scraped_info = completed_domains.get(dom, {})

        output_rows.append({
            "SoV Rank": row.get("SoV Rank"),
            "Brand - URL": dom,
            "Brand - Label": row.get("Brand - Label"),
            "Share of Voice": row.get("Share of Voice"),
            "Scrape Status": scraped_info.get("status", "Pending"),
            "Page Title": scraped_info.get("page_title", ""),
            "Scraped Content": scraped_info.get("full_content", ""),
            "Motorola": scraped_info.get("motorola_summary", "No"),
            "Samsung": scraped_info.get("samsung_summary", "No"),
            "Apple": scraped_info.get("apple_summary", "No"),
            "Xiaomi": scraped_info.get("xiaomi_summary", "No"),
            "Realme": scraped_info.get("realme_summary", "No"),
            "OnePlus": scraped_info.get("oneplus_summary", "No"),
            "Vivo": scraped_info.get("vivo_summary", "No"),
            "Content Length": scraped_info.get("content_length", 0),
            "Scraped At": scraped_info.get("scraped_at", ""),
            "Error Message": scraped_info.get("error_message", ""),
        })

    df_out = pd.DataFrame(output_rows)

    csv_out_path = os.path.join(OUTPUT_DIR, "sov_brand_scraped_results.csv")
    excel_out_path = os.path.join(OUTPUT_DIR, "sov_brand_scraped_results.xlsx")

    df_out.to_csv(csv_out_path, index=False)
    console.print(f"[bold green]✓ CSV report successfully saved:[/bold green] {csv_out_path}")

    build_excel_report(df_out, excel_out_path)


if __name__ == "__main__":
    asyncio.run(main())
