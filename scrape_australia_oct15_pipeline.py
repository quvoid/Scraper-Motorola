#!/usr/bin/env python3
"""
High-Throughput Mobile Mentions Pipeline for Australia Dataset (October 15, 2026).
Scrapes 4,443 URLs using Chrome TLS impersonation, extracts Samsung & Motorola
mentions, models, and full page content, stores in SQLite, and generates
a styled Excel workbook with executive dashboards.
"""

import argparse
import asyncio
import datetime
import os
import re
import sqlite3
import sys
from typing import Dict, List, Optional, Set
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

console = Console()

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-AU,en-US;q=0.9,en;q=0.8",
    "Referer": "https://www.google.com.au/",
}


class EnhancedPhoneModelExtractor:
    """High-precision regex and token extraction for Samsung and Motorola smartphone models (Updated Oct 2026)."""

    SAMSUNG_PATTERNS = [
        # Galaxy S series: S26 Ultra, S25 Ultra, S25 Edge, S24+, S24 FE, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|Edge|5G|4G))*(?!\w)", re.IGNORECASE),
        # Galaxy Z Fold & Flip series: Z Fold 8 Ultra, Z Fold 8, Z Flip 8, Z Fold 7, Z Flip 7, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Z\s*(?:Fold|Flip)\s*\d*(?:\s*(?:Ultra|FE|5G|Retro))*(?!\w)", re.IGNORECASE),
        re.compile(r"\b(?:Samsung\s+)?(?:Z\s*(?:Fold|Flip)\s*\d+)(?:\s*(?:Ultra|FE|5G))*(?!\w)", re.IGNORECASE),
        # Galaxy XCover series: XCover7 Pro, XCover 6 Pro
        re.compile(r"\b(?:Samsung\s+)?(?:Galaxy\s+)?XCover\s*\d*(?:\s*(?:Pro|Plus|5G))*\b", re.IGNORECASE),
        # Galaxy A / M / F series: A57 5G, A56, A37, A36, A26, A17, A16, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G|Prime|Core))*(?!\w)", re.IGNORECASE),
        # Galaxy Note series
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Note\s*\d{1,2}(?:\s*(?:Ultra|Plus|\+|5G))*(?!\w)", re.IGNORECASE),
        # Explicit Samsung prefixed models
        re.compile(r"\bSamsung\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|Edge|5G))*(?!\w)", re.IGNORECASE),
        re.compile(r"\bSamsung\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G))*(?!\w)", re.IGNORECASE),
    ]

    MOTOROLA_PATTERNS = [
        # Edge series: Edge 70 Fusion, Edge 70, Edge 60 Pro, Edge 60 Fusion, Edge 50 Pro, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+Edge\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Pro|Ultra|Fusion|Neo|Plus|\+|5G))*\b", re.IGNORECASE),
        # Razr series: Razr Fold, Razr 70 Ultra, Razr 70, Razr 60 Ultra, Razr 60, Razr 50 Ultra, Razr+, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+Razr\s*(?:Fold|\d{1,2}|Plus|\+)?(?:\s+(?:Fold|Ultra|Plus|\+|5G|\(202\d\)|202\d))*\b", re.IGNORECASE),
        # Motorola Signature flagship
        re.compile(r"\b(?:Motorola\s+)?Signature(?:\s+5G)?\b", re.IGNORECASE),
        # Moto G series: Moto G86, Moto G85, Moto G57, Moto G56, Moto G55, Moto G06, Moto G04, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+G\s*\d{1,2}[seg]?(?:\s+(?:Power|Stylus|Play|Fast|5G|4G))*\b", re.IGNORECASE),
        # Moto E series
        re.compile(r"\b(?:Motorola|Moto)\s+E\s*\d{1,2}[seg]?(?:\s+(?:Power|Play|5G|4G))*\b", re.IGNORECASE),
        re.compile(r"\b(?:Motorola|Moto)\s+G\s+(?:Power|Stylus|Play|Fast)(?:\s+5G)?\b", re.IGNORECASE),
        # ThinkPhone
        re.compile(r"\b(?:Motorola\s+)?ThinkPhone(?:\s+25)?\b", re.IGNORECASE),
        # Motorola One series
        re.compile(r"\bMotorola\s+One\s+(?:Fusion|Action|Vision|Macro|Zoom|Hyper)?\b", re.IGNORECASE),
    ]

    @classmethod
    def clean_model_name(cls, model: str, brand: str) -> str:
        name = " ".join(model.split())
        if brand.lower() == "samsung":
            name = re.sub(r"^Samsung\s+Z\s+(Fold|Flip)", r"Samsung Galaxy Z \1", name, flags=re.IGNORECASE)
            name = re.sub(r"^Z\s+(Fold|Flip)", r"Samsung Galaxy Z \1", name, flags=re.IGNORECASE)
            if not name.lower().startswith("samsung") and not name.lower().startswith("galaxy"):
                name = f"Samsung {name}"
            elif name.lower().startswith("galaxy"):
                name = f"Samsung {name}"
        elif brand.lower() == "motorola":
            if not name.lower().startswith("moto") and not name.lower().startswith("motorola"):
                name = f"Motorola {name}"
        return name

    @classmethod
    def extract(cls, text: str, page_title: str = "") -> Dict:
        full_text = f"{page_title}\n{text}" if page_title else text
        if not full_text:
            return {
                "is_samsung_mentioned": False,
                "samsung_models": [],
                "is_motorola_mentioned": False,
                "motorola_models": [],
            }

        samsung_broad = bool(re.search(r"\b(?:samsung|galaxy)\b", full_text, re.IGNORECASE))
        motorola_broad = bool(re.search(r"\b(?:motorola|moto)\b", full_text, re.IGNORECASE))

        samsung_models: Set[str] = set()
        if samsung_broad:
            for pattern in cls.SAMSUNG_PATTERNS:
                for match in pattern.finditer(full_text):
                    m_str = match.group(0).strip()
                    if len(m_str) >= 4 and not re.match(r"^(?:Samsung|Galaxy)$", m_str, re.IGNORECASE):
                        cleaned = cls.clean_model_name(m_str, "samsung")
                        samsung_models.add(cleaned)

        motorola_models: Set[str] = set()
        if motorola_broad:
            for pattern in cls.MOTOROLA_PATTERNS:
                for match in pattern.finditer(full_text):
                    m_str = match.group(0).strip()
                    if len(m_str) >= 4 and not re.match(r"^(?:Motorola|Moto)$", m_str, re.IGNORECASE):
                        cleaned = cls.clean_model_name(m_str, "motorola")
                        motorola_models.add(cleaned)

        sorted_samsung = sorted(list(samsung_models), key=lambda x: (-len(x), x))
        filtered_samsung = []
        for m in sorted_samsung:
            if not any(m != other and m in other for other in filtered_samsung):
                filtered_samsung.append(m)

        sorted_moto = sorted(list(motorola_models), key=lambda x: (-len(x), x))
        filtered_moto = []
        for m in sorted_moto:
            if not any(m != other and m in other for other in filtered_moto):
                filtered_moto.append(m)

        return {
            "is_samsung_mentioned": samsung_broad or bool(filtered_samsung),
            "samsung_models": filtered_samsung,
            "is_motorola_mentioned": motorola_broad or bool(filtered_moto),
            "motorola_models": filtered_moto,
        }


class AustraliaOct15DB:
    def __init__(self, db_path: str = os.path.join(OUTPUT_DIR, "australia_oct15_mentions.db")):
        self.db_path = db_path
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0)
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
                    is_samsung_mentioned INTEGER,
                    samsung_models TEXT,
                    is_motorola_mentioned INTEGER,
                    motorola_models TEXT,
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
                    is_samsung_mentioned, samsung_models, is_motorola_mentioned,
                    motorola_models, full_content, content_length, error_message, scraped_at
                ) VALUES (
                    :url, :source_type, :subtype, :domain, :citations_latest, :citations_change,
                    :avg_position, :citations_date_range, :status, :page_title,
                    :is_samsung_mentioned, :samsung_models, :is_motorola_mentioned,
                    :motorola_models, :full_content, :content_length, :error_message, :scraped_at
                )
            """, records)
            conn.commit()

    def get_stats(self) -> Dict:
        with self._get_connection() as conn:
            total = conn.execute("SELECT COUNT(*) FROM crawl_results").fetchone()[0]
            success = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status LIKE 'Success%'").fetchone()[0]
            failed = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status NOT LIKE 'Success%'").fetchone()[0]
            samsung = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_samsung_mentioned = 1").fetchone()[0]
            moto = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_motorola_mentioned = 1").fetchone()[0]
            both = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_samsung_mentioned = 1 AND is_motorola_mentioned = 1").fetchone()[0]
            return {
                "total": total,
                "success": success,
                "failed": failed,
                "samsung_hits": samsung,
                "moto_hits": moto,
                "both_hits": both,
            }

    def get_all_results_df(self) -> pd.DataFrame:
        with self._get_connection() as conn:
            return pd.read_sql_query("SELECT * FROM crawl_results ORDER BY citations_date_range DESC", conn)


class AustraliaOct15ExcelExporter:
    @classmethod
    def export(cls, df: pd.DataFrame, output_file: str):
        if df.empty:
            return

        wb = openpyxl.Workbook()
        ws_all = wb.active
        ws_all.title = "All URLs"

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
            ("Source URL", "url"),
            ("Type", "source_type"),
            ("Subtype", "subtype"),
            ("Domain", "domain"),
            ("Citations (Oct 15, 2026)", "citations_latest"),
            ("Citations (Change)", "citations_change"),
            ("Avg. Position", "avg_position"),
            ("Citations (Date Range)", "citations_date_range"),
            ("Scrape Status", "status"),
            ("Page Title", "page_title"),
            ("Samsung Mentioned?", "is_samsung_mentioned"),
            ("Samsung Models Mentioned", "samsung_models"),
            ("Motorola Mentioned?", "is_motorola_mentioned"),
            ("Motorola Models Mentioned", "motorola_models"),
            ("Full Content (Extracted Text)", "full_content"),
            ("Content Length (chars)", "content_length"),
            ("Error / Notes", "error_message"),
            ("Scraped Timestamp", "scraped_at"),
        ]

        ws_all.append([c[0] for c in columns])
        for col_idx in range(1, len(columns) + 1):
            cell = ws_all.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        def sanitize_cell(v):
            if v is None:
                return ""
            s = str(v)
            return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)

        for _, row in df.iterrows():
            samsung_bool = "Yes" if row.get("is_samsung_mentioned") == 1 else "No"
            motorola_bool = "Yes" if row.get("is_motorola_mentioned") == 1 else "No"
            raw_content = row.get("full_content") or ""

            row_data = [
                sanitize_cell(row.get("url")),
                sanitize_cell(row.get("source_type")),
                sanitize_cell(row.get("subtype")),
                sanitize_cell(row.get("domain")),
                int(row.get("citations_latest") or 0),
                int(row.get("citations_change") or 0),
                str(row.get("avg_position") or ""),
                int(row.get("citations_date_range") or 0),
                sanitize_cell(row.get("status")),
                sanitize_cell(row.get("page_title")),
                samsung_bool,
                sanitize_cell(row.get("samsung_models")),
                motorola_bool,
                sanitize_cell(row.get("motorola_models")),
                sanitize_cell(raw_content)[:32000],
                int(row.get("content_length") or 0),
                sanitize_cell(row.get("error_message")),
                sanitize_cell(row.get("scraped_at")),
            ]
            ws_all.append(row_data)

            curr_row = ws_all.max_row
            s_cell = ws_all.cell(row=curr_row, column=11)
            s_cell.fill = yes_fill if samsung_bool == "Yes" else no_fill
            s_cell.alignment = Alignment(horizontal="center")

            m_cell = ws_all.cell(row=curr_row, column=13)
            m_cell.fill = yes_fill if motorola_bool == "Yes" else no_fill
            m_cell.alignment = Alignment(horizontal="center")

            for col_idx in range(1, len(columns) + 1):
                ws_all.cell(row=curr_row, column=col_idx).border = thin_border

        # Executive Summary Sheet
        ws_summary = wb.create_sheet(title="Executive Summary")
        total = len(df)
        success_count = df["status"].str.startswith("Success").sum()
        samsung_count = (df["is_samsung_mentioned"] == 1).sum()
        moto_count = (df["is_motorola_mentioned"] == 1).sum()
        both_count = ((df["is_samsung_mentioned"] == 1) & (df["is_motorola_mentioned"] == 1)).sum()

        summary_metrics = [
            ("Metric", "Count", "Percentage of Scraped"),
            ("Total Scraped URLs", total, "100.0%"),
            ("Successfully Scraped Pages", int(success_count), f"{(success_count/total*100):.1f}%" if total else "0%"),
            ("Samsung Mentioned", int(samsung_count), f"{(samsung_count/total*100):.1f}%" if total else "0%"),
            ("Motorola Mentioned", int(moto_count), f"{(moto_count/total*100):.1f}%" if total else "0%"),
            ("Both Brands Mentioned (Direct Comparison)", int(both_count), f"{(both_count/total*100):.1f}%" if total else "0%"),
        ]

        for r_idx, row_vals in enumerate(summary_metrics, start=1):
            ws_summary.append(list(row_vals))
            for c_idx in range(1, len(row_vals) + 1):
                cell = ws_summary.cell(row=r_idx, column=c_idx)
                cell.border = thin_border
                if r_idx == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal="center")
                else:
                    if c_idx > 1:
                        cell.alignment = Alignment(horizontal="center")

        # Top Samsung Models Table
        ws_summary.cell(row=9, column=1, value="Top Samsung Models Mentioned").font = Font(bold=True, size=12)
        ws_summary.cell(row=10, column=1, value="Model Name").font = header_font
        ws_summary.cell(row=10, column=1).fill = PatternFill(start_color="203764", fill_type="solid")
        ws_summary.cell(row=10, column=2, value="Frequency").font = header_font
        ws_summary.cell(row=10, column=2).fill = PatternFill(start_color="203764", fill_type="solid")

        s_models_list = []
        for models_str in df[df["samsung_models"].notnull()]["samsung_models"]:
            if models_str:
                for m in str(models_str).split(","):
                    clean = m.strip()
                    if clean:
                        s_models_list.append(clean)
        top_samsung = pd.Series(s_models_list).value_counts().head(20)

        for s_idx, (m_name, count) in enumerate(top_samsung.items(), start=11):
            ws_summary.cell(row=s_idx, column=1, value=m_name).border = thin_border
            cnt_cell = ws_summary.cell(row=s_idx, column=2, value=int(count))
            cnt_cell.border = thin_border
            cnt_cell.alignment = Alignment(horizontal="center")

        # Top Motorola Models Table
        ws_summary.cell(row=9, column=4, value="Top Motorola Models Mentioned").font = Font(bold=True, size=12)
        ws_summary.cell(row=10, column=4, value="Model Name").font = header_font
        ws_summary.cell(row=10, column=4).fill = PatternFill(start_color="C00000", fill_type="solid")
        ws_summary.cell(row=10, column=5, value="Frequency").font = header_font
        ws_summary.cell(row=10, column=5).fill = PatternFill(start_color="C00000", fill_type="solid")

        m_models_list = []
        for models_str in df[df["motorola_models"].notnull()]["motorola_models"]:
            if models_str:
                for m in str(models_str).split(","):
                    clean = m.strip()
                    if clean:
                        m_models_list.append(clean)
        top_moto = pd.Series(m_models_list).value_counts().head(20)

        for m_idx, (m_name, count) in enumerate(top_moto.items(), start=11):
            ws_summary.cell(row=m_idx, column=4, value=m_name).border = thin_border
            cnt_cell = ws_summary.cell(row=m_idx, column=5, value=int(count))
            cnt_cell.border = thin_border
            cnt_cell.alignment = Alignment(horizontal="center")

        # Column widths
        widths_all = {
            "A": 45, "B": 22, "C": 25, "D": 22, "E": 18, "F": 16, "G": 14,
            "H": 20, "I": 15, "J": 35, "K": 18, "L": 30, "M": 18, "N": 30,
            "O": 50, "P": 18, "Q": 20, "R": 22
        }
        for col_l, w in widths_all.items():
            ws_all.column_dimensions[col_l].width = w

        widths_sum = {"A": 38, "B": 14, "C": 22, "D": 38, "E": 14}
        for col_l, w in widths_sum.items():
            ws_summary.column_dimensions[col_l].width = w

        ws_all.freeze_panes = "A2"
        ws_summary.freeze_panes = "A2"

        os.makedirs(os.path.dirname(os.path.abspath(output_file)), exist_ok=True)
        wb.save(output_file)
        console.print(f"[bold green]✓ Excel report successfully exported to:[/bold green] {output_file}")


def load_previous_cache(previous_db_path: str) -> Dict[str, Dict]:
    """Pre-load successful crawls from previous run to serve as instantaneous fallback."""
    if not os.path.exists(previous_db_path):
        return {}
    try:
        conn = sqlite3.connect(previous_db_path)
        cur = conn.cursor()
        rows = cur.execute("""
            SELECT url, page_title, full_content, content_length 
            FROM crawl_results 
            WHERE status LIKE 'Success%' AND full_content IS NOT NULL AND length(full_content) > 50
        """).fetchall()
        cache = {r[0]: {"title": r[1] or "", "content": r[2] or "", "len": r[3] or len(r[2] or "")} for r in rows}
        conn.close()
        console.print(f"[cyan]Loaded {len(cache)} cached URLs from previous scrape as fallback buffer.[/cyan]")
        return cache
    except Exception as e:
        console.print(f"[yellow]Could not load previous cache: {e}[/yellow]")
        return {}


async def fetch_one(session: AsyncSession, sem: asyncio.Semaphore, url: str, cache_fallback: Dict[str, Dict]) -> Dict:
    async with sem:
        try:
            r = await session.get(url, timeout=12)
            if r.status_code == 200:
                raw_html = r.text
                if "Please enable cookies" not in raw_html and "Sorry, you have been blocked" not in raw_html:
                    soup = BeautifulSoup(raw_html, "html.parser")
                    title = soup.title.string.strip() if soup.title and soup.title.string else ""
                    for tag in soup(["script", "style", "nav", "footer", "noscript", "svg"]):
                        tag.decompose()
                    text = soup.get_text(separator=" ", strip=True)
                    if len(text) > 30:
                        return {"url": url, "status": "Success", "error": "", "text": text, "title": title}

            # If HTTP failed or returned Cloudflare screen, try fallback cache if available
            if url in cache_fallback:
                fb = cache_fallback[url]
                return {"url": url, "status": "Success (Cached)", "error": "", "text": fb["content"], "title": fb["title"]}

            status_str = f"HTTP {r.status_code}" if 'r' in locals() else "Request failed"
            return {"url": url, "status": "Failed", "error": status_str, "text": "", "title": ""}
        except Exception as e:
            if url in cache_fallback:
                fb = cache_fallback[url]
                return {"url": url, "status": "Success (Cached)", "error": "", "text": fb["content"], "title": fb["title"]}
            return {"url": url, "status": "Failed", "error": str(e)[:200], "text": "", "title": ""}


async def run_pipeline(
    csv_path: str = os.path.join(DATA_DIR, "Australia_Source_URL_Oct15.csv"),
    db_path: str = os.path.join(OUTPUT_DIR, "australia_oct15_mentions.db"),
    previous_db_path: str = os.path.join(OUTPUT_DIR, "australia_mentions.db"),
    excel_path: str = "/home/omkar/Downloads/Australia_Source_URL_Oct15_Samsung_Motorola_Mentions.xlsx",
    concurrency: int = 25,
    batch_size: int = 75,
    export_every: int = 400,
    limit: Optional[int] = None,
):
    df = pd.read_csv(csv_path)
    if limit:
        df = df.head(limit)

    db = AustraliaOct15DB(db_path)
    completed = db.get_completed_urls()
    cache_fallback = load_previous_cache(previous_db_path)

    records_to_process = []
    for _, row in df.iterrows():
        u = str(row["Source"]).strip()
        if u in completed:
            continue

        if u.startswith("/"):
            dom = "relative"
        else:
            try:
                dom = urlparse(u).netloc or "unknown"
            except:
                dom = "error"

        records_to_process.append({
            "url": u,
            "source_type": str(row.get("Type", "Other")),
            "subtype": str(row.get("Subtype", "Other")),
            "domain": dom,
            "citations_latest": int(row.get("Citations (October 15, 2026)", 0)) if pd.notnull(row.get("Citations (October 15, 2026)")) else 0,
            "citations_change": int(row.get("Citations (Change)", 0)) if pd.notnull(row.get("Citations (Change)")) else 0,
            "avg_position": str(row.get("Avg. Position (October 15, 2026)", "N/A")),
            "citations_date_range": int(row.get("Citations (Date Range)", 0)) if pd.notnull(row.get("Citations (Date Range)")) else 0,
        })

    console.print(f"[bold green]Total URLs in scope:[/bold green] {len(df)}")
    console.print(f"[bold yellow]Already processed in DB:[/bold yellow] {len(completed)}")
    console.print(f"[bold cyan]Remaining to process:[/bold cyan] {len(records_to_process)}")

    if not records_to_process:
        console.print("[green]All URLs are already completed. Exporting final report...[/green]")
        df_cur = db.get_all_results_df()
        AustraliaOct15ExcelExporter.export(df_cur, excel_path)
        return

    valid_items = []
    for it in records_to_process:
        u = it["url"]
        if not u.startswith("http://") and not u.startswith("https://"):
            rec = {
                "url": u,
                "source_type": it["source_type"],
                "subtype": it["subtype"],
                "domain": it["domain"],
                "citations_latest": it["citations_latest"],
                "citations_change": it["citations_change"],
                "avg_position": it["avg_position"],
                "citations_date_range": it["citations_date_range"],
                "status": "Invalid URL",
                "page_title": "",
                "is_samsung_mentioned": 0,
                "samsung_models": "",
                "is_motorola_mentioned": 0,
                "motorola_models": "",
                "full_content": "",
                "content_length": 0,
                "error_message": "Invalid URL scheme",
                "scraped_at": datetime.datetime.now().isoformat(),
            }
            db.save_batch([rec])
        else:
            valid_items.append(it)

    console.print(f"[cyan]Valid web URLs to crawl:[/cyan] {len(valid_items)}")
    sem = asyncio.Semaphore(concurrency)
    item_lookup = {it["url"]: it for it in valid_items}
    total_batches = (len(valid_items) + batch_size - 1) // batch_size
    processed_count = 0

    async with AsyncSession(impersonate="chrome124", headers=HEADERS) as session:
        for b_idx in range(total_batches):
            batch = valid_items[b_idx * batch_size : (b_idx + 1) * batch_size]
            batch_urls = [it["url"] for it in batch]

            try:
                tasks = [fetch_one(session, sem, u, cache_fallback) for u in batch_urls]
                raw_results = await asyncio.gather(*tasks, return_exceptions=True)
                results = []
                for idx, res in enumerate(raw_results):
                    if isinstance(res, Exception):
                        # Try fallback if exception occurred
                        u = batch_urls[idx]
                        if u in cache_fallback:
                            fb = cache_fallback[u]
                            results.append({"url": u, "status": "Success (Cached)", "error": "", "text": fb["content"], "title": fb["title"]})
                        else:
                            results.append({"url": u, "status": "Failed", "error": str(res)[:200], "text": "", "title": ""})
                    else:
                        results.append(res)

                records_to_save = []
                batch_success = 0
                batch_samsung = 0
                batch_moto = 0

                for res in results:
                    u = res["url"]
                    orig = item_lookup[u]

                    if res["status"].startswith("Success"):
                        batch_success += 1
                        txt = res["text"]
                        title = res["title"]
                        extracted = EnhancedPhoneModelExtractor.extract(txt, page_title=title)
                        if extracted["is_samsung_mentioned"]:
                            batch_samsung += 1
                        if extracted["is_motorola_mentioned"]:
                            batch_moto += 1

                        records_to_save.append({
                            "url": u,
                            "source_type": orig["source_type"],
                            "subtype": orig["subtype"],
                            "domain": orig["domain"],
                            "citations_latest": orig["citations_latest"],
                            "citations_change": orig["citations_change"],
                            "avg_position": orig["avg_position"],
                            "citations_date_range": orig["citations_date_range"],
                            "status": res["status"],
                            "page_title": title[:200],
                            "is_samsung_mentioned": 1 if extracted["is_samsung_mentioned"] else 0,
                            "samsung_models": ", ".join(extracted["samsung_models"]),
                            "is_motorola_mentioned": 1 if extracted["is_motorola_mentioned"] else 0,
                            "motorola_models": ", ".join(extracted["motorola_models"]),
                            "full_content": txt[:32000],
                            "content_length": len(txt),
                            "error_message": "",
                            "scraped_at": datetime.datetime.now().isoformat(),
                        })
                    else:
                        records_to_save.append({
                            "url": u,
                            "source_type": orig["source_type"],
                            "subtype": orig["subtype"],
                            "domain": orig["domain"],
                            "citations_latest": orig["citations_latest"],
                            "citations_change": orig["citations_change"],
                            "avg_position": orig["avg_position"],
                            "citations_date_range": orig["citations_date_range"],
                            "status": "Failed",
                            "page_title": "",
                            "is_samsung_mentioned": 0,
                            "samsung_models": "",
                            "is_motorola_mentioned": 0,
                            "motorola_models": "",
                            "full_content": "",
                            "content_length": 0,
                            "error_message": res.get("error", "Failed to retrieve"),
                            "scraped_at": datetime.datetime.now().isoformat(),
                        })

                db.save_batch(records_to_save)
                processed_count += len(batch)

                console.print(
                    f"[green]✔ Batch {b_idx + 1}/{total_batches} done | "
                    f"Success: {batch_success}/{len(batch)} | "
                    f"Samsung: {batch_samsung} | Moto: {batch_moto} | "
                    f"Total: {processed_count}/{len(valid_items)}[/green]"
                )

                if processed_count % export_every < batch_size or processed_count == len(valid_items):
                    try:
                        df_cur = db.get_all_results_df()
                        AustraliaOct15ExcelExporter.export(df_cur, excel_path)
                    except Exception as ex_err:
                        console.print(f"[yellow]Export warning: {ex_err}[/yellow]")

            except Exception as e:
                console.print(f"[bold red]Batch error at index {b_idx}:[/bold red] {e}")
                fail_records = []
                for it in batch:
                    fail_records.append({
                        "url": it["url"],
                        "source_type": it["source_type"],
                        "subtype": it["subtype"],
                        "domain": it["domain"],
                        "citations_latest": it["citations_latest"],
                        "citations_change": it["citations_change"],
                        "avg_position": it["avg_position"],
                        "citations_date_range": it["citations_date_range"],
                        "status": "Failed",
                        "page_title": "",
                        "is_samsung_mentioned": 0,
                        "samsung_models": "",
                        "is_motorola_mentioned": 0,
                        "motorola_models": "",
                        "full_content": "",
                        "content_length": 0,
                        "error_message": f"Batch error: {str(e)[:200]}",
                        "scraped_at": datetime.datetime.now().isoformat(),
                    })
                db.save_batch(fail_records)
                processed_count += len(batch)

            await asyncio.sleep(0.3)

    stats = db.get_stats()
    console.print("\n[bold green]═══ Australian Oct 15 Dataset Crawl Completed ═══[/bold green]")
    console.print(f"Total processed in DB: {stats['total']}")
    console.print(f"Success: {stats['success']} | Failed: {stats['failed']}")
    console.print(f"Samsung: {stats['samsung_hits']} | Moto: {stats['moto_hits']} | Both: {stats['both_hits']}")

    df_final = db.get_all_results_df()
    AustraliaOct15ExcelExporter.export(df_final, excel_path)


def main():
    parser = argparse.ArgumentParser(description="Scrape Australia Oct 15 mobile mentions dataset")
    parser.add_argument("--csv", default=os.path.join(DATA_DIR, "Australia_Source_URL_Oct15.csv"), help="Input CSV path")
    parser.add_argument("--db", default=os.path.join(OUTPUT_DIR, "australia_oct15_mentions.db"), help="SQLite database path")
    parser.add_argument("--previous-db", default=os.path.join(OUTPUT_DIR, "australia_mentions.db"), help="Previous DB for fallback cache")
    parser.add_argument("--excel", default="/home/omkar/Downloads/Australia_Source_URL_Oct15_Samsung_Motorola_Mentions.xlsx", help="Excel output path")
    parser.add_argument("--concurrency", type=int, default=25, help="Concurrency (default: 25)")
    parser.add_argument("--batch-size", type=int, default=75, help="Batch size (default: 75)")
    parser.add_argument("--limit", type=int, default=None, help="Limit rows to process")
    parser.add_argument("--export-every", type=int, default=400, help="Excel export interval")
    parser.add_argument("--status", action="store_true", help="Print DB status")

    args = parser.parse_args()

    if args.status:
        db = AustraliaOct15DB(args.db)
        stats = db.get_stats()
        console.print("[bold cyan]Current Australia Oct 15 DB Stats:[/bold cyan]")
        for k, v in stats.items():
            console.print(f"  {k}: {v}")
        return

    asyncio.run(run_pipeline(
        csv_path=args.csv,
        db_path=args.db,
        previous_db_path=args.previous_db,
        excel_path=args.excel,
        concurrency=args.concurrency,
        batch_size=args.batch_size,
        export_every=args.export_every,
        limit=args.limit,
    ))


if __name__ == "__main__":
    main()
