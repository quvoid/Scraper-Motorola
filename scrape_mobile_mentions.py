#!/usr/bin/env python3
"""
Scrape Mobile Mentions (Samsung & Motorola) using Crawl4AI.
Reads URLs from input CSV, crawls page content asynchronously, extracts
mentions and model names for Samsung and Motorola, stores results in SQLite,
and exports clean, styled Excel reports.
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

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from rich.console import Console
from rich.progress import BarColumn, Progress, SpinnerColumn, TextColumn, TimeElapsedColumn, TimeRemainingColumn

from crawl4ai import AsyncWebCrawler, BrowserConfig, CacheMode, CrawlerRunConfig
from crawl4ai.async_dispatcher import SemaphoreDispatcher

import os as _os
HERE = _os.path.dirname(_os.path.abspath(__file__))
OUTPUT_DIR = _os.path.join(HERE, "output")
DATA_DIR = _os.path.join(HERE, "data")
_os.makedirs(OUTPUT_DIR, exist_ok=True)

console = Console()


class PhoneModelExtractor:
    """High-precision regex and token extraction for Samsung and Motorola smartphone models."""

    # Samsung pattern rules
    SAMSUNG_PATTERNS = [
        # Galaxy S series: S25 Ultra, S24+, S24 FE, S23, S22 Ultra, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|5G|4G))*(?!\w)", re.IGNORECASE),
        # Galaxy Z Fold & Flip series: Z Fold 6, Z Flip 6, Z Fold5, Fold 6, Flip 5, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Z\s*(?:Fold|Flip)\s*\d*(?:\s*(?:Ultra|FE|5G|Retro))*(?!\w)", re.IGNORECASE),
        re.compile(r"\b(?:Samsung\s+)?(?:Z\s*(?:Fold|Flip)\s*\d+)(?:\s*(?:Ultra|FE|5G))*(?!\w)", re.IGNORECASE),
        # Galaxy A / M / F series: A55 5G, A35, M34, F54, A15, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G|Prime|Core))*(?!\w)", re.IGNORECASE),
        # Galaxy Note series: Note 20 Ultra, Note 10+, etc.
        re.compile(r"\b(?:Samsung\s+)?Galaxy\s+Note\s*\d{1,2}(?:\s*(?:Ultra|Plus|\+|5G))*(?!\w)", re.IGNORECASE),
        # Explicit Samsung prefixed models
        re.compile(r"\bSamsung\s+S\d{1,2}(?:\s*(?:Ultra|Plus|\+|FE|5G))*(?!\w)", re.IGNORECASE),
        re.compile(r"\bSamsung\s+[AMF]\d{1,2}[seg]?(?:\s*(?:5G|4G))*(?!\w)", re.IGNORECASE),
    ]

    # Motorola pattern rules
    MOTOROLA_PATTERNS = [
        # Edge series: Edge 50 Pro, Edge 50 Ultra, Edge 50 Fusion, Edge 40 Neo, Edge 30, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+Edge\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Pro|Ultra|Fusion|Neo|Plus|\+|5G))*\b", re.IGNORECASE),
        # Razr series: Razr 50 Ultra, Razr 50, Razr 40 Ultra, Razr+, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+Razr\s*(?:\d{1,2}|Plus|\+)?(?:\s+(?:Ultra|Plus|\+|5G|\(202\d\)|202\d))*\b", re.IGNORECASE),
        # Moto G series: Moto G85 5G, Moto G64, Moto G54, Moto G34, Moto G24, Moto G04, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+G\s*\d{1,2}[seg]?(?:\s+(?:Power|Stylus|Play|Fast|5G|4G))*\b", re.IGNORECASE),
        # Moto E series: Moto E13, Moto E22, Moto E32, etc.
        re.compile(r"\b(?:Motorola|Moto)\s+E\s*\d{1,2}[seg]?(?:\s+(?:Power|Play|5G|4G))*\b", re.IGNORECASE),
        re.compile(r"\b(?:Motorola|Moto)\s+G\s+(?:Power|Stylus|Play|Fast)(?:\s+5G)?\b", re.IGNORECASE),
        # ThinkPhone by Motorola
        re.compile(r"\b(?:Motorola\s+)?ThinkPhone(?:\s+25)?\b", re.IGNORECASE),
        # Motorola One series
        re.compile(r"\bMotorola\s+One\s+(?:Fusion|Action|Vision|Macro|Zoom|Hyper)?\b", re.IGNORECASE),
    ]

    @classmethod
    def clean_model_name(cls, model: str, brand: str) -> str:
        # Standardize whitespace and casing
        name = " ".join(model.split())
        if brand.lower() == "samsung":
            # Normalize "Samsung Z Fold/Flip" to "Samsung Galaxy Z Fold/Flip"
            name = re.sub(r"^Samsung\s+Z\s+(Fold|Flip)", r"Samsung Galaxy Z \1", name, flags=re.IGNORECASE)
            name = re.sub(r"^Z\s+(Fold|Flip)", r"Samsung Galaxy Z \1", name, flags=re.IGNORECASE)
            if not name.lower().startswith("samsung") and not name.lower().startswith("galaxy"):
                name = f"Samsung {name}"
            elif name.lower().startswith("galaxy"):
                name = f"Samsung {name}"
        elif brand.lower() == "motorola":
            if not name.lower().startswith("moto") and not name.lower().startswith("motorola"):
                name = f"Motorola {name}"
            elif name.lower().startswith("moto "):
                # Keep "Moto G85 5G" or "Motorola Edge 50 Pro"
                pass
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

        # Check broad brand mention or Galaxy
        samsung_broad = bool(re.search(r"\b(?:samsung|galaxy)\b", full_text, re.IGNORECASE))
        motorola_broad = bool(re.search(r"\b(?:motorola|moto)\b", full_text, re.IGNORECASE))

        samsung_models: Set[str] = set()
        if samsung_broad:
            for pat in cls.SAMSUNG_PATTERNS:
                for match in pat.finditer(full_text):
                    m_str = match.group(0).strip()
                    if len(m_str) > 2:
                        cleaned = cls.clean_model_name(m_str, "samsung")
                        samsung_models.add(cleaned)

        motorola_models: Set[str] = set()
        if motorola_broad:
            for pat in cls.MOTOROLA_PATTERNS:
                for match in pat.finditer(full_text):
                    m_str = match.group(0).strip()
                    if len(m_str) > 2:
                        cleaned = cls.clean_model_name(m_str, "motorola")
                        motorola_models.add(cleaned)

        pruned_samsung = cls._prune_substrings(sorted(list(samsung_models)))
        pruned_motorola = cls._prune_substrings(sorted(list(motorola_models)))

        samsung_mentioned = bool(re.search(r"\bsamsung\b", full_text, re.IGNORECASE)) or bool(pruned_samsung)
        motorola_mentioned = bool(re.search(r"\b(?:motorola|moto)\b", full_text, re.IGNORECASE)) or bool(pruned_motorola)

        return {
            "is_samsung_mentioned": samsung_mentioned,
            "samsung_models": pruned_samsung,
            "is_motorola_mentioned": motorola_mentioned,
            "motorola_models": pruned_motorola,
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


class CheckpointDatabase:
    """SQLite checkpoint store to ensure safe restarts and persistent progress."""

    def __init__(self, db_path: str = _os.path.join(OUTPUT_DIR, "crawl_mentions.db")):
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
                    domain TEXT,
                    citations_change INTEGER,
                    citations_date_range INTEGER,
                    status TEXT,
                    page_title TEXT,
                    is_samsung_mentioned INTEGER,
                    samsung_models TEXT,
                    is_motorola_mentioned INTEGER,
                    motorola_models TEXT,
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

    def save_result(self, record: Dict):
        with self._get_connection() as conn:
            conn.execute("""
                INSERT OR REPLACE INTO crawl_results (
                    url, domain, citations_change, citations_date_range, status,
                    page_title, is_samsung_mentioned, samsung_models,
                    is_motorola_mentioned, motorola_models, content_length,
                    error_message, scraped_at
                ) VALUES (
                    :url, :domain, :citations_change, :citations_date_range, :status,
                    :page_title, :is_samsung_mentioned, :samsung_models,
                    :is_motorola_mentioned, :motorola_models, :content_length,
                    :error_message, :scraped_at
                )
            """, record)
            conn.commit()

    def save_batch(self, records: List[Dict]):
        if not records:
            return
        with self._get_connection() as conn:
            conn.executemany("""
                INSERT OR REPLACE INTO crawl_results (
                    url, domain, citations_change, citations_date_range, status,
                    page_title, is_samsung_mentioned, samsung_models,
                    is_motorola_mentioned, motorola_models, content_length,
                    error_message, scraped_at
                ) VALUES (
                    :url, :domain, :citations_change, :citations_date_range, :status,
                    :page_title, :is_samsung_mentioned, :samsung_models,
                    :is_motorola_mentioned, :motorola_models, :content_length,
                    :error_message, :scraped_at
                )
            """, records)
            conn.commit()

    def get_stats(self) -> Dict:
        with self._get_connection() as conn:
            total = conn.execute("SELECT COUNT(*) FROM crawl_results").fetchone()[0]
            success = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status = 'Success'").fetchone()[0]
            failed = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE status != 'Success'").fetchone()[0]
            samsung_hits = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_samsung_mentioned = 1").fetchone()[0]
            moto_hits = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_motorola_mentioned = 1").fetchone()[0]
            both_hits = conn.execute("SELECT COUNT(*) FROM crawl_results WHERE is_samsung_mentioned = 1 AND is_motorola_mentioned = 1").fetchone()[0]
            return {
                "total": total,
                "success": success,
                "failed": failed,
                "samsung_hits": samsung_hits,
                "moto_hits": moto_hits,
                "both_hits": both_hits,
            }

    def get_all_results_df(self) -> pd.DataFrame:
        with self._get_connection() as conn:
            return pd.read_sql_query("SELECT * FROM crawl_results ORDER BY citations_date_range DESC", conn)


class ExcelReportGenerator:
    """Generates an Excel workbook with formatted styling, summaries, and data sheets."""

    @classmethod
    def export(cls, df: pd.DataFrame, output_file: str):
        if df.empty:
            console.print("[yellow]No data to export to Excel.[/yellow]")
            return

        wb = openpyxl.Workbook()
        ws_all = wb.active
        ws_all.title = "All URLs"

        # Styling constants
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
            ("Domain", "domain"),
            ("Citations (Date Range)", "citations_date_range"),
            ("Citations (Change)", "citations_change"),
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
                sanitize_cell(row.get("domain")),
                int(row.get("citations_date_range") or 0),
                int(row.get("citations_change") or 0),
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
            s_cell = ws_all.cell(row=curr_row, column=7)
            s_cell.fill = yes_fill if samsung_bool == "Yes" else no_fill
            s_cell.alignment = Alignment(horizontal="center")

            m_cell = ws_all.cell(row=curr_row, column=9)
            m_cell.fill = yes_fill if motorola_bool == "Yes" else no_fill
            m_cell.alignment = Alignment(horizontal="center")

            for col_idx in range(1, len(columns) + 1):
                ws_all.cell(row=curr_row, column=col_idx).border = thin_border

        # Summary Sheet
        ws_summary = wb.create_sheet(title="Executive Summary")
        total = len(df)
        success_count = (df["status"] == "Success").sum()
        samsung_count = (df["is_samsung_mentioned"] == 1).sum()
        moto_count = (df["is_motorola_mentioned"] == 1).sum()
        both_count = ((df["is_samsung_mentioned"] == 1) & (df["is_motorola_mentioned"] == 1)).sum()

        summary_metrics = [
            ("Metric", "Count", "Percentage of Scraped"),
            ("Total Scraped URLs", total, "100.0%"),
            ("Successfully Scraped Pages", success_count, f"{(success_count/total*100):.1f}%" if total else "0%"),
            ("Samsung Mentioned", samsung_count, f"{(samsung_count/total*100):.1f}%" if total else "0%"),
            ("Motorola Mentioned", moto_count, f"{(moto_count/total*100):.1f}%" if total else "0%"),
            ("Both Brands Mentioned (Direct Comparison)", both_count, f"{(both_count/total*100):.1f}%" if total else "0%"),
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
            if models_str and models_str.strip():
                for m in models_str.split(", "):
                    if m.strip():
                        s_models_list.append(m.strip())
        s_counts = pd.Series(s_models_list).value_counts().head(15)

        s_row = 11
        for model, freq in s_counts.items():
            ws_summary.cell(row=s_row, column=1, value=model).border = thin_border
            f_cell = ws_summary.cell(row=s_row, column=2, value=int(freq))
            f_cell.border = thin_border
            f_cell.alignment = Alignment(horizontal="center")
            s_row += 1

        # Top Motorola Models Table
        ws_summary.cell(row=9, column=4, value="Top Motorola Models Mentioned").font = Font(bold=True, size=12)
        ws_summary.cell(row=10, column=4, value="Model Name").font = header_font
        ws_summary.cell(row=10, column=4).fill = PatternFill(start_color="C00000", fill_type="solid")
        ws_summary.cell(row=10, column=5, value="Frequency").font = header_font
        ws_summary.cell(row=10, column=5).fill = PatternFill(start_color="C00000", fill_type="solid")

        m_models_list = []
        for models_str in df[df["motorola_models"].notnull()]["motorola_models"]:
            if models_str and models_str.strip():
                for m in models_str.split(", "):
                    if m.strip():
                        m_models_list.append(m.strip())
        m_counts = pd.Series(m_models_list).value_counts().head(15)

        m_row = 11
        for model, freq in m_counts.items():
            ws_summary.cell(row=m_row, column=4, value=model).border = thin_border
            f_cell = ws_summary.cell(row=m_row, column=5, value=int(freq))
            f_cell.border = thin_border
            f_cell.alignment = Alignment(horizontal="center")
            m_row += 1

        # Set professional column widths
        col_widths_all = {
            "A": 45,  # Source URL
            "B": 22,  # Domain
            "C": 18,  # Citations Range
            "D": 16,  # Citations Change
            "E": 14,  # Status
            "F": 35,  # Title
            "G": 18,  # Samsung Mentioned
            "H": 35,  # Samsung Models
            "I": 18,  # Motorola Mentioned
            "J": 35,  # Motorola Models
            "K": 60,  # Full Content
            "L": 18,  # Content Length
            "M": 25,  # Error
            "N": 22,  # Timestamp
        }
        for col_let, w in col_widths_all.items():
            ws_all.column_dimensions[col_let].width = w

        for col_let in ["A", "B", "C", "D", "E"]:
            ws_summary.column_dimensions[col_let].width = 30

        ws_all.auto_filter.ref = ws_all.dimensions

        os.makedirs(os.path.dirname(os.path.abspath(output_file)), exist_ok=True)
        wb.save(output_file)
        console.print(f"[bold green]✓ Excel report successfully exported to:[/bold green] {output_file}")


class WebScraperPipeline:
    """Orchestrates Crawl4AI batch crawling, extraction, database checkpointing, and Excel updates."""

    def __init__(
        self,
        input_csv: str,
        db_path: str = _os.path.join(OUTPUT_DIR, "crawl_mentions.db"),
        excel_output: str = _os.path.join(OUTPUT_DIR, "All_Source_URL_Samsung_Motorola_Mentions.xlsx"),
        concurrency: int = 10,
        batch_size: int = 60,
        timeout: int = 15000,
    ):
        self.input_csv = input_csv
        self.db = CheckpointDatabase(db_path)
        self.excel_output = excel_output
        self.concurrency = concurrency
        self.batch_size = batch_size
        self.timeout = timeout

    @staticmethod
    def get_domain(url: str) -> str:
        if not isinstance(url, str):
            return "null"
        if url.startswith("/"):
            return "relative"
        try:
            return urlparse(url).netloc or "unknown"
        except Exception:
            return "error"

    def load_dataset(self, limit: Optional[int] = None) -> List[Dict]:
        df = pd.read_csv(self.input_csv)
        records = []
        for _, row in df.iterrows():
            u = str(row["Source"]).strip()
            chg = int(row.get("Citations (Change)", 0))
            cit = int(row.get("Citations (Date Range)", 0))
            records.append({
                "url": u,
                "domain": self.get_domain(u),
                "citations_change": chg,
                "citations_date_range": cit,
            })
        if limit:
            records = records[:limit]
        return records

    async def run(self, limit: Optional[int] = None, export_every: int = 300):
        all_items = self.load_dataset(limit=limit)
        completed_urls = self.db.get_completed_urls()

        pending_items = [item for item in all_items if item["url"] not in completed_urls]

        console.print(f"[bold cyan]Total items in scope:[/bold cyan] {len(all_items)}")
        console.print(f"[bold green]Already processed in DB:[/bold green] {len(completed_urls)}")
        console.print(f"[bold yellow]Remaining to crawl:[/bold yellow] {len(pending_items)}")

        if not pending_items:
            console.print("[green]All items have already been crawled! Exporting Excel...[/green]")
            df_results = self.db.get_all_results_df()
            ExcelReportGenerator.export(df_results, self.excel_output)
            return

        valid_items = []
        for item in pending_items:
            url = item["url"]
            if not url.startswith("http://") and not url.startswith("https://"):
                rec = {
                    "url": url,
                    "domain": item["domain"],
                    "citations_change": item["citations_change"],
                    "citations_date_range": item["citations_date_range"],
                    "status": "Invalid/Relative URL",
                    "page_title": "",
                    "is_samsung_mentioned": 0,
                    "samsung_models": "",
                    "is_motorola_mentioned": 0,
                    "motorola_models": "",
                    "content_length": 0,
                    "error_message": "Relative or invalid URL scheme",
                    "scraped_at": datetime.datetime.now().isoformat(),
                }
                self.db.save_result(rec)
            else:
                valid_items.append(item)

        console.print(f"[cyan]Valid web URLs to crawl:[/cyan] {len(valid_items)}")
        if not valid_items:
            df_results = self.db.get_all_results_df()
            ExcelReportGenerator.export(df_results, self.excel_output)
            return

        browser_cfg = BrowserConfig(
            headless=True,
            text_mode=True,
            light_mode=True,
            avoid_ads=True,
            avoid_css=True,
            verbose=False,
        )
        run_cfg = CrawlerRunConfig(
            cache_mode=CacheMode.BYPASS,
            page_timeout=self.timeout,
            word_count_threshold=5,
            exclude_all_images=True,
            wait_until="domcontentloaded",
            ignore_body_visibility=True,
            body_visibility_timeout=3000,
            verbose=False,
        )
        dispatcher = SemaphoreDispatcher(semaphore_count=self.concurrency)

        item_lookup = {item["url"]: item for item in valid_items}
        total_batches = (len(valid_items) + self.batch_size - 1) // self.batch_size
        processed_count = 0

        async with AsyncWebCrawler(config=browser_cfg) as crawler:
            for b_idx in range(total_batches):
                batch = valid_items[b_idx * self.batch_size : (b_idx + 1) * self.batch_size]
                batch_urls = [it["url"] for it in batch]
                console.print(f"[bold blue]► Processing batch {b_idx + 1}/{total_batches}[/bold blue] ({len(batch_urls)} URLs)...")

                try:
                    crawl_results = await asyncio.wait_for(
                        crawler.arun_many(
                            urls=batch_urls,
                            config=run_cfg,
                            dispatcher=dispatcher,
                        ),
                        timeout=50.0,
                    )

                    records_to_save = []
                    batch_success = 0
                    batch_samsung = 0
                    batch_moto = 0

                    for res in crawl_results:
                        original_item = item_lookup.get(res.url, {
                            "domain": self.get_domain(res.url),
                            "citations_change": 0,
                            "citations_date_range": 0,
                        })

                        if res.success:
                            batch_success += 1
                            page_text = res.markdown or ""
                            title = ""
                            if res.metadata and "title" in res.metadata:
                                title = str(res.metadata["title"] or "")
                            if not title and "# " in page_text:
                                title_match = re.search(r"^#\s+(.+)$", page_text, re.MULTILINE)
                                if title_match:
                                    title = title_match.group(1).strip()

                            extracted = PhoneModelExtractor.extract(page_text, page_title=title)
                            if extracted["is_samsung_mentioned"]:
                                batch_samsung += 1
                            if extracted["is_motorola_mentioned"]:
                                batch_moto += 1

                            records_to_save.append({
                                "url": res.url,
                                "domain": original_item["domain"],
                                "citations_change": original_item["citations_change"],
                                "citations_date_range": original_item["citations_date_range"],
                                "status": "Success",
                                "page_title": title[:200],
                                "is_samsung_mentioned": 1 if extracted["is_samsung_mentioned"] else 0,
                                "samsung_models": ", ".join(extracted["samsung_models"]),
                                "is_motorola_mentioned": 1 if extracted["is_motorola_mentioned"] else 0,
                                "motorola_models": ", ".join(extracted["motorola_models"]),
                                "content_length": len(page_text),
                                "error_message": "",
                                "scraped_at": datetime.datetime.now().isoformat(),
                            })
                        else:
                            err = res.error_message or "Unknown crawl error / Timeout"
                            records_to_save.append({
                                "url": res.url,
                                "domain": original_item["domain"],
                                "citations_change": original_item["citations_change"],
                                "citations_date_range": original_item["citations_date_range"],
                                "status": "Failed",
                                "page_title": "",
                                "is_samsung_mentioned": 0,
                                "samsung_models": "",
                                "is_motorola_mentioned": 0,
                                "motorola_models": "",
                                "content_length": 0,
                                "error_message": str(err)[:300],
                                "scraped_at": datetime.datetime.now().isoformat(),
                            })

                    self.db.save_batch(records_to_save)
                    processed_count += len(batch_urls)
                    console.print(
                        f"[green]✔ Batch {b_idx + 1} done[/green] | Success: {batch_success}/{len(batch_urls)} | "
                        f"Samsung: {batch_samsung} | Moto: {batch_moto} | Total Crawled: {processed_count}/{len(valid_items)}"
                    )

                    # Periodically export Excel
                    if processed_count % export_every < self.batch_size or processed_count == len(valid_items):
                        try:
                            df_current = self.db.get_all_results_df()
                            ExcelReportGenerator.export(df_current, self.excel_output)
                        except Exception as excel_err:
                            console.print(f"[yellow]Periodic export notice: {excel_err}[/yellow]")

                except Exception as e:
                    console.print(f"[bold red]Batch error at index {b_idx}:[/bold red] {e}")
                    records_to_save = []
                    for it in batch:
                        records_to_save.append({
                            "url": it["url"],
                            "domain": it["domain"],
                            "citations_change": it["citations_change"],
                            "citations_date_range": it["citations_date_range"],
                            "status": "Failed",
                            "page_title": "",
                            "is_samsung_mentioned": 0,
                            "samsung_models": "",
                            "is_motorola_mentioned": 0,
                            "motorola_models": "",
                            "content_length": 0,
                            "error_message": f"Batch exception: {str(e)[:250]}",
                            "scraped_at": datetime.datetime.now().isoformat(),
                        })
                    self.db.save_batch(records_to_save)
                    processed_count += len(batch)

        stats = self.db.get_stats()
        console.print("\n[bold green]═══ Crawl Run Completed ═══[/bold green]")
        console.print(f"Total processed in DB: {stats['total']}")
        console.print(f"Success: {stats['success']} | Failed: {stats['failed']}")
        console.print(f"Samsung Mentioned: {stats['samsung_hits']} | Motorola Mentioned: {stats['moto_hits']} | Both: {stats['both_hits']}")

        df_final = self.db.get_all_results_df()
        ExcelReportGenerator.export(df_final, self.excel_output)


def main():
    parser = argparse.ArgumentParser(description="Scrape URLs and extract Samsung & Motorola mentions using Crawl4AI")
    parser.add_argument("--csv", default=_os.path.join(DATA_DIR, "All Source URL 30K+.csv"), help="Input CSV path")
    parser.add_argument("--db", default=_os.path.join(OUTPUT_DIR, "crawl_mentions.db"), help="SQLite database path")
    parser.add_argument("--excel", default=_os.path.join(OUTPUT_DIR, "All_Source_URL_Samsung_Motorola_Mentions.xlsx"), help="Output Excel path")
    parser.add_argument("--concurrency", type=int, default=12, help="Concurrent crawl sessions (default: 12)")
    parser.add_argument("--batch-size", type=int, default=60, help="Batch size per crawl round (default: 60)")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of rows to process (e.g. 50 for testing)")
    parser.add_argument("--timeout", type=int, default=15000, help="Page timeout in ms (default: 15000)")
    parser.add_argument("--export-only", action="store_true", help="Only export current database to Excel")
    parser.add_argument("--status", action="store_true", help="Show current database statistics")

    args = parser.parse_args()

    if args.status:
        db = CheckpointDatabase(args.db)
        stats = db.get_stats()
        console.print("[bold cyan]Current Database Statistics:[/bold cyan]")
        for k, v in stats.items():
            console.print(f"  {k}: {v}")
        return

    if args.export_only:
        db = CheckpointDatabase(args.db)
        df = db.get_all_results_df()
        ExcelReportGenerator.export(df, args.excel)
        return

    pipeline = WebScraperPipeline(
        input_csv=args.csv,
        db_path=args.db,
        excel_output=args.excel,
        concurrency=args.concurrency,
        batch_size=args.batch_size,
        timeout=args.timeout,
    )

    asyncio.run(pipeline.run(limit=args.limit))


if __name__ == "__main__":
    main()
