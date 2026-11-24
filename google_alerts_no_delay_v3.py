#!/usr/bin/env python3
"""
Enhanced Google Alerts RSS → Excel exporter (v3 - no delay)
- Removed unused regex code
- Added concurrency (--workers)
- No artificial delay between requests
"""

from __future__ import annotations

import argparse
import hashlib
import logging
import os
from pathlib import Path
from typing import Iterable, List, Dict, Set, Optional, Tuple
from concurrent.futures import ThreadPoolExecutor, as_completed
import time
import random
import re

import feedparser
import pandas as pd
from bs4 import BeautifulSoup
from datetime import datetime, timedelta, date, timezone
from zoneinfo import ZoneInfo
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from urllib.parse import urlparse, parse_qs, urlsplit, urlunsplit, parse_qsl, urlencode
import email.utils as eut
import socket
socket.setdefaulttimeout(30)


BLOCKED_DOMAINS = {
    "linkedin.com",
    "shine.com",
    "glassdoor.com",
    "indeed.com",
    "naukri.com",
}

DROP_QS = {
    "utm_source","utm_medium","utm_campaign","utm_term","utm_content",
    "utm_name","utm_id","utm_reader","gclid","fbclid","mc_cid","mc_eid"
}


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Export Google Alerts RSS items to Excel")
    p.add_argument("--feeds", type=Path, default=Path("google_alerts_urls.txt"))
    p.add_argument("--outdir", type=Path, default=None)
    p.add_argument("--outfile", type=Path, default=None)
    p.add_argument("--max-summary", type=int, default=2000)
    p.add_argument("--include-feed-title", action="store_true")
    p.add_argument("--verbose", action="store_true")
    p.add_argument("--workers", type=int, default=1, help="Number of concurrent workers (default: 1)")
    # Date filters
    p.add_argument("--since", type=str, help="Include items on/after this date (YYYY-MM-DD)")
    p.add_argument("--until", type=str, help="Include items on/before this date (YYYY-MM-DD)")
    p.add_argument("--days-ago", type=int, help="Shortcut: include items exactly N days ago (overrides since/until)")
    return p.parse_args()


def setup_logging(verbose: bool):
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(format="%(levelname)s: %(message)s", level=level)


def normalize_text(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"\s+", " ", s).strip()
    return s


def extract_text(html: str) -> str:
    txt = BeautifulSoup(html or "", "html.parser").get_text(" ")
    return normalize_text(txt)


def safe_desktop() -> Path:
    desktop = Path.home() / "Desktop"
    try:
        if desktop.exists() and os.access(desktop, os.W_OK):
            return desktop
    except Exception:
        pass
    return Path.cwd()


def read_feed_urls(feed_file: Path) -> List[str]:
    with feed_file.open("r", encoding="utf-8") as f:
        urls = [ln.strip() for ln in f if ln.strip()]
    return urls


def is_blocked(url: str) -> bool:
    if not url:
        return False
    try:
        u = urlparse(url)
        host = (u.netloc or "").lower()
        if ("google." in host or host.endswith("google.com")) and u.query:
            q = parse_qs(u.query)
            redir = (q.get("url") or q.get("q") or [None])[0]
            if redir:
                return is_blocked(redir)
        for d in BLOCKED_DOMAINS:
            if host == d or host.endswith("." + d) or d in url.lower():
                return True
        return False
    except Exception:
        return any(d in url.lower() for d in BLOCKED_DOMAINS)


def canonical_url(u: str) -> str:
    if not u:
        return u
    sp = urlsplit(u)
    qs = [(k, v) for k, v in parse_qsl(sp.query, keep_blank_values=True) if k not in DROP_QS]
    qs.sort()
    return urlunsplit((sp.scheme, sp.netloc.lower(), sp.path, urlencode(qs), ""))


def unique_key(entry: Dict[str, str]) -> str:
    link = canonical_url(entry.get("Link", "") or "")
    title = (entry.get("Title", "") or "")
    raw = f"{link}|{title}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def parsed_entry_date(entry) -> Optional[date]:
    ist = ZoneInfo("Asia/Kolkata")
    for k in ("published_parsed", "updated_parsed"):
        t = entry.get(k)
        if t:
            try:
                return datetime(*t[:6], tzinfo=timezone.utc).astimezone(ist).date()
            except (ValueError, TypeError, OverflowError):
                pass

    s = entry.get("published") or entry.get("updated") or ""
    if s:
        for parser in (eut.parsedate_to_datetime,
                       lambda value: datetime.fromisoformat(value.replace("Z", "+00:00"))):
            try:
                dt = parser(s)
                if dt.tzinfo is None:
                    return dt.date()
                return dt.astimezone(ist).date()
            except (ValueError, TypeError, OverflowError, AttributeError):
                pass
        try:
            return date.fromisoformat(s.split()[0])
        except (ValueError, IndexError):
            pass
    return None


def format_date_for_output(d: Optional[date]) -> str:
    return d.isoformat() if d else ""


def parse_with_retry(url: str, retries: int = 3):
    for i in range(retries):
        try:
            return feedparser.parse(url)
        except Exception:
            if i == retries - 1:
                raise
            time.sleep((2 ** i) + random.random())


def process_feed(index_url: Tuple[int, str], max_summary: int, include_feed_title: bool,
                 since: Optional[date], until: Optional[date]) -> List[Dict[str, str]]:
    index, url = index_url
    logging.info("Fetching feed %d: %s", index, url)
    try:
        feed = parse_with_retry(url, retries=3)
    except Exception as e:
        logging.error("Failed to parse feed %s: %s", url, e)
        return []

    feed_title = feed.feed.get("title", "") if getattr(feed, "feed", None) else ""
    rows = []

    for entry in getattr(feed, "entries", []) or []:
        title = extract_text(entry.get("title", ""))
        summary = extract_text(entry.get("summary", ""))
        summary = summary.replace("...", " ")
        summary = re.sub(r"\s+", " ", summary).strip()[:max_summary]

        link = entry.get("link", "")
        if is_blocked(link):
            continue

        pub_date = parsed_entry_date(entry)

        if since and pub_date and pub_date < since:
            continue
        if until and pub_date and pub_date > until:
            continue

        row = {
            "Title": title,
            "Published": format_date_for_output(pub_date),
            "Summary": summary,
        }
        if include_feed_title:
            row["Feed Title"] = extract_text(feed_title)
        row["Link"] = link

        rows.append(row)

    return rows


def collect_entries(feed_urls: Iterable[str], max_summary: int, include_feed_title: bool,
                    since: Optional[date], until: Optional[date], workers: int) -> List[Dict[str, str]]:
    seen_hashes: Set[str] = set()
    results: List[Dict[str, str]] = []

    indexed_urls = list(enumerate(feed_urls, start=1))

    if workers <= 1:
        for item in indexed_urls:
            rows = process_feed(item, max_summary, include_feed_title, since, until)
            for row in rows:
                key = unique_key(row)
                if key not in seen_hashes:
                    seen_hashes.add(key)
                    results.append(row)
    else:
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = [
                executor.submit(process_feed, item, max_summary, include_feed_title, since, until)
                for item in indexed_urls
            ]
            for future in as_completed(futures):
                rows = future.result()
                for row in rows:
                    key = unique_key(row)
                    if key not in seen_hashes:
                        seen_hashes.add(key)
                        results.append(row)

    logging.info("Collected %d items", len(results))
    return results


def write_excel(rows: List[Dict[str, str]], outfile: Path):
    if not rows:
        logging.warning("No results to write.")
        return

    df = pd.DataFrame(rows)
    cols = [c for c in df.columns if c != "Link"] + ["Link"]
    df = df[cols]

    outfile.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(outfile, index=False, engine="openpyxl")

    wb = load_workbook(outfile)
    ws = wb.active

    link_col = None
    for idx, col in enumerate(ws.iter_cols(min_row=1, max_row=1), start=1):
        if (col[0].value or "").lower() == "link":
            link_col = idx
            break

    if link_col:
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=link_col)
            url = f"{cell.value}".strip()
            if url:
                cell.hyperlink = url
                cell.font = Font(color="0000FF", underline="single")

    col_widths = {
        "Title": 60,
        "Link": 40,
        "Published": 22,
        "Summary": 100,
        "Feed Title": 35,
    }

    for j, cell in enumerate(ws[1], start=1):
        header = f"{cell.value}" if cell.value else ""
        width = col_widths.get(header, 24)
        ws.column_dimensions[get_column_letter(j)].width = width
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")

    wrap_cols = [j for j, cell in enumerate(ws[1], start=1) if (cell.value in ("Title", "Summary"))]
    for col_idx in wrap_cols:
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=col_idx).alignment = Alignment(wrap_text=True, vertical="top")

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    wb.save(outfile)
    logging.info("Saved %d rows → %s", len(rows), outfile)


def main():
    args = parse_args()
    setup_logging(args.verbose)

    if not args.feeds.exists():
        logging.error("Feed file does not exist: %s", args.feeds)
        raise SystemExit(2)

    urls = read_feed_urls(args.feeds)
    if not urls:
        logging.error("No feed URLs found.")
        raise SystemExit(2)

    since_date: Optional[date] = None
    until_date: Optional[date] = None

    if args.days_ago is not None:
        target = (datetime.now(ZoneInfo("Asia/Kolkata")).date() - timedelta(days=args.days_ago))
        since_date = target
        until_date = target
    else:
        if args.since:
            since_date = datetime.strptime(args.since, "%Y-%m-%d").date()
        if args.until:
            until_date = datetime.strptime(args.until, "%Y-%m-%d").date()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if args.outfile:
        outfile = args.outfile
    else:
        outdir = args.outdir or safe_desktop()
        outfile = outdir / f"google_alerts_{timestamp}.xlsx"

    rows = collect_entries(
        urls,
        max_summary=args.max_summary,
        include_feed_title=args.include_feed_title,
        since=since_date,
        until=until_date,
        workers=args.workers,
    )
    write_excel(rows, outfile)


if __name__ == "__main__":
    main()
