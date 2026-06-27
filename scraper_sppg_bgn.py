#!/usr/bin/env python3
"""Scraper Data SPPG Operasional dari bgn.go.id."""

from __future__ import annotations

import re
from typing import Iterable, List, Optional, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

SOURCE_URLS = ("https://bgn.go.id", "https://www.bgn.go.id")
OUTPUT_FILE = "sppg_operasional.xlsx"
KEYWORD_PATTERN = re.compile(r"sppg|operasional", re.IGNORECASE)


def normalize_text(value: str) -> str:
    return " ".join(value.split())


def fetch_page(url: str) -> Tuple[Optional[BeautifulSoup], Optional[str]]:
    try:
        response = requests.get(url, timeout=30)
        response.raise_for_status()
        return BeautifulSoup(response.text, "html.parser"), None
    except requests.RequestException as exc:
        return None, str(exc)


def extract_table_rows(soup: BeautifulSoup) -> List[List[str]]:
    for table in soup.find_all("table"):
        rows: List[List[str]] = []
        for tr in table.find_all("tr"):
            cells = tr.find_all(["th", "td"])
            if not cells:
                continue
            row = [normalize_text(cell.get_text(" ", strip=True)) for cell in cells]
            if any(row):
                rows.append(row)
        if len(rows) > 1:
            return rows
    return []


def extract_keyword_rows(soup: BeautifulSoup) -> List[List[str]]:
    seen = set()
    rows: List[List[str]] = [["No", "Data"]]

    for text_node in soup.find_all(string=KEYWORD_PATTERN):
        parent = text_node.find_parent(["li", "tr", "p", "article", "section", "div"])
        if parent is None:
            continue

        text = normalize_text(parent.get_text(" ", strip=True))
        if not text or text in seen:
            continue
        seen.add(text)
        rows.append([str(len(rows)), text])

    return rows if len(rows) > 1 else []


def rows_to_sheet(rows: Iterable[Iterable[str]], output_file: str) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "SPPG Operasional"

    for row in rows:
        worksheet.append(list(row))

    workbook.save(output_file)


def main() -> None:
    soup = None
    last_error = None
    for source_url in SOURCE_URLS:
        soup, last_error = fetch_page(source_url)
        if soup is not None:
            break

    rows: List[List[str]] = []
    if soup is not None:
        rows = extract_table_rows(soup)

    if soup is not None and not rows:
        rows = extract_keyword_rows(soup)

    if not rows:
        message = "Data SPPG Operasional tidak ditemukan pada halaman sumber."
        if last_error:
            message = f"Gagal mengambil data: {last_error}"
        rows = [["Keterangan"], [message]]

    rows_to_sheet(rows, OUTPUT_FILE)
    print(f"Berhasil membuat {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
