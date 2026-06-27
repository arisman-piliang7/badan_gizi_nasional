"""
Scraper Data SPPG Operasional - bgn.go.id
==========================================
Cara pakai:
1. Install dependensi:
   pip install requests beautifulsoup4 openpyxl

2. Jalankan script:
   python scraper_sppg_bgn.py

Output: sppg_operasional.xlsx
"""

import re
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import time
import sys

BASE_URL = "https://www.bgn.go.id/operasional-sppg/"
OUTPUT_FILE = "sppg_operasional.xlsx"
DELAY_SECONDS = 0.5  # jeda antar request agar tidak kena rate limit

# ============================================================
# FALLBACK: jika deteksi otomatis gagal, angka ini dipakai.
# Sesuaikan dengan angka terakhir di pagination website.
# ============================================================
TOTAL_PAGES_MANUAL = 2806

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}


def get_total_pages(session):
    resp = session.get(
        BASE_URL, params={"page": 1, "search": ""}, headers=HEADERS, timeout=15
    )
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    last_page = 1

    # Metode 1: cari semua <a href="?page=X&search=">
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if "page=" in href:
            text = a.get_text(strip=True)
            if text.isdigit():
                last_page = max(last_page, int(text))
            m = re.search(r"page=(\d+)", href)
            if m:
                last_page = max(last_page, int(m.group(1)))

    if last_page > 1:
        print(f"  Deteksi otomatis berhasil: {last_page} halaman")
        return last_page, soup

    # Metode 2: cari angka besar di teks HTML
    print("  Metode 1 gagal, coba parsing teks HTML...")
    for text in soup.stripped_strings:
        if text.isdigit() and int(text) > 100:
            last_page = max(last_page, int(text))

    if last_page > 1:
        print(f"  Deteksi dari teks HTML: {last_page} halaman")
        return last_page, soup

    # Metode 3: pakai nilai manual
    print(
        f"  Deteksi otomatis gagal. Menggunakan TOTAL_PAGES_MANUAL = {TOTAL_PAGES_MANUAL}"
    )
    return TOTAL_PAGES_MANUAL, soup


def parse_rows(soup):
    rows = []
    table = soup.find("table")
    if not table:
        return rows
    for tr in table.select("tbody tr"):
        cells = [td.get_text(strip=True) for td in tr.find_all("td")]
        if cells:
            rows.append(cells)
    return rows


def scrape_all():
    session = requests.Session()

    print("Mengambil halaman pertama & menghitung total halaman...")
    try:
        total_pages, first_soup = get_total_pages(session)
    except Exception as e:
        print(f"Gagal mengakses website: {e}")
        sys.exit(1)

    print(f"Total halaman: {total_pages}")

    all_rows = parse_rows(first_soup)
    print(f"Halaman 1/{total_pages} — {len(all_rows)} baris")

    for page in range(2, total_pages + 1):
        try:
            resp = session.get(
                BASE_URL,
                params={"page": page, "search": ""},
                headers=HEADERS,
                timeout=15,
            )
            resp.raise_for_status()
            soup = BeautifulSoup(resp.text, "html.parser")
            rows = parse_rows(soup)
            all_rows.extend(rows)
            if page % 10 == 0 or page == total_pages:
                print(
                    f"Halaman {page}/{total_pages} — total terkumpul: {len(all_rows)} baris"
                )
        except Exception as e:
            print(f"  [!] Error di halaman {page}: {e} — dilewati")

        time.sleep(DELAY_SECONDS)

    return all_rows


def save_to_excel(all_rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data SPPG"

    col_headers = [
        "No",
        "Provinsi SPPG",
        "Kab./Kota SPPG",
        "Kecamatan SPPG",
        "Kelurahan/Desa SPPG",
        "Alamat SPPG",
        "Nama SPPG",
    ]

    header_fill = PatternFill("solid", start_color="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col, h in enumerate(col_headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center

    ws.row_dimensions[1].height = 30

    data_font = Font(name="Arial", size=10)
    wrap = Alignment(vertical="top", wrap_text=True)
    stripe = PatternFill("solid", start_color="EBF3FB")

    for row_idx, row_data in enumerate(all_rows, 2):
        padded = row_data + [""] * max(0, len(col_headers) - len(row_data))
        for col_idx, value in enumerate(padded[: len(col_headers)], 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = data_font
            cell.alignment = wrap
        if row_idx % 2 == 0:
            for col_idx in range(1, len(col_headers) + 1):
                ws.cell(row=row_idx, column=col_idx).fill = stripe

    col_widths = [6, 22, 22, 22, 22, 45, 35]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(OUTPUT_FILE)
    print(f"\nSelesai! Tersimpan di: {OUTPUT_FILE}")
    print(f"Total baris data: {len(all_rows)}")


if __name__ == "__main__":
    print("=" * 55)
    print("  Scraper SPPG Operasional - bgn.go.id")
    print("=" * 55)
    data = scrape_all()
    if data:
        save_to_excel(data)
    else:
        print("Tidak ada data yang berhasil diambil.")
