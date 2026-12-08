"""
TRACIS — TRAC Immigration Court Filings pipeline.

Outputs (in output/):
    TRACIS_DATA_YYYYMMDD.xlsx, TRACIS_META_YYYYMMDD.xlsx, TRACIS_YYYYMMDD.ZIP

Usage:
    python main.py
"""
import os
import zipfile
from datetime import datetime

import openpyxl
import pandas as pd

import mapper
import scraper

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
DOWNLOADS_DIR = os.path.join(BASE_DIR, "downloads")
OUTPUT_PREFIX = "TRACIS"


def _datestamp() -> str:
    return datetime.now().strftime("%Y%m%d")


def _save_data(df: pd.DataFrame, datestamp: str) -> str:
    path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_DATA_{datestamp}.xlsx")
    df.to_excel(path, index=False, header=False)
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    for row in ws.iter_rows(min_row=3, min_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.##"
    wb.save(path)
    return path


def _save_metadata(datestamp: str) -> str:
    path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_META_{datestamp}.xlsx")
    pd.DataFrame(mapper.build_metadata_rows()).to_excel(path, index=False)
    return path


def _create_zip(data_path: str, meta_path: str, datestamp: str) -> str:
    path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_{datestamp}.ZIP")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(data_path, os.path.basename(data_path))
        z.write(meta_path, os.path.basename(meta_path))
    return path


def scrape() -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(DOWNLOADS_DIR, exist_ok=True)

    raw_path = scraper.fetch_data(DOWNLOADS_DIR)
    df = mapper.map_to_output(raw_path)
    print(f"[OK] Mapped {len(df) - 2} rows: {df.iat[2, 0]} .. {df.iat[len(df) - 1, 0]}")

    ds = _datestamp()
    data_path = _save_data(df, ds)
    meta_path = _save_metadata(ds)
    zip_path = _create_zip(data_path, meta_path, ds)
    for p in (data_path, meta_path, zip_path):
        print(f"[OK] {p}")


def main() -> None:
    scrape()


if __name__ == "__main__":
    main()
