"""
TRACIS scraper — TRAC Immigration Court Filings (New Proceedings / NTAs).

Page:  https://tracreports.org/phptools/immigration/ntanew/
The page's bar chart (ntanew.js, Vue + D3) is fed by a JSON endpoint:

    graph.php?stat=count&timescale=fymon&timeunit=number

    stat=count       -> All Cases            (dep = Deportation Cases)
    timescale=fymon  -> by Month and Year    (fy = by Fiscal Year)
    timeunit=number  -> Number               (percent = Percent)
    No state/custody/represented params      -> "All" for every filter

Plain requests works (no browser, no cookies). Download only — mapper.py parses.

Usage: imported by main.py  (fetch_data(downloads_dir) -> path to raw JSON)
"""
import json
import os
import time

import requests

PAGE_URL = "https://tracreports.org/phptools/immigration/ntanew/"
DATA_URL = PAGE_URL + "graph.php"
PARAMS = {"stat": "count", "timescale": "fymon", "timeunit": "number"}
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": PAGE_URL,
}


def fetch_data(downloads_dir: str = "downloads", retries: int = 3) -> str:
    """Download the chart JSON to downloads_dir and return its local path."""
    os.makedirs(downloads_dir, exist_ok=True)
    last_err = None
    for attempt in range(1, retries + 1):
        try:
            r = requests.get(DATA_URL, params=PARAMS, headers=HEADERS, timeout=60)
            r.raise_for_status()
            data = r.json()  # validate it is JSON before saving
            if not data.get("timeline"):
                raise ValueError("Response has no 'timeline' entries")
            path = os.path.join(downloads_dir, "tracis_graph_fymon_count.json")
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
            print(f"[OK] Downloaded {len(data['timeline'])} months -> {path}")
            return path
        except Exception as e:  # network / HTTP / JSON errors
            last_err = e
            print(f"[WARN] Attempt {attempt}/{retries} failed: {e}")
            time.sleep(5 * attempt)
    raise RuntimeError(f"Failed to download {DATA_URL}: {last_err}")
