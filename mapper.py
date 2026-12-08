"""
TRACIS mapper — raw graph.php JSON -> 2-header-row output format.

Raw file layout (downloads/tracis_graph_fymon_count.json):
    {
      "title": "", "x_axis_label": "Month and Year NTA Dated",
      "y_axis_label": {"number": "All Cases", "percent": "Percent"},
      "timeline": [ {"fymon": "2000-10", "number": 13542, "percent": "100.0000"}, ... ]
    }
One entry per month (consecutive, oldest first). `fymon` is already YYYY-MM.

Output (matches reference TRACIS_DATA_YYYYMMDD.xlsx):
    row 0: [None, CODE]
    row 1: [None, DESCRIPTION]
    rows : [YYYY-MM, int]
"""
import json
import re

import pandas as pd

COLUMN_HEADERS = {
    "codes": [None, "TRACIS.PROCEEDINGSFILEDIMMIGRATIONCOURT.M"],
    "descriptions": [None, "New Proceedings Filed in Immigration Court"],
}

_PERIOD_RE = re.compile(r"^(\d{4})-(\d{2})$")


def parse_period(val) -> str | None:
    """'2000-10' -> '2000-10'; anything else -> None."""
    m = _PERIOD_RE.match(str(val).strip())
    if not m or not 1 <= int(m.group(2)) <= 12:
        return None
    return f"{m.group(1)}-{m.group(2)}"


def parse_value(raw) -> int | None:
    if raw is None or raw == "":
        return None
    try:
        return int(round(float(str(raw).replace(",", ""))))
    except ValueError:
        return None


def map_to_output(file_path: str) -> pd.DataFrame:
    with open(file_path, encoding="utf-8") as f:
        data = json.load(f)

    rows = {}
    for item in data["timeline"]:
        period = parse_period(item.get("fymon"))
        value = parse_value(item.get("number"))
        if period is None:
            print(f"[WARN] Skipping unparseable period: {item!r}")
            continue
        rows[period] = value
    if not rows:
        raise ValueError("No data rows parsed from " + file_path)

    periods = sorted(rows)
    _check_consecutive(periods)

    out = [COLUMN_HEADERS["codes"], COLUMN_HEADERS["descriptions"]]
    out += [[p, rows[p]] for p in periods]
    return pd.DataFrame(out)


def _check_consecutive(periods: list[str]) -> None:
    idx = [int(p[:4]) * 12 + int(p[5:]) for p in periods]
    gaps = [(periods[i], periods[i + 1]) for i in range(len(idx) - 1) if idx[i + 1] - idx[i] != 1]
    if gaps:
        print(f"[WARN] Non-consecutive months: {gaps[:10]}")


def build_metadata_rows() -> list[dict]:
    rows = []
    for code, desc in zip(COLUMN_HEADERS["codes"][1:], COLUMN_HEADERS["descriptions"][1:]):
        rows.append({
            "CODE": code,
            "DESCRIPTION": desc,
            "FREQUENCY": "Monthly",
            "UNIT": "Number",
            "SOURCE_NAME": "TRAC Immigration — Immigration Court Filings (All Cases)",
            "SOURCE_URL": "https://tracreports.org/phptools/immigration/ntanew/",
            "DATASET": "TRACIS",
            "NEXT_RELEASE_DATE": "",
        })
    return rows
