"""
Fetch IPL statistics from Cricbuzz and save the top 5 leaderboards to Excel.

Default source:
https://www.cricbuzz.com/cricket-series/9241/indian-premier-league-2026/stats

Usage:
    python ipl_stats_scraper.py
    python ipl_stats_scraper.py --output outputs/ipl_statistics.xlsx
    python ipl_stats_scraper.py --series-url "https://www.cricbuzz.com/cricket-series/9237/indian-premier-league-2025/stats"
"""

from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DEFAULT_SERIES_URL = (
    "https://www.cricbuzz.com/cricket-series/9241/"
    "indian-premier-league-2026/stats"
)

STAT_TYPES = {
    "mostRuns": "Top 5 Run Scorers",
    "mostWickets": "Top 5 Wicket Takers",
    "mostFours": "Top 5 Players with Most 4s",
    "mostSixes": "Top 5 Players with Most 6s",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


@dataclass
class StatsTable:
    title: str
    source_url: str
    headers: list[str]
    rows: list[list[Any]]


def build_stats_url(series_url: str, stats_type: str) -> str:
    base = series_url.split("?", 1)[0].rstrip("/")
    return f"{base}?statsType={stats_type}"


def find_key(node: Any, key: str) -> Any | None:
    if isinstance(node, dict):
        if key in node:
            return node[key]
        for value in node.values():
            found = find_key(value, key)
            if found is not None:
                return found
    elif isinstance(node, list):
        for item in node:
            found = find_key(item, key)
            if found is not None:
                return found
    return None


def extract_next_flight_payload(html: str) -> list[Any]:
    """Extract JSON payloads embedded by Cricbuzz/Next.js in self.__next_f.push."""
    payloads: list[Any] = []
    pattern = re.compile(r"self\.__next_f\.push\(\[1,\"(?P<payload>.*?)\"\]\)</script>", re.S)

    for match in pattern.finditer(html):
        escaped_payload = match.group("payload")
        try:
            decoded = json.loads(f'"{escaped_payload}"')
        except json.JSONDecodeError:
            continue

        if "initialStats" not in decoded:
            continue

        # The decoded string is usually a valid JSON array prefixed by a flight id, e.g. 27:[...].
        _, _, possible_json = decoded.partition(":")
        for candidate in (possible_json, decoded):
            candidate = candidate.strip()
            if not candidate:
                continue
            try:
                payloads.append(json.loads(candidate))
                break
            except json.JSONDecodeError:
                continue

    return payloads


def parse_stats_table(html: str, title: str, source_url: str, limit: int = 5) -> StatsTable:
    for payload in extract_next_flight_payload(html):
        initial_stats = find_key(payload, "initialStats")
        if not isinstance(initial_stats, dict):
            continue

        stats_list = initial_stats.get("t20StatsList") or initial_stats.get("odiStatsList")
        if not isinstance(stats_list, dict):
            continue

        headers = stats_list.get("headers")
        values = stats_list.get("values")
        if not isinstance(headers, list) or not isinstance(values, list):
            continue

        rows = []
        for item in values[:limit]:
            raw_values = item.get("values") if isinstance(item, dict) else None
            if not raw_values or len(raw_values) < 2:
                continue
            # Cricbuzz includes playerId at index 0. The displayed columns start at index 1.
            rows.append([clean_cell(value) for value in raw_values[1 : len(headers) + 1]])

        if rows:
            return StatsTable(title=title, source_url=source_url, headers=headers, rows=rows)

    raise ValueError(f"Could not parse stats table from {source_url}")


def clean_cell(value: Any) -> Any:
    if not isinstance(value, str):
        return value

    value = value.strip()
    if not value:
        return value

    if re.fullmatch(r"-?\d+", value):
        return int(value)
    if re.fullmatch(r"-?\d+\.\d+", value):
        return float(value)
    return value


def fetch_table(session: requests.Session, series_url: str, stats_type: str) -> StatsTable:
    url = build_stats_url(series_url, stats_type)
    response = session.get(url, headers=HEADERS, timeout=30)
    response.raise_for_status()
    return parse_stats_table(response.text, STAT_TYPES[stats_type], url)


def write_excel(tables: list[StatsTable], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)

    fetched_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_rows = []

        for table in tables:
            df = pd.DataFrame(table.rows, columns=table.headers)
            sheet_name = excel_sheet_name(table.title)
            df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=3)

            ws = writer.book[sheet_name]
            ws["A1"] = table.title
            ws["A2"] = f"Source: {table.source_url}"
            ws["A3"] = f"Fetched at: {fetched_at}"

            summary_rows.append(
                {
                    "Category": table.title,
                    "Leader": table.rows[0][0],
                    "Metric": metric_value(table.title, table.headers, table.rows[0]),
                    "Source": table.source_url,
                }
            )

        summary = pd.DataFrame(summary_rows)
        summary.to_excel(writer, sheet_name="Summary", index=False, startrow=2)
        ws = writer.book["Summary"]
        ws["A1"] = "IPL Statistics Automation Dashboard"
        ws["A2"] = f"Fetched at: {fetched_at}"

        for ws in writer.book.worksheets:
            format_worksheet(ws)


def metric_value(title: str, headers: list[str], row: list[Any]) -> Any:
    metric_by_title = {
        "Top 5 Run Scorers": "RUNS",
        "Top 5 Wicket Takers": "WKTS",
        "Top 5 Players with Most 4s": "4s",
        "Top 5 Players with Most 6s": "6s",
    }
    metric = metric_by_title.get(title)
    if metric in headers:
        return row[headers.index(metric)]
    return row[-1]


def excel_sheet_name(title: str) -> str:
    replacements = {
        "Top 5 ": "",
        "Players with ": "",
        "Run Scorers": "Runs",
        "Wicket Takers": "Wickets",
        "Most 4s": "Most Fours",
        "Most 6s": "Most Sixes",
    }
    name = title
    for old, new in replacements.items():
        name = name.replace(old, new)
    return name[:31]


def format_worksheet(ws) -> None:
    title_fill = PatternFill("solid", fgColor="006B4F")
    header_fill = PatternFill("solid", fgColor="DDEFE8")
    title_font = Font(color="FFFFFF", bold=True, size=14)
    header_font = Font(bold=True)

    ws.freeze_panes = "A5" if ws.title != "Summary" else "A4"

    max_col = ws.max_column
    if ws["A1"].value:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws["A1"].fill = title_fill
        ws["A1"].font = title_font
        ws["A1"].alignment = Alignment(horizontal="center")

    header_row = 4 if ws.title != "Summary" else 3
    for cell in ws[header_row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_length = 0
        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_length + 2, 12), 70)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Fetch IPL stats from Cricbuzz and save them to Excel.")
    parser.add_argument(
        "--series-url",
        default=DEFAULT_SERIES_URL,
        help="Cricbuzz IPL series stats URL. Defaults to IPL 2026.",
    )
    parser.add_argument(
        "--output",
        default="outputs/ipl_statistics.xlsx",
        help="Path for the generated Excel file.",
    )
    parser.add_argument("--top", type=int, default=5, help="Number of rows to keep per leaderboard.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    session = requests.Session()

    tables = []
    for stats_type in STAT_TYPES:
        table = fetch_table(session, args.series_url, stats_type)
        tables.append(
            StatsTable(
                title=table.title,
                source_url=table.source_url,
                headers=table.headers,
                rows=table.rows[: args.top],
            )
        )

    output_path = Path(args.output)
    write_excel(tables, output_path)
    print(f"Saved IPL statistics to {output_path.resolve()}")


if __name__ == "__main__":
    main()
