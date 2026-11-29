"""Regenerate the example workbooks.

Creates a quarterly sales export and then renders the report that the README
shows, so the sample can be rebuilt after the layout changes.

    python examples/make_sample.py
"""

from __future__ import annotations

import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from report_toolkit import Aggregation, ColumnSpec, ReportConfig, build_report  # noqa: E402

REGIONS = ["north", "south", "east", "west", "central"]
PRODUCTS = ["widget", "gadget", "sprocket", "gizmo", "doodad"]
UNITS = [1, 2, 3, 5, 8, 13]
REVENUE = [12.5, 40.0, 99.9, 150.0, 320.75, 480.0]

ROWS = 6000
START = date(2026, 7, 1)


def build_source(path: Path, rows: int = ROWS) -> Path:
    random.seed(18)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "sales"
    sheet.append(["order_id", "date", "region", "product", "revenue_usd", "units"])
    for index in range(1, rows + 1):
        sheet.append(
            [
                f"ORD-{index:05d}",
                START + timedelta(days=index % 92),
                random.choice(REGIONS),
                random.choice(PRODUCTS),
                random.choice(REVENUE),
                random.choice(UNITS),
            ]
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def build_example(source: Path, target: Path) -> Path:
    config = ReportConfig(
        title="Q3 Sales",
        columns=[
            ColumnSpec("Region", "region", width=16),
            ColumnSpec("Product", "product", width=16),
            ColumnSpec("Revenue", "revenue_usd", number_format="#,##0.00"),
            ColumnSpec("Units", "units", number_format="#,##0"),
        ],
        aggregations=[
            Aggregation("revenue_usd", "sum"),
            Aggregation("units", "sum"),
        ],
        group_by="region",
    )
    return build_report(config, [source], target)


if __name__ == "__main__":
    examples = ROOT / "examples"
    source = build_source(examples / "sales-q3.xlsx")
    output = build_example(source, examples / "report-q3.xlsx")
    print(f"source: {source} ({source.stat().st_size:,} bytes)")
    print(f"report: {output} ({output.stat().st_size:,} bytes)")
