#!/usr/bin/env python3
"""
Messy CSV -> Clean Excel Report

Usage:
    python automate.py sample_data/sales_messy.csv
    python automate.py sample_data/sales_messy.csv output/Sales_Report.xlsx

What it does:
  1. Cleans a messy sales CSV (duplicates, bad dates, currency symbols, blanks).
  2. Writes Sales_Report.xlsx with 3 sheets: Clean Data, Summary, Rejected.
  3. Adds a bar chart of revenue by region on the Summary sheet.
"""

import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill


DATE_FORMATS = [
    "%d/%m/%Y",   # 12/01/2026  (Indian day-first)
    "%d-%m-%Y",   # 03-02-2026
    "%Y-%m-%d",   # 2026-01-15
    "%Y/%m/%d",   # 2026/02/20
    "%d.%m.%Y",
    "%m/%d/%Y",   # last resort
]

REQUIRED_COLUMNS = ["order_id", "date", "customer", "product", "quantity", "unit_price", "region"]


def parse_date(value) -> pd.Timestamp | None:
    """Try each known date format. Return Timestamp or None if unparseable."""
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None
    for fmt in DATE_FORMATS:
        try:
            return pd.to_datetime(text, format=fmt)
        except (ValueError, TypeError):
            continue
    return None


def clean_money(value) -> float | None:
    """Turn '₹1,200.' / 'Rs. 250' / '$99.50' into a float, or None if blank/bad."""
    if pd.isna(value):
        return None
    text = str(value).strip()
    text = re.sub(r"(rs\.?|inr|₹|\$|€|£)", "", text, flags=re.IGNORECASE)
    text = text.replace(",", "").strip().rstrip(".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def clean_quantity(value) -> float:
    """Missing quantity counts as 0 (kept in the report, visible to the client)."""
    if pd.isna(value) or str(value).strip() == "":
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return 0.0


def load_csv(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, dtype=str, keep_default_na=False)
    # Normalize headers: strip spaces, lower-case
    df.columns = [c.strip().lower() for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing required column(s): {', '.join(missing)}. "
            f"Found: {', '.join(df.columns) or '(none)'}"
        )
    # Strip whitespace from every text cell
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()
    df = df.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
    return df


def clean(df: pd.DataFrame):
    """Returns (clean_df, rejected_df, stats dict)."""
    rows_in = len(df)

    # 1. Exact duplicates -> drop, count
    before = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    duplicates_removed = before - len(df)

    # 2. Normalize text columns
    df["product"] = df["product"].fillna("Unknown").str.title()
    df["customer"] = df["customer"].fillna("Unknown")
    df["region"] = df["region"].fillna("Unknown")

    # 3. Money + quantity
    df["unit_price"] = df["unit_price"].apply(clean_money)
    df["quantity"] = df["quantity"].apply(clean_quantity)

    # 4. Dates -> bad rows go to Rejected with a reason (never silently dropped)
    parsed = df["date"].apply(parse_date)
    bad_mask = parsed.isna()
    rejected = df.loc[bad_mask].copy()
    rejected["rejection_reason"] = "Unparseable date: '" + df.loc[bad_mask, "date"].fillna("").astype(str) + "'"

    clean_df = df.loc[~bad_mask].copy()
    clean_df["date"] = parsed[~bad_mask].dt.strftime("%Y-%m-%d")

    # 5. Revenue
    clean_df["unit_price"] = clean_df["unit_price"].fillna(0.0)
    clean_df["revenue"] = clean_df["quantity"] * clean_df["unit_price"]

    # Coerce ids/counts to int where whole numbers
    clean_df["quantity"] = clean_df["quantity"].astype(int)
    clean_df["order_id"] = pd.to_numeric(clean_df["order_id"], errors="coerce").astype("Int64")

    stats = {
        "rows_in": rows_in,
        "duplicates_removed": duplicates_removed,
        "clean_rows": len(clean_df),
        "rejected_rows": len(rejected),
        "total_revenue": float(clean_df["revenue"].sum()) if len(clean_df) else 0.0,
    }
    return clean_df, rejected, stats


def write_report(clean_df: pd.DataFrame, rejected: pd.DataFrame, stats: dict, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)

    if len(clean_df):
        by_product = clean_df.groupby("product", as_index=False)["revenue"].sum().sort_values("revenue", ascending=False)
        best_product = f"{by_product.iloc[0]['product']} ({by_product.iloc[0]['revenue']:,.2f})"
        by_region = clean_df.groupby("region", as_index=False)["revenue"].sum().sort_values("revenue", ascending=False)
        total_units = int(clean_df["quantity"].sum())
    else:
        best_product = "n/a"
        by_region = pd.DataFrame(columns=["region", "revenue"])
        total_units = 0

    summary_rows = [
        ("Total revenue", round(stats["total_revenue"], 2)),
        ("Total cleaned orders", stats["clean_rows"]),
        ("Total units sold", total_units),
        ("Best-selling product (by revenue)", best_product),
        ("Rows read from input", stats["rows_in"]),
        ("Duplicate rows removed", stats["duplicates_removed"]),
        ("Rows rejected (bad dates)", stats["rejected_rows"]),
    ]

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # Order matters for the chart helpers below; write Summary with a table layout
        summary_df = pd.DataFrame(summary_rows, columns=["Metric", "Value"])
        summary_df.to_excel(writer, sheet_name="Summary", index=False, startrow=0)

        # Revenue-by-region table below the metrics (used by the chart)
        region_start = len(summary_rows) + 3  # 0-based row where header lands
        by_region.to_excel(writer, sheet_name="Summary", index=False, startrow=region_start)

        clean_df.to_excel(writer, sheet_name="Clean Data", index=False)
        rejected.to_excel(writer, sheet_name="Rejected", index=False)

        wb = writer.book
        ws = writer.sheets["Summary"]

        # Auto-fit-ish column widths
        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 28

        # Native openpyxl bar chart: revenue (col B) by region (col A)
        if len(by_region) > 1:
            chart = BarChart()
            chart.type = "col"
            chart.title = "Revenue by Region"
            chart.y_axis.title = "Revenue"
            chart.x_axis.title = "Region"
            chart.legend = None
            data = Reference(ws, min_col=2, min_row=region_start + 1, max_row=region_start + len(by_region))
            cats = Reference(ws, min_col=1, min_row=region_start + 2, max_row=region_start + 1 + len(by_region))
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.shape = 4
            chart.height = 7.5
            chart.width = 14
            ws.add_chart(chart, f"D{region_start + 1}")

        # Highlight rejected count if any
        if stats["rejected_rows"] > 0:
            red_fill = PatternFill(start_color="FCE4E4", end_color="FCE4E4", fill_type="solid")
            # Rejected-count metric is the last summary row (row = len(summary_rows) in 1-based)
            ws.conditional_formatting.add(
                f"B{len(summary_rows)}",
                CellIsRule(operator="greaterThan", formula=["0"], fill=red_fill),
            )


def main(argv: list[str]) -> int:
    if len(argv) < 2:
        print("Usage: python automate.py <input.csv> [output.xlsx]")
        return 2

    in_path = Path(argv[1])
    out_path = Path(argv[2]) if len(argv) > 2 else Path("output") / "Sales_Report.xlsx"

    if not in_path.exists():
        print(f"Error: input file not found: {in_path}")
        return 1
    if in_path.stat().st_size == 0:
        print(f"Error: input file is empty: {in_path}")
        return 1

    try:
        df = load_csv(in_path)
    except Exception as exc:  # noqa: BLE001 - friendly CLI message
        print(f"Error reading {in_path}: {exc}")
        return 1

    if len(df) == 0:
        print(f"Error: {in_path} has a header but no data rows.")
        return 1

    clean_df, rejected, stats = clean(df)
    write_report(clean_df, rejected, stats, out_path)

    print("=" * 52)
    print("CSV Report Automator — done")
    print(f"  Rows read:            {stats['rows_in']}")
    print(f"  Duplicates removed:   {stats['duplicates_removed']}")
    print(f"  Clean rows:           {stats['clean_rows']}")
    print(f"  Rejected rows:        {stats['rejected_rows']}  (see 'Rejected' sheet)")
    print(f"  Total revenue:        {stats['total_revenue']:,.2f}")
    print(f"  Output:               {out_path.resolve()}")
    print("=" * 52)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
