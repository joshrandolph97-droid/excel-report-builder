#!/usr/bin/env python3
"""Build a clean Excel sales report from a messy CSV/Excel export.

Usage:
    python report_builder.py sample_data/messy_sales.csv --out output/sales_report.xlsx
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd

EMPTY_MARKERS = {"", "n/a", "na", "null", "none", "-", "--", "unknown"}


def normalize_column(name: str) -> str:
    name = str(name).strip().lower()
    name = re.sub(r"[^a-z0-9]+", "_", name)
    return name.strip("_")


def load_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(path, dtype=str)
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def clean_sales(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [normalize_column(c) for c in df.columns]

    for col in df.columns:
        cleaned = df[col].astype(str).str.strip()
        df[col] = cleaned.mask(cleaned.str.lower().isin(EMPTY_MARKERS))

    if "order_date" in df.columns:
        df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce", format="mixed")

    for col in ("quantity", "unit_price"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    if {"quantity", "unit_price"}.issubset(df.columns):
        df["revenue"] = df["quantity"] * df["unit_price"]

    return df


def build_summaries(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    valid = df.dropna(subset=["revenue"]) if "revenue" in df.columns else df

    summary = pd.DataFrame(
        [
            {"metric": "rows_in", "value": len(df)},
            {"metric": "rows_with_revenue", "value": len(valid)},
            {"metric": "total_revenue", "value": round(float(valid["revenue"].sum()), 2) if "revenue" in valid else 0},
            {"metric": "total_units", "value": int(valid["quantity"].sum()) if "quantity" in valid else 0},
            {"metric": "average_order_value", "value": round(float(valid["revenue"].mean()), 2) if len(valid) else 0},
            {"metric": "missing_customers", "value": int(df["customer"].isna().sum()) if "customer" in df else 0},
            {"metric": "missing_prices", "value": int(df["unit_price"].isna().sum()) if "unit_price" in df else 0},
        ]
    )

    def grouped(column: str) -> pd.DataFrame:
        if column not in valid.columns:
            return pd.DataFrame(columns=[column, "orders", "units", "revenue"])
        return (
            valid.groupby(column, dropna=False)
            .agg(orders=("revenue", "size"), units=("quantity", "sum"), revenue=("revenue", "sum"))
            .reset_index()
            .sort_values("revenue", ascending=False)
        )

    issues = df[df.isna().any(axis=1)].copy() if len(df) else df.copy()

    return {
        "Summary": summary,
        "By Product": grouped("product"),
        "By Category": grouped("category"),
        "By Region": grouped("region"),
        "By Customer": grouped("customer"),
        "Cleaned Data": df,
        "Issues": issues,
    }


def write_workbook(sheets: dict[str, pd.DataFrame], out: Path) -> None:
    out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)
            worksheet = writer.sheets[name[:31]]
            worksheet.freeze_panes = "A2"
            for column_cells in worksheet.columns:
                max_len = max(len(str(cell.value or "")) for cell in column_cells)
                worksheet.column_dimensions[column_cells[0].column_letter].width = min(max_len + 2, 42)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("input", type=Path, help="CSV or Excel sales export")
    parser.add_argument("--out", type=Path, default=Path("output/sales_report.xlsx"))
    args = parser.parse_args(argv)

    if not args.input.exists():
        print(f"error: {args.input} not found", file=sys.stderr)
        return 1

    cleaned = clean_sales(load_file(args.input))
    sheets = build_summaries(cleaned)
    write_workbook(sheets, args.out)

    total = sheets["Summary"].loc[sheets["Summary"]["metric"] == "total_revenue", "value"].iloc[0]
    print(f"Wrote {args.out} from {len(cleaned)} rows. Total revenue: ${total:,.2f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
