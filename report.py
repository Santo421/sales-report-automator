"""
Sales Report Automator
----------------------
Merges every Excel (.xlsx) and CSV file in a folder into one clean,
formatted Excel report with summary sheets.

Usage:
    python report.py input_folder
    python report.py input_folder -o monthly_report.xlsx
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

REQUIRED_COLUMNS = ["date", "region", "product", "quantity", "unit_price"]

# Common alternative header names -> standard name
COLUMN_ALIASES = {
    "order date": "date", "sale date": "date",
    "area": "region", "territory": "region",
    "item": "product", "product name": "product",
    "qty": "quantity", "units": "quantity",
    "price": "unit_price", "unit price": "unit_price",
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
MONEY_FORMAT = '"$"#,##0.00'


def load_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    df.columns = [str(c).strip().lower() for c in df.columns]
    df = df.rename(columns=COLUMN_ALIASES)
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"missing columns: {', '.join(missing)}")
    df = df[REQUIRED_COLUMNS].copy()
    df["source_file"] = path.name
    return df


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    before = len(df)
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(
        df["unit_price"].astype(str).str.replace(r"[$,]", "", regex=True),
        errors="coerce",
    )
    for col in ("region", "product"):
        df[col] = df[col].astype(str).str.strip().str.title()
    df = df.dropna(subset=["date", "quantity", "unit_price"])
    df = df[df["quantity"] > 0]
    df = df.drop_duplicates(subset=REQUIRED_COLUMNS)
    df["revenue"] = df["quantity"] * df["unit_price"]
    df = df.sort_values("date").reset_index(drop=True)
    return df, before - len(df)


def build_summaries(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    by_region = (
        df.groupby("region", as_index=False)
        .agg(orders=("revenue", "size"), units=("quantity", "sum"), revenue=("revenue", "sum"))
        .sort_values("revenue", ascending=False)
    )
    by_product = (
        df.groupby("product", as_index=False)
        .agg(units=("quantity", "sum"), revenue=("revenue", "sum"))
        .sort_values("revenue", ascending=False)
    )
    by_month = (
        df.assign(month=df["date"].dt.to_period("M").astype(str))
        .groupby("month", as_index=False)
        .agg(orders=("revenue", "size"), revenue=("revenue", "sum"))
    )
    return {"By Region": by_region, "By Product": by_product, "By Month": by_month}


def style_sheet(ws, money_cols: set[str]) -> None:
    headers = [cell.value for cell in ws[1]]
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for idx, name in enumerate(headers, start=1):
        letter = get_column_letter(idx)
        width = max(len(str(name)), *(len(str(c.value or "")) for c in ws[letter])) + 3
        ws.column_dimensions[letter].width = min(width, 40)
        if name in money_cols:
            for cell in ws[letter][1:]:
                cell.number_format = MONEY_FORMAT
        if name == "date":
            for cell in ws[letter][1:]:
                cell.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_report(df, summaries, overview, out_path: Path) -> None:
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        overview.to_excel(writer, sheet_name="Overview", index=False)
        for name, table in summaries.items():
            table.to_excel(writer, sheet_name=name, index=False)
        df.to_excel(writer, sheet_name="All Data", index=False)
        for ws in writer.book.worksheets:
            style_sheet(ws, money_cols={"revenue", "unit_price"})


def main() -> int:
    parser = argparse.ArgumentParser(description="Merge sales files into one Excel report.")
    parser.add_argument("input_folder", type=Path)
    parser.add_argument("-o", "--output", type=Path, default=Path("sales_report.xlsx"))
    args = parser.parse_args()

    files = sorted(
        p for p in args.input_folder.glob("*")
        if p.suffix.lower() in (".csv", ".xlsx") and not p.name.startswith("~$")
    )
    if not files:
        print(f"No .csv or .xlsx files found in {args.input_folder}")
        return 1

    frames, skipped = [], []
    for path in files:
        try:
            frames.append(load_file(path))
            print(f"  loaded  {path.name}")
        except Exception as exc:  # report bad files, keep going
            skipped.append(f"{path.name} ({exc})")
            print(f"  SKIPPED {path.name}: {exc}")
    if not frames:
        print("No usable files.")
        return 1

    df, removed = clean(pd.concat(frames, ignore_index=True))
    summaries = build_summaries(df)
    overview = pd.DataFrame(
        {
            "metric": [
                "Report generated", "Files merged", "Files skipped",
                "Rows removed in cleaning", "Total orders", "Total units", "Total revenue",
                "Date range",
            ],
            "value": [
                datetime.now().strftime("%Y-%m-%d %H:%M"), len(frames), len(skipped),
                removed, len(df), int(df["quantity"].sum()), f"${df['revenue'].sum():,.2f}",
                f"{df['date'].min():%Y-%m-%d} to {df['date'].max():%Y-%m-%d}",
            ],
        }
    )
    write_report(df, summaries, overview, args.output)
    print(f"\nDone: {len(df)} rows, ${df['revenue'].sum():,.2f} revenue -> {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
