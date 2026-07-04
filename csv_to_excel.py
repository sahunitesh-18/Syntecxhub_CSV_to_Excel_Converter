#!/usr/bin/env python3
"""
CSV to Excel Converter
------------------------
Reads a CSV file, cleans/normalizes the data, and exports it to a
formatted .xlsx file using pandas and openpyxl.

Features:
- CLI flags for input file and output path
- Missing value handling (fill / drop options)
- Automatic date parsing for date-like columns
- Simple column renaming support via a mapping file or inline flag
- Logging and clear error messages for bad/missing files
- Auto-adjusted column widths in the output Excel file

Usage:
    python csv_to_excel.py -i data.csv -o data.xlsx
    python csv_to_excel.py -i data.csv -o data.xlsx --fillna "N/A"
    python csv_to_excel.py -i data.csv -o data.xlsx --rename "old_name:new_name,old2:new2"
    python csv_to_excel.py -i data.csv -o data.xlsx --dropna
"""

import argparse
import logging
import os
import sys

import pandas as pd
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("csv_to_excel")


def parse_args():
    parser = argparse.ArgumentParser(
        description="Convert a CSV file into a cleaned, formatted Excel (.xlsx) file."
    )
    parser.add_argument("-i", "--input", required=True, help="Path to the input CSV file")
    parser.add_argument("-o", "--output", required=True, help="Path to the output XLSX file")
    parser.add_argument(
        "--rename",
        default=None,
        help="Comma-separated old:new column rename pairs, e.g. 'dob:date_of_birth,amt:amount'",
    )
    parser.add_argument(
        "--fillna",
        default=None,
        help="Value to fill missing/empty cells with (e.g. 'N/A' or 0). "
        "If not provided, missing values are left as blank.",
    )
    parser.add_argument(
        "--dropna",
        action="store_true",
        help="Drop rows that contain any missing values (runs before --fillna).",
    )
    parser.add_argument(
        "--sheet-name",
        default="Sheet1",
        help="Name of the sheet in the output Excel file (default: Sheet1)",
    )
    return parser.parse_args()


def validate_input_file(path: str):
    if not os.path.exists(path):
        logger.error(f"Input file not found: {path}")
        sys.exit(1)
    if not path.lower().endswith(".csv"):
        logger.error(f"Input file must be a .csv file, got: {path}")
        sys.exit(1)
    if os.path.getsize(path) == 0:
        logger.error(f"Input file is empty: {path}")
        sys.exit(1)


def load_csv(path: str) -> pd.DataFrame:
    try:
        df = pd.read_csv(path)
    except pd.errors.EmptyDataError:
        logger.error("CSV file has no columns/data to parse.")
        sys.exit(1)
    except pd.errors.ParserError as e:
        logger.error(f"Could not parse CSV file — check formatting. Details: {e}")
        sys.exit(1)
    except UnicodeDecodeError:
        logger.warning("UTF-8 decoding failed, retrying with 'latin1' encoding...")
        try:
            df = pd.read_csv(path, encoding="latin1")
        except Exception as e:
            logger.error(f"Failed to read CSV even with fallback encoding: {e}")
            sys.exit(1)

    if df.empty:
        logger.error("CSV file was read but contains no rows.")
        sys.exit(1)

    logger.info(f"Loaded CSV with {len(df)} rows and {len(df.columns)} columns.")
    return df


def clean_column_names(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(c).strip().replace("\n", " ") for c in df.columns]
    return df


def rename_columns(df: pd.DataFrame, rename_arg: str) -> pd.DataFrame:
    if not rename_arg:
        return df
    mapping = {}
    for pair in rename_arg.split(","):
        if ":" not in pair:
            logger.warning(f"Skipping invalid rename pair (expected old:new): '{pair}'")
            continue
        old, new = pair.split(":", 1)
        mapping[old.strip()] = new.strip()

    missing = [k for k in mapping if k not in df.columns]
    for m in missing:
        logger.warning(f"Rename column '{m}' not found in CSV — skipping.")
        mapping.pop(m, None)

    df = df.rename(columns=mapping)
    if mapping:
        logger.info(f"Renamed columns: {mapping}")
    return df


def try_parse_dates(df: pd.DataFrame) -> pd.DataFrame:
    """Attempt to auto-detect and parse date-like columns."""
    for col in df.columns:
        if df[col].dtype == object:
            col_lower = col.lower()
            looks_like_date = any(
                key in col_lower for key in ["date", "dob", "time", "created", "updated"]
            )
            if looks_like_date:
                parsed = pd.to_datetime(df[col], errors="coerce")
                # Only apply if a reasonable fraction of values parsed successfully
                if parsed.notna().mean() > 0.5:
                    df[col] = parsed
                    logger.info(f"Parsed column '{col}' as dates.")
                else:
                    logger.warning(
                        f"Column '{col}' looked date-like but most values failed to parse; left as-is."
                    )
    return df


def handle_missing_values(df: pd.DataFrame, dropna: bool, fillna_value):
    missing_count = df.isna().sum().sum()
    if missing_count > 0:
        logger.info(f"Found {missing_count} missing values across the dataset.")
    else:
        logger.info("No missing values found.")

    if dropna:
        before = len(df)
        df = df.dropna()
        dropped = before - len(df)
        logger.info(f"Dropped {dropped} rows containing missing values.")

    if fillna_value is not None:
        df = df.fillna(fillna_value)
        logger.info(f"Filled remaining missing values with: '{fillna_value}'")

    return df


def export_to_excel(df: pd.DataFrame, output_path: str, sheet_name: str):
    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet_name)
            worksheet = writer.sheets[sheet_name]

            # Auto-adjust column widths based on content length
            for i, col in enumerate(df.columns, start=1):
                if len(df) > 0:
                    content_max = df[col].apply(
                        lambda v: len(str(v)) if pd.notna(v) else 0
                    ).max()
                else:
                    content_max = 0
                max_len = max(content_max, len(str(col))) + 2
                worksheet.column_dimensions[get_column_letter(i)].width = min(max_len, 50)

            # Bold header row
            for cell in worksheet[1]:
                cell.font = Font(bold=True)

    except PermissionError:
        logger.error(
            f"Permission denied writing to '{output_path}'. "
            "Is the file open in Excel? Close it and try again."
        )
        sys.exit(1)
    except Exception as e:
        logger.error(f"Failed to write Excel file: {e}")
        sys.exit(1)

    logger.info(f"Successfully exported {len(df)} rows to '{output_path}'.")


def main():
    args = parse_args()

    logger.info(f"Starting conversion: {args.input} -> {args.output}")
    validate_input_file(args.input)

    df = load_csv(args.input)
    df = clean_column_names(df)
    df = rename_columns(df, args.rename)
    df = try_parse_dates(df)
    df = handle_missing_values(df, args.dropna, args.fillna)

    export_to_excel(df, args.output, args.sheet_name)
    logger.info("Done.")


if __name__ == "__main__":
    main()