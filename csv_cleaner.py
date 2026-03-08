"""
csv_cleaner.py — CSV Data Cleaner & Excel Exporter
----------------------------------------------------
Reads a CSV file, cleans/normalizes data (missing values, date parsing,
column renames), and exports the result to an .xlsx file.

Usage:
    python csv_cleaner.py -i data.csv -o output.xlsx [options]
    python csv_cleaner.py --help

CLI Arguments:
    -i / --input        Path to the input CSV file (required)
    -o / --output       Path to the output .xlsx file (required)
    --rename            Column rename pairs: OldName=NewName (repeatable)
    --date-cols         Comma-separated list of columns to parse as dates
    --fill-value        Value used to fill numeric NaN cells (default: 0)
    --drop-empty-rows   Drop rows where ALL values are missing
    --sheet             Excel sheet name (default: Sheet1)

Examples:
    python csv_cleaner.py -i sales.csv -o sales_clean.xlsx
    python csv_cleaner.py -i data.csv -o data.xlsx --date-cols date,created_at
    python csv_cleaner.py -i data.csv -o data.xlsx --rename "Full Name=name" --rename "Salary $=salary"
"""

import argparse
import logging
import sys
from pathlib import Path

import pandas as pd


# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------

def setup_logging(verbose: bool = False) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        level=level,
        handlers=[logging.StreamHandler(sys.stdout)],
    )


# ---------------------------------------------------------------------------
# I/O helpers
# ---------------------------------------------------------------------------

def read_csv(path: str) -> pd.DataFrame:
    """Read a CSV file and return a DataFrame. Raises on failure."""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    if p.suffix.lower() != ".csv":
        raise ValueError(f"Expected a .csv file, got: {p.suffix}")
    if p.stat().st_size == 0:
        raise ValueError(f"Input file is empty: {path}")

    try:
        df = pd.read_csv(p, encoding="utf-8")
    except UnicodeDecodeError:
        logging.warning("UTF-8 decode failed, retrying with latin-1 encoding.")
        df = pd.read_csv(p, encoding="latin-1")
    except pd.errors.EmptyDataError:
        raise ValueError(f"CSV file has no parseable data: {path}")
    except pd.errors.ParserError as exc:
        raise ValueError(f"CSV parse error in '{path}': {exc}") from exc

    logging.info(f"Loaded '{path}' — {df.shape[0]} rows × {df.shape[1]} columns.")
    return df


def export_xlsx(df: pd.DataFrame, path: str, sheet: str = "Sheet1") -> None:
    """Export a DataFrame to an Excel .xlsx file."""
    p = Path(path)
    if p.suffix.lower() not in {".xlsx", ".xls"}:
        raise ValueError(f"Output must be an .xlsx file, got: {p.suffix}")

    p.parent.mkdir(parents=True, exist_ok=True)

    try:
        with pd.ExcelWriter(p, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet)
    except PermissionError:
        raise PermissionError(
            f"Cannot write to '{path}'. The file may be open in another application."
        )

    logging.info(f"Exported {df.shape[0]} rows to '{path}' (sheet: '{sheet}').")


# ---------------------------------------------------------------------------
# Data cleaning pipeline
# ---------------------------------------------------------------------------

def normalize_column_names(df: pd.DataFrame) -> pd.DataFrame:
    """Strip whitespace and normalize column names to snake_case."""
    df.columns = (
        df.columns.str.strip()
        .str.lower()
        .str.replace(r"[\s\-/]+", "_", regex=True)
        .str.replace(r"[^\w]", "", regex=True)
    )
    logging.debug(f"Normalized column names: {list(df.columns)}")
    return df


def rename_columns(df: pd.DataFrame, renames: dict[str, str]) -> pd.DataFrame:
    """Apply explicit column renames (after normalization)."""
    if not renames:
        return df

    # Normalize the rename keys the same way columns were normalized
    def _norm(s: str) -> str:
        import re
        s = s.strip().lower()
        s = re.sub(r"[\s\-/]+", "_", s)
        s = re.sub(r"[^\w]", "", s)
        return s

    normalized_renames = {_norm(k): v.strip() for k, v in renames.items()}
    missing = [k for k in normalized_renames if k not in df.columns]
    if missing:
        logging.warning(f"Rename targets not found in columns: {missing}")

    df = df.rename(columns=normalized_renames)
    logging.info(f"Renamed columns: {normalized_renames}")
    return df


def handle_missing_values(
    df: pd.DataFrame, fill_value: float = 0, drop_empty_rows: bool = False
) -> pd.DataFrame:
    """
    Fill missing values:
      - Numeric columns → fill with fill_value
      - String/object columns → fill with empty string
    Optionally drop rows where every column is NaN.
    """
    before = df.isnull().sum().sum()

    if drop_empty_rows:
        df = df.dropna(how="all")
        logging.info(f"Dropped {df.index.size} all-NaN rows (before drop check).")

    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    object_cols = df.select_dtypes(include=["object", "string"]).columns.tolist()

    df[numeric_cols] = df[numeric_cols].fillna(fill_value)
    df[object_cols] = df[object_cols].fillna("")

    after = df.isnull().sum().sum()
    logging.info(f"Missing values handled: {before} → {after} NaNs remaining.")
    return df


def parse_date_columns(df: pd.DataFrame, date_cols: list[str]) -> pd.DataFrame:
    """Attempt to parse specified columns as datetime, warn on failure."""
    for col in date_cols:
        if col not in df.columns:
            logging.warning(f"Date column '{col}' not found — skipping.")
            continue
        try:
            df[col] = pd.to_datetime(df[col], format="mixed", dayfirst=False)
            logging.info(f"Parsed '{col}' as datetime.")
        except Exception as exc:
            logging.warning(f"Could not parse '{col}' as datetime: {exc}")
    return df


def remove_duplicate_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Remove exact duplicate rows and log how many were dropped."""
    before = len(df)
    df = df.drop_duplicates()
    dropped = before - len(df)
    if dropped:
        logging.info(f"Removed {dropped} duplicate row(s).")
    return df


def strip_string_whitespace(df: pd.DataFrame) -> pd.DataFrame:
    """Strip leading/trailing whitespace from all string cells."""
    obj_cols = df.select_dtypes(include=["object", "string"]).columns
    df[obj_cols] = df[obj_cols].apply(lambda s: s.str.strip())
    return df


# ---------------------------------------------------------------------------
# Argument parsing
# ---------------------------------------------------------------------------

def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="csv_cleaner",
        description="Clean a CSV file and export it as an Excel (.xlsx) workbook.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("-i", "--input", required=True, help="Path to the input CSV file.")
    parser.add_argument("-o", "--output", required=True, help="Path for the output .xlsx file.")
    parser.add_argument(
        "--rename",
        action="append",
        default=[],
        metavar="OLD=NEW",
        help="Rename a column: OldName=NewName. Can be repeated.",
    )
    parser.add_argument(
        "--date-cols",
        default="",
        help="Comma-separated column names to parse as dates.",
    )
    parser.add_argument(
        "--fill-value",
        type=float,
        default=0.0,
        help="Value to fill numeric NaN cells with (default: 0).",
    )
    parser.add_argument(
        "--drop-empty-rows",
        action="store_true",
        help="Drop rows where every column is NaN.",
    )
    parser.add_argument(
        "--sheet",
        default="Sheet1",
        help="Excel worksheet name (default: Sheet1).",
    )
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Enable DEBUG-level logging.",
    )
    return parser.parse_args(argv)


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------

def run(args: argparse.Namespace) -> int:
    """Execute the full clean-and-export pipeline. Returns 0 on success, 1 on error."""
    setup_logging(args.verbose)

    # Parse rename pairs
    renames: dict[str, str] = {}
    for pair in args.rename:
        if "=" not in pair:
            logging.error(f"Invalid --rename value '{pair}'. Expected format: OldName=NewName")
            return 1
        old, _, new = pair.partition("=")
        renames[old] = new

    # Parse date column list
    date_cols = [c.strip() for c in args.date_cols.split(",") if c.strip()]

    try:
        # 1. Read
        df = read_csv(args.input)

        # 2. Strip whitespace from string cells
        df = strip_string_whitespace(df)

        # 3. Normalize column names
        df = normalize_column_names(df)

        # 4. Explicit renames
        df = rename_columns(df, renames)

        # 5. Parse date columns
        df = parse_date_columns(df, date_cols)

        # 6. Remove duplicates
        df = remove_duplicate_rows(df)

        # 7. Handle missing values
        df = handle_missing_values(df, fill_value=args.fill_value, drop_empty_rows=args.drop_empty_rows)

        # 8. Export
        export_xlsx(df, args.output, sheet=args.sheet)

        logging.info("Done! ✓")
        return 0

    except FileNotFoundError as exc:
        logging.error(f"File not found: {exc}")
    except ValueError as exc:
        logging.error(f"Data error: {exc}")
    except PermissionError as exc:
        logging.error(f"Permission denied: {exc}")
    except Exception as exc:
        logging.error(f"Unexpected error: {exc}", exc_info=True)

    return 1


if __name__ == "__main__":
    sys.exit(run(parse_args()))
