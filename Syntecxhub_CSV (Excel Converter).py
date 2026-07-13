import argparse
import logging
import sys
from pathlib import Path

import pandas as pd


def setup_logging(verbose: bool) -> logging.Logger:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )
    return logging.getLogger("csv2xlsx")


def parse_rename_map(rename_str: str) -> dict:
    """Parse 'old:new,old2:new2' into a dict."""
    mapping = {}
    if not rename_str:
        return mapping
    for pair in rename_str.split(","):
        pair = pair.strip()
        if not pair:
            continue
        if ":" not in pair:
            raise ValueError(f"Invalid rename mapping '{pair}'. Use old:new format.")
        old, new = pair.split(":", 1)
        mapping[old.strip()] = new.strip()
    return mapping


def clean_dataframe(df, date_cols, fillna_value, drop_empty_rows, logger):
    # Normalize column names and strip whitespace from text cells
    df.columns = [str(c).strip() for c in df.columns]
    text_cols = [c for c in df.columns if df[c].dtype == "object" or pd.api.types.is_string_dtype(df[c])]
    for col in text_cols:
        df[col] = df[col].astype(str).str.strip().replace({"nan": pd.NA, "None": pd.NA, "": pd.NA})

    # Parse requested date columns
    for col in date_cols:
        if col not in df.columns:
            logger.warning(f"Date column '{col}' not found in CSV; skipping.")
            continue
        before_na = df[col].isna().sum()
        df[col] = pd.to_datetime(df[col], errors="coerce")
        after_na = df[col].isna().sum()
        if after_na > before_na:
            logger.warning(f"Column '{col}': {after_na - before_na} value(s) could not be parsed as dates.")

    total_missing = int(df.isna().sum().sum())
    if total_missing:
        logger.info(f"Found {total_missing} missing value(s) across the dataset.")

    if drop_empty_rows:
        before = len(df)
        df = df.dropna(how="all")
        dropped = before - len(df)
        if dropped:
            logger.info(f"Dropped {dropped} completely empty row(s).")

    if fillna_value is not None:
        df = df.fillna(fillna_value)
        logger.info(f"Filled remaining missing values with '{fillna_value}'.")

    return df


def read_csv_safely(input_path: Path, logger: logging.Logger) -> pd.DataFrame:
    try:
        return pd.read_csv(input_path)
    except pd.errors.EmptyDataError:
        logger.error(f"Input file is empty: {input_path}")
        sys.exit(1)
    except pd.errors.ParserError as e:
        logger.error(f"Failed to parse CSV (malformed file): {e}")
        sys.exit(1)
    except UnicodeDecodeError:
        logger.warning("UTF-8 decoding failed, retrying with latin-1 encoding...")
        try:
            return pd.read_csv(input_path, encoding="latin-1")
        except Exception as e:
            logger.error(f"Failed to read CSV with fallback encoding: {e}")
            sys.exit(1)
    except Exception as e:
        logger.error(f"Unexpected error reading CSV: {e}")
        sys.exit(1)


def convert(input_path, output_path, date_cols, rename_map, fillna_value, drop_empty_rows, sheet_name, logger):
    input_path = Path(input_path)
    output_path = Path(output_path)

    if not input_path.exists():
        logger.error(f"Input file not found: {input_path}")
        sys.exit(1)
    if input_path.suffix.lower() != ".csv":
        logger.warning(f"Input file does not have a .csv extension: {input_path}")

    df = read_csv_safely(input_path, logger)
    logger.info(f"Loaded '{input_path.name}' with {len(df)} rows and {len(df.columns)} columns.")

    if rename_map:
        missing_cols = [c for c in rename_map if c not in df.columns]
        if missing_cols:
            logger.warning(f"Rename source column(s) not found: {missing_cols}")
        df = df.rename(columns=rename_map)
        logger.info(f"Renamed columns: {rename_map}")

    df = clean_dataframe(df, date_cols, fillna_value, drop_empty_rows, logger)

    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=sheet_name)
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(df.columns, start=1):
                max_len = max(
                    df[col].astype(str).map(len).max() if len(df) else 0,
                    len(str(col)),
                ) + 2
                ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max_len, 50)
    except Exception as e:
        logger.error(f"Failed to write Excel file: {e}")
        sys.exit(1)

    logger.info(f"Saved cleaned data to '{output_path}' ({len(df)} rows).")


def main():
    parser = argparse.ArgumentParser(description="Convert a CSV file into a cleaned, normalized .xlsx workbook.")
    parser.add_argument("-i", "--input", required=True, help="Path to the input CSV file.")
    parser.add_argument("-o", "--output", required=True, help="Path to the output .xlsx file.")
    parser.add_argument("--date-cols", default="", help="Comma-separated column names to parse as dates.")
    parser.add_argument("--rename", default="", help="Comma-separated old:new column rename pairs, e.g. 'dob:date_of_birth,amt:amount'.")
    parser.add_argument("--fillna", default=None, help="Value to fill remaining missing cells with (e.g. 0 or 'N/A').")
    parser.add_argument("--drop-empty-rows", action="store_true", help="Drop rows that are completely empty.")
    parser.add_argument("--sheet-name", default="Sheet1", help="Name of the Excel sheet (default: Sheet1).")
    parser.add_argument("-v", "--verbose", action="store_true", help="Enable verbose (debug) logging.")

    args = parser.parse_args()
    logger = setup_logging(args.verbose)

    date_cols = [c.strip() for c in args.date_cols.split(",") if c.strip()]
    try:
        rename_map = parse_rename_map(args.rename)
    except ValueError as e:
        logger.error(str(e))
        sys.exit(1)

    convert(
        input_path=args.input,
        output_path=args.output,
        date_cols=date_cols,
        rename_map=rename_map,
        fillna_value=args.fillna,
        drop_empty_rows=args.drop_empty_rows,
        sheet_name=args.sheet_name,
        logger=logger,
    )


if __name__ == "__main__":
    main()