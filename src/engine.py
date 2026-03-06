"""
Core CSV-to-XLSX conversion engine.
Handles encoding detection, leading-zero preservation, and date formatting.
"""

import csv
import io
import re
from pathlib import Path
from typing import Optional

import chardet
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import numbers


# Patterns that indicate a column should be treated as text (preserve leading zeros)
NUMERIC_TEXT_PATTERNS = [
    re.compile(r"^0\d+$"),  # starts with 0 followed by digits (e.g., 0812345678)
]

# Common date patterns for auto-detection
DATE_PATTERNS = [
    (re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$"), "%Y-%m-%d"),      # 2024-01-15
    (re.compile(r"^\d{1,2}[-/]\d{1,2}[-/]\d{4}$"), None),             # ambiguous: could be DD/MM or MM/DD
    (re.compile(r"^\d{1,2}[-/]\d{1,2}[-/]\d{2}$"), None),             # short year
    (re.compile(r"^\d{4}\d{2}\d{2}$"), "%Y%m%d"),                      # 20240115
]

# Thai month names for potential future use
THAI_MONTHS = {
    "ม.ค.": 1, "ก.พ.": 2, "มี.ค.": 3, "เม.ย.": 4,
    "พ.ค.": 5, "มิ.ย.": 6, "ก.ค.": 7, "ส.ค.": 8,
    "ก.ย.": 9, "ต.ค.": 10, "พ.ย.": 11, "ธ.ค.": 12,
}


def detect_encoding(file_path: str) -> str:
    """Detect file encoding using chardet, fallback to utf-8."""
    with open(file_path, "rb") as f:
        raw = f.read(100_000)  # read up to 100KB for detection
    result = chardet.detect(raw)
    encoding = result.get("encoding", "utf-8") or "utf-8"
    # Map common aliases
    encoding_lower = encoding.lower()
    if encoding_lower in ("ascii", "iso-8859-1", "windows-1252", "latin-1"):
        # Try utf-8 first; these encodings are often misdetected
        try:
            raw.decode("utf-8")
            return "utf-8"
        except UnicodeDecodeError:
            return encoding
    return encoding


def read_csv_to_dataframe(file_path: str) -> pd.DataFrame:
    """Read a CSV file with auto-detected encoding, returning a DataFrame with all columns as strings."""
    encoding = detect_encoding(file_path)
    with open(file_path, "r", encoding=encoding, errors="replace") as f:
        content = f.read()

    # Detect delimiter
    sniffer = csv.Sniffer()
    try:
        sample = content[:8192]
        dialect = sniffer.sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","

    # Read everything as string to preserve leading zeros
    df = pd.read_csv(
        io.StringIO(content),
        delimiter=delimiter,
        dtype=str,
        keep_default_na=False,
        engine="python",
    )
    return df


def _is_leading_zero_column(series: pd.Series) -> bool:
    """Check if a column contains values with leading zeros that should be preserved."""
    non_empty = series[series.str.strip() != ""]
    if len(non_empty) == 0:
        return False
    # Check if at least 10% of non-empty values start with '0' followed by digits
    leading_zero_count = non_empty.str.match(r"^0\d+$").sum()
    return leading_zero_count / len(non_empty) > 0.1


def _is_date_column(series: pd.Series) -> bool:
    """Heuristically check if a column looks like dates."""
    non_empty = series[series.str.strip() != ""]
    if len(non_empty) == 0:
        return False
    # Try parsing as dates
    try:
        parsed = pd.to_datetime(non_empty, format="mixed", dayfirst=True, errors="coerce")
        valid_ratio = parsed.notna().sum() / len(non_empty)
        return valid_ratio > 0.5
    except Exception:
        return False


def _detect_column_types(df: pd.DataFrame) -> dict:
    """
    Analyze columns and classify them:
    - 'text': columns with leading zeros (phone, postal code, ID)
    - 'date': columns that look like dates
    - 'auto': let Excel decide
    """
    col_types = {}
    for col in df.columns:
        if _is_leading_zero_column(df[col]):
            col_types[col] = "text"
        elif _is_date_column(df[col]):
            col_types[col] = "date"
        else:
            col_types[col] = "auto"
    return col_types


def convert_csv_to_xlsx(
    input_path: str,
    output_path: Optional[str] = None,
    date_format: str = "DD/MM/YYYY",
    progress_callback=None,
) -> str:
    """
    Convert a CSV file to a formatted XLSX file.

    Args:
        input_path: Path to the input CSV file.
        output_path: Path for the output XLSX file. If None, replaces .csv with .xlsx.
        date_format: Target date format string (DD/MM/YYYY, MM/DD/YYYY, YYYY-MM-DD).
        progress_callback: Optional callable(percent: int) for progress updates.

    Returns:
        The output file path.
    """
    if output_path is None:
        p = Path(input_path)
        output_path = str(p.with_suffix(".xlsx"))

    if progress_callback:
        progress_callback(10)

    # Step 1: Read CSV
    df = read_csv_to_dataframe(input_path)

    if progress_callback:
        progress_callback(30)

    # Step 2: Detect column types
    col_types = _detect_column_types(df)

    if progress_callback:
        progress_callback(50)

    # Step 3: Build XLSX with openpyxl for precise cell formatting
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    # Write header
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        from openpyxl.styles import Font
        cell.font = Font(bold=True)

    if progress_callback:
        progress_callback(60)

    # Map date_format to Python strftime and Excel format
    date_format_map = {
        "DD/MM/YYYY": ("%d/%m/%Y", "DD/MM/YYYY"),
        "MM/DD/YYYY": ("%m/%d/%Y", "MM/DD/YYYY"),
        "YYYY-MM-DD": ("%Y-%m-%d", "YYYY-MM-DD"),
        "YYYY/MM/DD": ("%Y/%m/%d", "YYYY/MM/DD"),
    }
    py_date_fmt, excel_date_fmt = date_format_map.get(
        date_format, ("%d/%m/%Y", "DD/MM/YYYY")
    )

    total_rows = len(df)
    # Write data rows
    for row_idx, (_, row) in enumerate(df.iterrows(), 2):
        for col_idx, col_name in enumerate(df.columns, 1):
            value = row[col_name]
            col_type = col_types.get(col_name, "auto")

            cell = ws.cell(row=row_idx, column=col_idx)

            if col_type == "text":
                # Force as text to preserve leading zeros
                cell.value = str(value)
                cell.number_format = "@"  # Text format
            elif col_type == "date" and value.strip():
                try:
                    parsed_date = pd.to_datetime(value, format="mixed", dayfirst=True)
                    cell.value = parsed_date.strftime(py_date_fmt)
                    cell.number_format = "@"  # Keep as text to preserve exact format
                except (ValueError, TypeError):
                    cell.value = str(value)
            else:
                # Auto: try to parse as number, otherwise keep as string
                stripped = value.strip()
                if stripped == "":
                    cell.value = ""
                else:
                    try:
                        if "." in stripped:
                            cell.value = float(stripped)
                        else:
                            cell.value = int(stripped)
                    except ValueError:
                        cell.value = stripped

        # Update progress (60% -> 90%)
        if progress_callback and total_rows > 0:
            pct = 60 + int(30 * (row_idx - 1) / total_rows)
            progress_callback(min(pct, 90))

    # Auto-fit column widths (approximate)
    for col_idx, col_name in enumerate(df.columns, 1):
        max_len = len(str(col_name))
        for row_idx in range(2, min(total_rows + 2, 102)):  # sample first 100 rows
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value is not None:
                max_len = max(max_len, len(str(cell_value)))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 2, 50)

    if progress_callback:
        progress_callback(95)

    # Save
    wb.save(output_path)

    if progress_callback:
        progress_callback(100)

    return output_path


def get_csv_preview(file_path: str, max_rows: int = 5) -> tuple[list[str], list[list[str]], dict]:
    """
    Get a preview of the CSV file.

    Returns:
        (columns, rows, column_types) where column_types maps col name -> 'text'|'date'|'auto'
    """
    df = read_csv_to_dataframe(file_path)
    col_types = _detect_column_types(df)
    columns = list(df.columns)
    rows = df.head(max_rows).values.tolist()
    return columns, rows, col_types
