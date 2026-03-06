"""Tests for the CSV conversion engine."""

import csv
import os
import tempfile

import pandas as pd
import pytest

from src.engine import (
    convert_csv_to_xlsx,
    detect_encoding,
    get_csv_preview,
    read_csv_to_dataframe,
)


@pytest.fixture
def sample_csv(tmp_path):
    """Create a sample CSV file with various data types."""
    file_path = tmp_path / "test.csv"
    with open(file_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Name", "Phone", "PostalCode", "Amount", "Date"])
        writer.writerow(["Alice", "0812345678", "01234", "1500.50", "2024-01-15"])
        writer.writerow(["Bob", "0998765432", "00100", "2300", "2024-02-20"])
        writer.writerow(["Charlie", "0651234567", "10110", "450.75", "2024-03-01"])
        writer.writerow(["Diana", "0712345678", "02150", "3200", "15/04/2024"])
        writer.writerow(["Eve", "0891234567", "00120", "890.25", "2024-05-10"])
    return str(file_path)


@pytest.fixture
def thai_csv(tmp_path):
    """Create a CSV with Thai content."""
    file_path = tmp_path / "thai.csv"
    with open(file_path, "w", encoding="utf-8-sig", newline="") as f:  # BOM
        writer = csv.writer(f)
        writer.writerow(["ชื่อ", "เบอร์โทร", "ยอดเงิน"])
        writer.writerow(["สมชาย", "0812345678", "1500"])
        writer.writerow(["สมหญิง", "0998765432", "2500"])
    return str(file_path)


def test_detect_encoding_utf8(sample_csv):
    enc = detect_encoding(sample_csv)
    assert enc.lower().replace("-", "") in ("utf8", "ascii")


def test_detect_encoding_utf8_bom(thai_csv):
    enc = detect_encoding(thai_csv)
    assert "utf" in enc.lower()


def test_read_csv_all_string(sample_csv):
    df = read_csv_to_dataframe(sample_csv)
    assert len(df) == 5
    assert list(df.columns) == ["Name", "Phone", "PostalCode", "Amount", "Date"]
    # All values should be string-like dtype
    for col in df.columns:
        assert pd.api.types.is_string_dtype(df[col])


def test_leading_zeros_preserved(sample_csv):
    df = read_csv_to_dataframe(sample_csv)
    # Phone numbers should start with 0
    assert df["Phone"].iloc[0] == "0812345678"
    assert df["PostalCode"].iloc[0] == "01234"


def test_convert_csv_to_xlsx(sample_csv, tmp_path):
    output = str(tmp_path / "output.xlsx")
    result = convert_csv_to_xlsx(sample_csv, output_path=output)
    assert result == output
    assert os.path.exists(output)
    assert os.path.getsize(output) > 0


def test_convert_preserves_leading_zeros(sample_csv, tmp_path):
    """Verify that the XLSX output preserves leading zeros in phone/postal columns."""
    import openpyxl

    output = str(tmp_path / "output.xlsx")
    convert_csv_to_xlsx(sample_csv, output_path=output)

    wb = openpyxl.load_workbook(output)
    ws = wb.active

    # Phone column (B) should have leading zeros
    phone_val = ws.cell(row=2, column=2).value
    assert str(phone_val).startswith("0"), f"Phone should start with 0, got: {phone_val}"

    # PostalCode column (C) should have leading zeros
    postal_val = ws.cell(row=2, column=3).value
    assert str(postal_val).startswith("0"), f"PostalCode should start with 0, got: {postal_val}"


def test_convert_default_output_path(sample_csv):
    result = convert_csv_to_xlsx(sample_csv)
    expected = sample_csv.replace(".csv", ".xlsx")
    assert result == expected
    assert os.path.exists(result)
    os.remove(result)  # cleanup


def test_convert_with_date_format(sample_csv, tmp_path):
    output = str(tmp_path / "dated.xlsx")
    result = convert_csv_to_xlsx(sample_csv, output_path=output, date_format="YYYY-MM-DD")
    assert os.path.exists(result)


def test_progress_callback(sample_csv, tmp_path):
    output = str(tmp_path / "progress.xlsx")
    progress_values = []

    def on_progress(pct):
        progress_values.append(pct)

    convert_csv_to_xlsx(sample_csv, output_path=output, progress_callback=on_progress)
    assert len(progress_values) > 0
    assert progress_values[-1] == 100
    assert all(0 <= p <= 100 for p in progress_values)


def test_get_csv_preview(sample_csv):
    columns, rows, col_types = get_csv_preview(sample_csv, max_rows=3)
    assert len(columns) == 5
    assert len(rows) == 3
    assert "Phone" in col_types
    assert col_types["Phone"] == "text"


def test_thai_csv_conversion(thai_csv, tmp_path):
    output = str(tmp_path / "thai_out.xlsx")
    result = convert_csv_to_xlsx(thai_csv, output_path=output)
    assert os.path.exists(result)

    import openpyxl
    wb = openpyxl.load_workbook(result)
    ws = wb.active
    # Check Thai content preserved
    assert ws.cell(row=1, column=1).value == "ชื่อ"
    assert ws.cell(row=2, column=1).value == "สมชาย"


def test_semicolon_delimiter(tmp_path):
    """Test CSV with semicolon delimiter."""
    file_path = tmp_path / "semi.csv"
    with open(file_path, "w", encoding="utf-8", newline="") as f:
        f.write("Name;Phone;Amount\n")
        f.write("Alice;0812345678;1500\n")
        f.write("Bob;0998765432;2500\n")

    output = str(tmp_path / "semi.xlsx")
    result = convert_csv_to_xlsx(str(file_path), output_path=output)
    assert os.path.exists(result)

    import openpyxl
    wb = openpyxl.load_workbook(result)
    ws = wb.active
    assert ws.cell(row=1, column=1).value == "Name"
    assert ws.cell(row=1, column=2).value == "Phone"


def test_empty_values(tmp_path):
    """Test CSV with empty cells."""
    file_path = tmp_path / "empty.csv"
    with open(file_path, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Name", "Phone", "Email"])
        writer.writerow(["Alice", "0812345678", ""])
        writer.writerow(["", "0998765432", "bob@test.com"])

    output = str(tmp_path / "empty.xlsx")
    result = convert_csv_to_xlsx(str(file_path), output_path=output)
    assert os.path.exists(result)
