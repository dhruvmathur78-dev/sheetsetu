import io

import pandas as pd
import pytest
from openpyxl import Workbook

from sheetsetu.loading import load_upload
from sheetsetu.quality import (
    clean_dataframe,
    filter_dataframe,
    parse_date,
    parse_number,
    quality_report,
    sort_dataframe,
)
from sheetsetu.security import MAX_UPLOAD_BYTES, UploadError, check_shape, check_upload_size
from sheetsetu.templates import sample_dirty_sales, sample_workbook_bytes


def test_sample_quality_report_counts():
    q = quality_report(sample_dirty_sales())
    assert q["rows"] == 52
    assert q["cols"] == 10
    assert q["duplicate_rows"] == 3
    assert q["blank_rows"] == 1
    assert len(q["blank_cols"]) == 1
    assert q["total_missing"] == 13  # blank column reported separately
    city = q["per_column"].set_index("Column").loc["City"]
    assert city["Extra spaces"] >= 2
    assert city["Casing variants"] >= 2
    sales = q["per_column"].set_index("Column").loc["Sales"]
    assert sales["Numbers as text"] == 2
    date = q["per_column"].set_index("Column").loc["Date"]
    assert date["Dates as text"] >= 48


def test_auto_clean_sample_before_after():
    cleaned, report = clean_dataframe(sample_dirty_sales())
    assert report["before_rows"] == 52 and report["after_rows"] == 48
    assert report["before_cols"] == 10 and report["after_cols"] == 9
    assert report["missing_remaining"] == 4  # kept, not hidden
    assert set(cleaned["City"].dropna()) == {"Jaipur", "Delhi", "Mumbai", "Pune", "Surat"}
    assert pd.api.types.is_numeric_dtype(cleaned["Sales"])
    assert pd.api.types.is_datetime64_any_dtype(cleaned["Date"])
    assert cleaned["Sales"].sum() == (cleaned["Price"] * cleaned["Quantity"]).sum()
    assert not cleaned.duplicated().any()


def test_clean_missing_strategies():
    df = pd.DataFrame({"City": ["Jaipur", None, "Delhi", "Pune"], "Sales": [100, 200, None, 400]})
    kept, _ = clean_dataframe(df, "keep")
    assert kept.isna().sum().sum() == 2
    dropped, _ = clean_dataframe(df, "drop_rows")
    assert len(dropped) == 2 and dropped.isna().sum().sum() == 0
    filled, _ = clean_dataframe(df, "fill")
    assert filled.isna().sum().sum() == 0
    assert "Unknown" in set(filled["City"])


def test_duplicate_and_blank_headers():
    df = pd.DataFrame([[1, 2, 3], [4, 5, 6]], columns=["Sales", "Sales", ""])
    q = quality_report(df)
    assert q["duplicate_headers"] == ["Sales"]
    cleaned, _ = clean_dataframe(df)
    assert list(cleaned.columns) == ["Sales", "Sales_2", "Column_3"]


def test_all_missing_column_and_single_column():
    df = pd.DataFrame({"Only": [None, None, None]})
    q = quality_report(df)
    assert q["blank_cols"] == ["Only"]
    cleaned, report = clean_dataframe(df)
    assert report["after_cols"] == 0
    single = pd.DataFrame({"Name": ["Asha", "Rohit"]})
    cleaned_single, _ = clean_dataframe(single)
    assert list(cleaned_single["Name"]) == ["Asha", "Rohit"]


def test_devanagari_and_long_text_survive_cleaning():
    long_text = "बहुत लंबा पता " * 200
    df = pd.DataFrame({"शहर": [" जयपुर ", "दिल्ली"], "पता": [long_text, "छोटा पता"]})
    cleaned, _ = clean_dataframe(df)
    assert cleaned.iloc[0]["शहर"] == "जयपुर"
    assert len(cleaned.iloc[0]["पता"]) > 1000


def test_mixed_type_column_not_force_converted():
    df = pd.DataFrame({"Code": ["101", "ABC", "202", "XYZ", "303"]})
    cleaned, _ = clean_dataframe(df)
    assert cleaned["Code"].dtype == object


def test_parse_number_and_date_variants():
    assert parse_number("₹1,250") == 1250
    assert parse_number("18%") == pytest.approx(0.18)
    assert parse_number("(500)") == -500
    assert parse_number("hello") is None
    assert parse_date("05/01/2026") == pd.Timestamp("2026-01-05")  # day-first
    assert parse_date("2026-01-05") == pd.Timestamp("2026-01-05")
    assert parse_date("not a date") is None


def test_sort_and_filter():
    df = pd.DataFrame({"City": ["Jaipur", "Delhi", "Jaipur"], "Sales": [300, 100, 200]})
    assert list(sort_dataframe(df, "Sales")["Sales"]) == [100, 200, 300]
    assert list(sort_dataframe(df, "Sales", ascending=False)["Sales"]) == [300, 200, 100]
    assert len(filter_dataframe(df, "City", "equals", "jaipur")) == 2
    assert len(filter_dataframe(df, "Sales", "greater", "150")) == 2
    assert len(filter_dataframe(df, "City", "contains", "pur")) == 2
    with pytest.raises(ValueError):
        filter_dataframe(df, "Sales", "greater", "abc")


def test_load_sample_workbook_multi_sheet():
    sheets = load_upload("sample.xlsx", sample_workbook_bytes())
    assert set(sheets) == {"Sales_Raw", "City_Info"}
    assert len(sheets["Sales_Raw"]) == 52
    assert len(sheets["City_Info"]) == 5


def test_load_csv_semicolon_and_missing():
    sheets = load_upload("data.csv", "City;Sales\nJaipur;100\nDelhi;\n".encode())
    df = sheets["CSV_Data"]
    assert list(df.columns) == ["City", "Sales"]
    assert df.iloc[1]["Sales"] is None


def test_load_rejects_empty_wrong_extension_and_corrupt():
    with pytest.raises(UploadError):
        load_upload("data.xlsx", b"")
    with pytest.raises(UploadError):
        load_upload("data.pdf", b"%PDF-1.4 fake")
    with pytest.raises(UploadError):
        load_upload("data.xlsx", b"this is not a zip file at all")
    with pytest.raises(UploadError):
        load_upload("data.csv", b"\x00\x01\x02binary")


def test_upload_caps_enforced():
    with pytest.raises(UploadError):
        check_upload_size(b"x" * (MAX_UPLOAD_BYTES + 1))
    with pytest.raises(UploadError):
        check_shape(pd.DataFrame({"a": range(50_001)}))
    with pytest.raises(UploadError):
        check_shape(pd.DataFrame(columns=[f"c{i}" for i in range(101)]))


def test_load_xlsx_duplicate_headers_preserved_for_report():
    wb = Workbook()
    ws = wb.active
    ws.append(["Sales", "Sales"])
    ws.append([100, 200])
    buffer = io.BytesIO()
    wb.save(buffer)
    sheets = load_upload("dup.xlsx", buffer.getvalue())
    df = next(iter(sheets.values()))
    assert list(df.columns) == ["Sales", "Sales"]
    assert quality_report(df)["duplicate_headers"] == ["Sales"]
