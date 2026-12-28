"""Load uploaded Excel/CSV bytes into raw DataFrames.

Data is loaded *raw* (no type guessing) so the quality report can show
what is actually in the file — numbers stored as text, dates as text,
extra spaces, duplicate headers, blank columns and all. Cleaning is a
separate, explicit step the user triggers.
"""
from __future__ import annotations

import csv
import io

import pandas as pd

from .security import MAX_SHEETS, UploadError, check_shape, check_upload_size

SUPPORTED_EXTENSIONS = (".xlsx", ".xls", ".csv")


def _rows_to_frame(rows: list[list]) -> pd.DataFrame:
    """First row = headers. Duplicate/blank headers are preserved so the
    quality report can flag them; short rows are padded with None."""
    if not rows:
        return pd.DataFrame()
    headers = ["" if h is None else str(h) for h in rows[0]]
    width = max(len(headers), max((len(r) for r in rows[1:]), default=0))
    headers += [""] * (width - len(headers))
    body = []
    for r in rows[1:]:
        body.append(list(r) + [None] * (width - len(r)))
    return pd.DataFrame(body, columns=headers)


def _load_xlsx(data: bytes) -> dict[str, pd.DataFrame]:
    from openpyxl import load_workbook

    try:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as exc:  # corrupt / not really an xlsx
        raise UploadError(
            "Ye file Excel (.xlsx) ki tarah khul nahi rahi. File corrupt ho sakti hai "
            "ya extension galat hai."
        ) from exc
    if len(wb.sheetnames) > MAX_SHEETS:
        raise UploadError(f"Workbook me {len(wb.sheetnames)} sheets hain, limit {MAX_SHEETS} hai.")
    sheets: dict[str, pd.DataFrame] = {}
    for name in wb.sheetnames:
        ws = wb[name]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        # Trim fully-empty trailing rows openpyxl sometimes reports.
        while rows and all(v is None or str(v).strip() == "" for v in rows[-1]):
            rows.pop()
        sheets[name] = _rows_to_frame(rows)
    wb.close()
    return sheets


def _load_xls(data: bytes) -> dict[str, pd.DataFrame]:
    try:
        import xlrd
    except ImportError as exc:  # pragma: no cover
        raise UploadError(".xls support ke liye xlrd package chahiye.") from exc
    try:
        book = xlrd.open_workbook(file_contents=data)
    except Exception as exc:
        raise UploadError(
            "Ye file purani Excel (.xls) ki tarah khul nahi rahi. File corrupt ho sakti hai."
        ) from exc
    if book.nsheets > MAX_SHEETS:
        raise UploadError(f"Workbook me {book.nsheets} sheets hain, limit {MAX_SHEETS} hai.")
    sheets = {}
    for i in range(book.nsheets):
        sh = book.sheet_by_index(i)
        rows = [sh.row_values(r) for r in range(sh.nrows)]
        sheets[sh.name] = _rows_to_frame(rows)
    return sheets


def _load_csv(data: bytes) -> dict[str, pd.DataFrame]:
    text = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if text is None or "\x00" in text:
        raise UploadError("Ye CSV file padhi nahi ja rahi — binary/corrupt lagti hai.")
    first_line = text.splitlines()[0] if text.splitlines() else ""
    delimiter = max([",", ";", "\t", "|"], key=first_line.count)
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [row for row in reader]
    while rows and all(str(v).strip() == "" for v in rows[-1]):
        rows.pop()
    if not rows:
        raise UploadError("CSV file khaali hai — koi row nahi mili.")
    frame = _rows_to_frame(rows)
    # CSV has no types: empty string means missing.
    frame = frame.replace({"": None})
    return {"CSV_Data": frame}


def load_upload(filename: str, data: bytes) -> dict[str, pd.DataFrame]:
    """Load an uploaded file into {sheet_name: raw DataFrame}.

    Raises UploadError with a friendly Hinglish message for empty files,
    wrong extensions, corrupt files and cap violations.
    """
    check_upload_size(data)
    lower = (filename or "").lower()
    if lower.endswith(".xlsx"):
        sheets = _load_xlsx(data)
    elif lower.endswith(".xls"):
        sheets = _load_xls(data)
    elif lower.endswith(".csv"):
        sheets = _load_csv(data)
    else:
        raise UploadError(
            "Sirf .xlsx, .xls ya .csv file chalegi. "
            f"'{filename}' ka type support nahi hai."
        )
    if not sheets:
        raise UploadError("File me koi sheet nahi mili.")
    for name, df in sheets.items():
        check_shape(df, name)
    return sheets
