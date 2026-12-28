"""Upload limits and spreadsheet formula-injection protection.

SheetSetu processes files the user uploads. Two rules keep that safe:
1. Hard caps on file size / rows / columns, enforced before heavy work.
2. Any text cell that Excel could interpret as a formula is neutralised
   on export (CSV/Excel formula injection).
"""
from __future__ import annotations

import pandas as pd

MAX_UPLOAD_BYTES = 10 * 1024 * 1024  # 10 MB, mirrored in .streamlit/config.toml
MAX_ROWS = 50_000
MAX_COLS = 100
MAX_SHEETS = 20
AI_SESSION_CAP = 5  # optional Groq insights calls per browser session

_DANGEROUS_PREFIXES = ("=", "+", "-", "@", "\t", "\r", "|", "%")


class UploadError(ValueError):
    """Raised with a user-friendly message when an upload is rejected."""


def check_upload_size(data: bytes) -> None:
    if len(data) == 0:
        raise UploadError("File khaali hai (empty file). Ek data wali Excel/CSV file chuno.")
    if len(data) > MAX_UPLOAD_BYTES:
        raise UploadError(
            f"File bahut badi hai ({len(data) / 1024 / 1024:.1f} MB). "
            f"SheetSetu ki limit {MAX_UPLOAD_BYTES // 1024 // 1024} MB hai."
        )


def check_shape(df: pd.DataFrame, sheet_name: str = "") -> None:
    label = f"Sheet '{sheet_name}': " if sheet_name else ""
    if len(df) > MAX_ROWS:
        raise UploadError(
            f"{label}{len(df):,} rows hain, limit {MAX_ROWS:,} rows hai. "
            "File ko chhota karke dobara try karo."
        )
    if len(df.columns) > MAX_COLS:
        raise UploadError(
            f"{label}{len(df.columns)} columns hain, limit {MAX_COLS} columns hai."
        )


def sanitize_cell(value):
    """Neutralise a single cell value for safe spreadsheet export.

    Strings whose first non-space character could start a formula
    (=, +, -, @, tab, CR, |, %) get a leading apostrophe, which Excel
    and Sheets display as plain text. Real numbers/dates pass through.
    """
    if isinstance(value, str):
        stripped = value.lstrip(" ")
        if stripped[:1] in _DANGEROUS_PREFIXES:
            return "'" + value
    return value


def sanitize_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Return a copy with every string cell passed through sanitize_cell."""
    out = df.copy()
    for col in out.columns:
        if out[col].dtype == object:
            out[col] = out[col].map(sanitize_cell)
    # Headers are cells too.
    out.columns = [sanitize_cell(str(c)) for c in out.columns]
    return out
