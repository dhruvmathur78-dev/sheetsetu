"""Data quality report, one-click auto-clean, sort and filter.

Cleaning philosophy: never silently destroy data. Auto-Clean fixes
formatting problems (spaces, duplicate rows, blank rows/columns,
numbers/dates stored as text, casing variants) and reports exactly
what changed with before/after counts. Missing values are *kept* by
default — filling them is an explicit user choice.
"""
from __future__ import annotations

import re
from collections import Counter
from datetime import datetime

import numpy as np
import pandas as pd

MISSING_STRINGS = {"", "nan", "none", "null", "n/a", "na", "-", "--"}
_DATE_HINT = re.compile(r"[/.\-]|\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b", re.I)
_DATE_FORMATS = (
    "%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y",
    "%d/%m/%y", "%d-%m-%y", "%d %b %Y", "%d-%b-%Y", "%d %B %Y",
    "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M",
)


def is_missing(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and np.isnan(value):
        return True
    if isinstance(value, str) and value.strip().lower() in MISSING_STRINGS:
        return True
    return False


def parse_number(value):
    """Parse a number stored as text: '₹1,250', '18%', '(500)', ' 42 '."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float, np.integer, np.floating)):
        return None if (isinstance(value, float) and np.isnan(value)) else float(value)
    if not isinstance(value, str):
        return None
    text = value.strip().replace(",", "").replace(" ", "")
    text = re.sub(r"^[₹$€£]", "", text)
    percent = text.endswith("%")
    if percent:
        text = text[:-1]
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1]
    if not re.fullmatch(r"[+-]?\d+(\.\d+)?", text):
        return None
    number = float(text)
    if negative:
        number = -number
    if percent:
        number /= 100.0
    return number


def parse_date(value):
    """Parse a date stored as text. Indian day-first formats win."""
    if isinstance(value, (datetime, pd.Timestamp)):
        return pd.Timestamp(value)
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not _DATE_HINT.search(text):
        return None
    for fmt in _DATE_FORMATS:
        try:
            return pd.Timestamp(datetime.strptime(text, fmt))
        except ValueError:
            continue
    return None


def _column_series(df: pd.DataFrame, pos: int) -> pd.Series:
    return df.iloc[:, pos]


def quality_report(df: pd.DataFrame) -> dict:
    """Full quality picture of a raw frame. Returns summary + per-column table."""
    rows, cols = len(df), len(df.columns)
    headers = [str(c) for c in df.columns]
    duplicate_headers = sorted({h for h, n in Counter(headers).items() if n > 1 and h.strip()})
    blank_header_cols = [i for i, h in enumerate(headers) if not h.strip()]

    blank_rows = 0
    seen_rows: Counter = Counter()
    for _, row in df.iterrows():
        values = tuple("" if is_missing(v) else str(v).strip() for v in row.tolist())
        if all(v == "" for v in values):
            blank_rows += 1
        seen_rows[values] += 1
    duplicate_rows = sum(n - 1 for n in seen_rows.values() if n > 1)

    per_column = []
    blank_cols = []
    total_missing = 0
    for pos in range(cols):
        series = _column_series(df, pos)
        values = series.tolist()
        missing = sum(1 for v in values if is_missing(v))
        present = [v for v in values if not is_missing(v)]
        if present:  # fully blank columns are reported separately
            total_missing += missing
        if not present:
            blank_cols.append(headers[pos] or f"(column {pos + 1})")
        numbers_as_text = sum(
            1 for v in present if isinstance(v, str) and parse_number(v) is not None
        )
        dates_as_text = sum(
            1 for v in present if isinstance(v, str) and parse_date(v) is not None
        )
        extra_spaces = sum(
            1 for v in present if isinstance(v, str) and v != v.strip()
        )
        # Casing variants: 'Jaipur' / 'JAIPUR' / 'jaipur' in one column.
        case_groups: dict[str, set] = {}
        for v in present:
            if isinstance(v, str):
                case_groups.setdefault(v.strip().lower(), set()).add(v.strip())
        casing_variants = sum(len(s) - 1 for s in case_groups.values() if len(s) > 1)
        types_present = set()
        for v in present:
            if isinstance(v, bool):
                types_present.add("boolean")
            elif isinstance(v, (int, float, np.integer, np.floating)):
                types_present.add("number")
            elif isinstance(v, (datetime, pd.Timestamp)):
                types_present.add("date")
            elif parse_number(v) is not None:
                types_present.add("number-as-text")
            elif parse_date(v) is not None:
                types_present.add("date-as-text")
            else:
                types_present.add("text")
        if not present:
            inferred = "empty"
        elif types_present <= {"number", "number-as-text"}:
            inferred = "number"
        elif types_present <= {"date", "date-as-text"}:
            inferred = "date"
        elif types_present == {"text"}:
            inferred = "text"
        else:
            inferred = "mixed (" + ", ".join(sorted(types_present)) + ")"
        per_column.append(
            {
                "Column": headers[pos] or f"(blank header {pos + 1})",
                "Type": inferred,
                "Missing": missing,
                "Missing %": round(100 * missing / rows, 1) if rows else 0.0,
                "Unique values": len({str(v).strip() for v in present}),
                "Numbers as text": numbers_as_text,
                "Dates as text": dates_as_text,
                "Extra spaces": extra_spaces,
                "Casing variants": casing_variants,
            }
        )

    return {
        "rows": rows,
        "cols": cols,
        "total_missing": total_missing,
        "duplicate_rows": duplicate_rows,
        "blank_rows": blank_rows,
        "blank_cols": blank_cols,
        "blank_header_cols": blank_header_cols,
        "duplicate_headers": duplicate_headers,
        "per_column": pd.DataFrame(per_column),
    }


def _clean_headers(headers: list[str]) -> tuple[list[str], list[str]]:
    notes = []
    cleaned, seen = [], Counter()
    for i, header in enumerate(headers):
        name = re.sub(r"\s+", " ", str(header)).strip()
        if not name:
            name = f"Column_{i + 1}"
            notes.append(f"Blank header ko '{name}' naam diya")
        seen[name] += 1
        if seen[name] > 1:
            new_name = f"{name}_{seen[name]}"
            notes.append(f"Duplicate header '{name}' ko '{new_name}' kiya")
            name = new_name
        cleaned.append(name)
    return cleaned, notes


def clean_dataframe(
    df: pd.DataFrame, missing_strategy: str = "keep"
) -> tuple[pd.DataFrame, dict]:
    """One-click auto-clean. Returns (cleaned, report).

    missing_strategy: 'keep' (default), 'drop_rows', or 'fill'
    (numeric median + text 'Unknown') — only when the user asks.
    """
    changes: list[str] = []
    before_rows, before_cols = len(df), len(df.columns)
    work = df.copy()

    # 1. Drop fully blank columns, then blank rows.
    keep_positions = []
    for pos in range(len(work.columns)):
        values = _column_series(work, pos).tolist()
        if all(is_missing(v) for v in values):
            changes.append(
                f"Blank column '{work.columns[pos] or pos + 1}' hataya"
            )
        else:
            keep_positions.append(pos)
    work = work.iloc[:, keep_positions]

    blank_row_mask = work.apply(
        lambda row: all(is_missing(v) for v in row.tolist()), axis=1
    ) if len(work) else pd.Series([], dtype=bool)
    n_blank = int(blank_row_mask.sum()) if len(work) else 0
    if n_blank:
        work = work.loc[~blank_row_mask]
        changes.append(f"{n_blank} blank row(s) hataye")

    # 2. Headers.
    headers, header_notes = _clean_headers([str(c) for c in work.columns])
    work.columns = headers
    changes.extend(header_notes)

    # 3. Trim text, normalise missing markers to None.
    trimmed = 0
    for col in work.columns:
        if work[col].dtype == object:
            def _tidy(v):
                nonlocal trimmed
                if isinstance(v, str):
                    if v.strip().lower() in MISSING_STRINGS:
                        return None
                    tidied = re.sub(r"\s+", " ", v).strip()
                    if tidied != v:
                        trimmed += 1
                    return tidied
                return v
            work[col] = work[col].map(_tidy)
    if trimmed:
        changes.append(f"{trimmed} cell(s) ke extra spaces saaf kiye")

    # 4. Casing variants -> most frequent form (categorical-ish columns).
    for col in work.columns:
        if work[col].dtype != object:
            continue
        present = [v for v in work[col].tolist() if isinstance(v, str)]
        if not present or len(set(present)) > 100:
            continue
        groups: dict[str, Counter] = {}
        for v in present:
            groups.setdefault(v.lower(), Counter())[v] += 1
        mapping = {}
        for counter in groups.values():
            if len(counter) > 1:
                canonical = counter.most_common(1)[0][0]
                for variant in counter:
                    if variant != canonical:
                        mapping[variant] = canonical
        if mapping:
            work[col] = work[col].map(lambda v: mapping.get(v, v) if isinstance(v, str) else v)
            changes.append(
                f"'{col}' me casing ek jaisi ki ({', '.join(sorted(mapping))} → sahi form)"
            )

    # 5. Type conversion: >=80% of present values parse -> convert column.
    for col in work.columns:
        if work[col].dtype != object:
            continue
        present = [v for v in work[col].tolist() if not is_missing(v)]
        if not present:
            continue
        numbers = [parse_number(v) for v in present]
        if sum(n is not None for n in numbers) >= 0.8 * len(present):
            work[col] = work[col].map(
                lambda v: parse_number(v) if not is_missing(v) else None
            )
            work[col] = pd.to_numeric(work[col], errors="coerce")
            changes.append(f"'{col}' ko number banaya (text me tha)")
            continue
        dates = [parse_date(v) for v in present]
        if sum(d is not None for d in dates) >= 0.8 * len(present):
            work[col] = work[col].map(
                lambda v: parse_date(v) if not is_missing(v) else pd.NaT
            )
            work[col] = pd.to_datetime(work[col], errors="coerce")
            changes.append(f"'{col}' ko date banaya (text me tha)")

    # 6. Exact duplicate rows (after tidying, so ' Jaipur' == 'Jaipur').
    dup_mask = work.duplicated(keep="first")
    n_dup = int(dup_mask.sum())
    if n_dup:
        work = work.loc[~dup_mask]
        changes.append(f"{n_dup} duplicate row(s) hataye")

    # 7. Missing values — only as the user chose.
    missing_before = int(work.isna().sum().sum())
    if missing_strategy == "drop_rows" and missing_before:
        before = len(work)
        work = work.dropna()
        changes.append(f"Missing value wali {before - len(work)} row(s) hatayi (tumhari choice)")
    elif missing_strategy == "fill" and missing_before:
        for col in work.columns:
            if pd.api.types.is_numeric_dtype(work[col]):
                work[col] = work[col].fillna(work[col].median())
            elif pd.api.types.is_datetime64_any_dtype(work[col]):
                work[col] = work[col].fillna(work[col].median())
            else:
                work[col] = work[col].fillna("Unknown")
        changes.append("Missing values bhare: number me median, text me 'Unknown' (tumhari choice)")
    elif missing_before:
        changes.append(
            f"{missing_before} missing value(s) waise hi rakhe — data chhupaya nahi gaya"
        )

    work = work.reset_index(drop=True)
    report = {
        "before_rows": before_rows,
        "before_cols": before_cols,
        "after_rows": len(work),
        "after_cols": len(work.columns),
        "changes": changes,
        "missing_remaining": int(work.isna().sum().sum()),
    }
    return work, report


def sort_dataframe(df: pd.DataFrame, column: str, ascending: bool = True) -> pd.DataFrame:
    if column not in df.columns:
        raise ValueError(f"Column '{column}' data me nahi hai.")
    return df.sort_values(
        by=column, ascending=ascending, na_position="last", kind="mergesort"
    ).reset_index(drop=True)


def filter_dataframe(
    df: pd.DataFrame, column: str, operator: str, value
) -> pd.DataFrame:
    """operator: equals, not_equals, contains, greater, less, is_missing, not_missing."""
    if column not in df.columns:
        raise ValueError(f"Column '{column}' data me nahi hai.")
    series = df[column]
    if operator == "is_missing":
        mask = series.map(is_missing)
    elif operator == "not_missing":
        mask = ~series.map(is_missing)
    elif operator == "contains":
        mask = series.astype(str).str.contains(str(value), case=False, na=False)
    elif operator in ("equals", "not_equals"):
        numeric_value = parse_number(value)
        if pd.api.types.is_numeric_dtype(series) and numeric_value is not None:
            mask = series == numeric_value
        else:
            mask = series.astype(str).str.strip().str.lower() == str(value).strip().lower()
        if operator == "not_equals":
            mask = ~mask
    elif operator in ("greater", "less"):
        numeric_value = parse_number(value)
        if numeric_value is None:
            raise ValueError("Greater/less filter ke liye number likho.")
        numeric_series = pd.to_numeric(series, errors="coerce")
        mask = numeric_series > numeric_value if operator == "greater" else numeric_series < numeric_value
    else:
        raise ValueError(f"Unknown filter operator: {operator}")
    return df.loc[mask.fillna(False)].reset_index(drop=True)
