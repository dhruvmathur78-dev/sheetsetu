"""Sheet connect / lookup without remembering formulas.

Pick a left sheet, a right sheet and the matching key columns; SheetSetu
joins them (like VLOOKUP/XLOOKUP would), reports matched vs unmatched
rows, and shows the equivalent XLOOKUP, VLOOKUP and INDEX+MATCH
formulas for the same setup.
"""
from __future__ import annotations

import re

import pandas as pd
from openpyxl.utils import get_column_letter

from .quality import is_missing


def _norm_key(value) -> str | None:
    if is_missing(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip().lower()


def _norm_name(name: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def suggest_key_pairs(left: pd.DataFrame, right: pd.DataFrame) -> list[dict]:
    """Rank likely key-column pairs by name match + value overlap."""
    suggestions = []
    for left_col in left.columns:
        left_keys = {_norm_key(v) for v in left[left_col].tolist()} - {None}
        for right_col in right.columns:
            right_keys = {_norm_key(v) for v in right[right_col].tolist()} - {None}
            if not left_keys or not right_keys:
                continue
            overlap = len(left_keys & right_keys) / min(len(left_keys), len(right_keys))
            name_match = _norm_name(left_col) == _norm_name(right_col)
            score = overlap + (0.5 if name_match else 0)
            if overlap > 0 or name_match:
                suggestions.append(
                    {
                        "left_key": left_col,
                        "right_key": right_col,
                        "overlap_pct": round(100 * overlap, 1),
                        "same_name": name_match,
                        "score": round(score, 3),
                    }
                )
    return sorted(suggestions, key=lambda s: -s["score"])


def lookup_formulas(
    left: pd.DataFrame,
    right: pd.DataFrame,
    left_key: str,
    right_key: str,
    bring_col: str,
    right_sheet_name: str = "Right_Data",
) -> dict[str, str]:
    """XLOOKUP / VLOOKUP / INDEX+MATCH for bringing one column over.

    Assumes the left key is in the left sheet (formula written for row 2)
    and the right data lives on a sheet called right_sheet_name with
    headers in row 1.
    """
    left_letter = get_column_letter(list(left.columns).index(left_key) + 1)
    right_key_letter = get_column_letter(list(right.columns).index(right_key) + 1)
    bring_letter = get_column_letter(list(right.columns).index(bring_col) + 1)
    right_last_col = get_column_letter(len(right.columns))
    right_last_row = len(right) + 1
    sheet = f"'{right_sheet_name}'"
    lookup_value = f"${left_letter}2"
    key_range = f"{sheet}!${right_key_letter}$2:${right_key_letter}${right_last_row}"
    bring_range = f"{sheet}!${bring_letter}$2:${bring_letter}${right_last_row}"
    table_range = f"{sheet}!$A$2:${right_last_col}${right_last_row}"
    vlookup_index = list(right.columns).index(bring_col) + 1
    return {
        "XLOOKUP": f'=XLOOKUP({lookup_value},{key_range},{bring_range},"Not found")',
        "VLOOKUP": f'=IFERROR(VLOOKUP({lookup_value},{table_range},{vlookup_index},FALSE),"Not found")',
        "INDEX+MATCH": (
            f'=IFERROR(INDEX({bring_range},MATCH({lookup_value},{key_range},0)),"Not found")'
        ),
    }


def lookup_join(
    left: pd.DataFrame,
    right: pd.DataFrame,
    left_key: str,
    right_key: str,
    bring_cols: list[str],
    how: str = "left",
    right_sheet_name: str = "Right_Data",
) -> dict:
    """Join bring_cols from right onto left by key. Returns merged frame,
    matched/unmatched stats, unmatched left rows and example formulas."""
    if left_key not in left.columns:
        raise ValueError(f"Left sheet me '{left_key}' column nahi hai.")
    if right_key not in right.columns:
        raise ValueError(f"Right sheet me '{right_key}' column nahi hai.")
    bring_cols = [c for c in bring_cols if c in right.columns and c != right_key]
    if not bring_cols:
        raise ValueError("Right sheet se laane ke liye kam se kam ek column chuno.")
    if how not in ("left", "inner"):
        raise ValueError("Join type 'left' ya 'inner' hona chahiye.")

    right_work = right.copy()
    right_work["__key"] = right_work[right_key].map(_norm_key)
    duplicate_keys = int(right_work.duplicated(subset="__key", keep="first").sum())
    # Lookup semantics: first match wins (like VLOOKUP), duplicates reported.
    right_work = right_work.drop_duplicates(subset="__key", keep="first")
    lookup_map = {
        row["__key"]: {col: row[col] for col in bring_cols}
        for _, row in right_work.iterrows()
        if row["__key"] is not None
    }

    merged_rows, unmatched_rows = [], []
    matched = 0
    for _, row in left.iterrows():
        key = _norm_key(row[left_key])
        hit = lookup_map.get(key) if key is not None else None
        record = row.to_dict()
        if hit is not None:
            matched += 1
            for col in bring_cols:
                out_name = col if col not in record else f"{col}_lookup"
                record[out_name] = hit[col]
            merged_rows.append(record)
        else:
            unmatched_rows.append(record)
            if how == "left":
                for col in bring_cols:
                    out_name = col if col not in record else f"{col}_lookup"
                    record[out_name] = None
                merged_rows.append(record)

    merged = pd.DataFrame(merged_rows)
    unmatched = pd.DataFrame(unmatched_rows, columns=list(left.columns))
    return {
        "merged": merged,
        "unmatched": unmatched,
        "matched_rows": matched,
        "unmatched_rows": len(unmatched_rows),
        "total_left_rows": len(left),
        "duplicate_right_keys": duplicate_keys,
        "formulas": lookup_formulas(
            left, right, left_key, right_key, bring_cols[0], right_sheet_name
        ),
        "bring_cols": bring_cols,
    }
