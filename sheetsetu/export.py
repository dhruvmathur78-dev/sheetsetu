"""Export back to Excel with real formulas and a native chart.

Workbook sheets:
- Cleaned_Data   styled data, filters, frozen header, sanitised text
- Quality_Report the quality table + before/after summary
- Pivot          group totals as REAL Excel formulas (SUMIFS etc.)
                 referencing Cleaned_Data, plus a native bar chart
- Formulas       every formula the user built, as copyable text
- Insights       rule-based (and AI, if generated) insight lines
"""
from __future__ import annotations

import io

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .security import sanitize_cell, sanitize_frame

TEAL_FILL = PatternFill("solid", fgColor="0F766E")
INDIGO_FILL = PatternFill("solid", fgColor="3730A3")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="0F766E")
BODY_FONT = Font(name="Calibri", size=11, color="1F2937")

_AGG_FN = {"sum": "SUMIFS", "mean": "AVERAGEIFS", "max": "MAXIFS", "min": "MINIFS"}


def _write_frame(ws, df: pd.DataFrame, title: str | None = None) -> int:
    """Write a sanitised frame; returns the header row number."""
    safe = sanitize_frame(df)
    row = 1
    if title:
        ws.cell(row=1, column=1, value=title).font = TITLE_FONT
        row = 3
    for col_idx, col in enumerate(safe.columns, start=1):
        cell = ws.cell(row=row, column=col_idx, value=str(col))
        cell.fill = TEAL_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r_idx, record in enumerate(safe.itertuples(index=False), start=row + 1):
        for col_idx, value in enumerate(record, start=1):
            if value is None or (isinstance(value, float) and pd.isna(value)):
                continue
            cell = ws.cell(row=r_idx, column=col_idx)
            if isinstance(value, pd.Timestamp):
                cell.value = value.to_pydatetime()
                cell.number_format = "yyyy-mm-dd"
            else:
                cell.value = value
            cell.font = BODY_FONT
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    if len(safe.columns) and len(safe):
        ws.auto_filter.ref = (
            f"A{row}:{get_column_letter(len(safe.columns))}{row + len(safe)}"
        )
    for col_idx, col in enumerate(safe.columns, start=1):
        sample = safe[col].astype(str).head(200)
        width = max(13, min(34, int(sample.str.len().max() or 10) + 4))
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    return row


def _pivot_sheet(wb, cleaned: pd.DataFrame, pivot: pd.DataFrame, spec: dict | None):
    ws = wb.create_sheet("Pivot")
    group_col = pivot.columns[0]
    value_col = pivot.columns[1]
    ws.cell(row=1, column=1, value=f"Pivot — {value_col} by {group_col}").font = TITLE_FONT
    ws.cell(
        row=2, column=1,
        value="Values real Excel formulas hain — Cleaned_Data badloge to pivot khud update hoga.",
    ).font = BODY_FONT
    header_row = 4
    for col_idx, col in enumerate(pivot.columns, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=str(col))
        cell.fill = INDIGO_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    use_formulas = (
        spec is not None
        and spec.get("rows") in cleaned.columns
        and spec.get("values") in cleaned.columns
        and spec.get("agg") in (*_AGG_FN, "count")
        and spec.get("rows") == group_col
    )
    if use_formulas:
        group_letter = get_column_letter(list(cleaned.columns).index(spec["rows"]) + 1)
        metric_letter = get_column_letter(list(cleaned.columns).index(spec["values"]) + 1)
        last = len(cleaned) + 1
        group_range = f"Cleaned_Data!${group_letter}$2:${group_letter}${last}"
        metric_range = f"Cleaned_Data!${metric_letter}$2:${metric_letter}${last}"
    for r_idx, record in enumerate(pivot.itertuples(index=False), start=header_row + 1):
        label_cell = ws.cell(row=r_idx, column=1, value=sanitize_cell(record[0]))
        label_cell.font = BODY_FONT
        value_cell = ws.cell(row=r_idx, column=2)
        value_cell.font = BODY_FONT
        value_cell.number_format = '#,##0.00'
        if use_formulas:
            if spec["agg"] == "count":
                value_cell.value = f"=COUNTIFS({group_range},$A{r_idx})"
            else:
                fn = _AGG_FN[spec["agg"]]
                value_cell.value = f"={fn}({metric_range},{group_range},$A{r_idx})"
        else:
            value_cell.value = record[1]
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 24
    # Native Excel chart over the pivot (formula cells included).
    if len(pivot) >= 1:
        chart = BarChart()
        chart.type = "col"
        chart.title = f"{value_col} by {group_col}"
        chart.y_axis.title = str(value_col)
        chart.x_axis.title = str(group_col)
        chart.style = 10
        chart.height = 8.5
        chart.width = 16
        data = Reference(ws, min_col=2, min_row=header_row, max_row=header_row + len(pivot))
        cats = Reference(ws, min_col=1, min_row=header_row + 1, max_row=header_row + len(pivot))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.shape = 4
        ws.add_chart(chart, f"D{header_row}")
    return ws


def build_export_workbook(
    cleaned: pd.DataFrame,
    quality: dict | None = None,
    pivot: pd.DataFrame | None = None,
    pivot_spec: dict | None = None,
    formulas: list[dict] | None = None,
    insights: list[str] | None = None,
) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Cleaned_Data"
    _write_frame(ws, cleaned)

    if quality is not None:
        qws = wb.create_sheet("Quality_Report")
        summary = pd.DataFrame(
            {
                "Check": ["Rows", "Columns", "Missing cells", "Duplicate rows",
                          "Blank rows", "Blank columns", "Duplicate headers"],
                "Count": [
                    quality.get("rows", ""), quality.get("cols", ""),
                    quality.get("total_missing", ""), quality.get("duplicate_rows", ""),
                    quality.get("blank_rows", ""), len(quality.get("blank_cols", [])),
                    len(quality.get("duplicate_headers", [])),
                ],
            }
        )
        _write_frame(qws, summary, title="Data Quality Report (cleaning se pehle)")
        per_column = quality.get("per_column")
        if isinstance(per_column, pd.DataFrame) and len(per_column):
            start = len(summary) + 6
            qws.cell(row=start - 1, column=1, value="Column-wise detail").font = TITLE_FONT
            for col_idx, col in enumerate(per_column.columns, start=1):
                cell = qws.cell(row=start, column=col_idx, value=str(col))
                cell.fill = TEAL_FILL
                cell.font = HEADER_FONT
            for r_idx, record in enumerate(per_column.itertuples(index=False), start=start + 1):
                for col_idx, value in enumerate(record, start=1):
                    qws.cell(row=r_idx, column=col_idx, value=sanitize_cell(value)).font = BODY_FONT

    if pivot is not None and len(pivot) and len(pivot.columns) >= 2:
        _pivot_sheet(wb, cleaned, pivot, pivot_spec)

    if formulas:
        fws = wb.create_sheet("Formulas")
        fws.cell(row=1, column=1, value="SheetSetu Formula Builder — tumhare formulas").font = TITLE_FONT
        headers = ["Question", "Samjha gaya matlab", "Excel Formula (copy karo)"]
        for col_idx, header in enumerate(headers, start=1):
            cell = fws.cell(row=3, column=col_idx, value=header)
            cell.fill = TEAL_FILL
            cell.font = HEADER_FONT
        for r_idx, entry in enumerate(formulas, start=4):
            fws.cell(row=r_idx, column=1, value=sanitize_cell(entry.get("question", ""))).font = BODY_FONT
            fws.cell(row=r_idx, column=2, value=sanitize_cell(entry.get("intent", ""))).font = BODY_FONT
            formula_cell = fws.cell(row=r_idx, column=3, value=str(entry.get("formula", "")))
            formula_cell.font = Font(name="Consolas", size=11, color="3730A3")
            formula_cell.quotePrefix = True  # display as text, do not execute
        fws.column_dimensions["A"].width = 42
        fws.column_dimensions["B"].width = 46
        fws.column_dimensions["C"].width = 70

    if insights:
        iws = wb.create_sheet("Insights")
        iws.cell(row=1, column=1, value="Insights Summary").font = TITLE_FONT
        for r_idx, line in enumerate(insights, start=3):
            cell = iws.cell(row=r_idx, column=1, value=sanitize_cell(f"• {line}"))
            cell.font = BODY_FONT
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            iws.row_dimensions[r_idx].height = 30
        iws.column_dimensions["A"].width = 120

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def frame_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Data") -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    _write_frame(ws, df)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def frame_to_csv_bytes(df: pd.DataFrame) -> bytes:
    return sanitize_frame(df).to_csv(index=False).encode("utf-8-sig")
