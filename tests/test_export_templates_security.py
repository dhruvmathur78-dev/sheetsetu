import io

import pandas as pd
import pytest
from openpyxl import load_workbook

from sheetsetu.export import build_export_workbook, frame_to_csv_bytes, frame_to_excel_bytes
from sheetsetu.insights import rule_based_insights
from sheetsetu.pivot_charts import make_pivot
from sheetsetu.quality import clean_dataframe, quality_report
from sheetsetu.security import sanitize_cell, sanitize_frame
from sheetsetu.templates import (
    TEMPLATES,
    sample_dirty_sales,
    template_frame,
    template_workbook_bytes,
)


@pytest.fixture(scope="module")
def cleaned():
    frame, _ = clean_dataframe(sample_dirty_sales())
    return frame


def test_export_workbook_formulas_chart_and_sheets(cleaned):
    pivot = make_pivot(cleaned, "City", "Sales", "sum")
    data = build_export_workbook(
        cleaned=cleaned,
        quality=quality_report(sample_dirty_sales()),
        pivot=pivot,
        pivot_spec={"rows": "City", "values": "Sales", "agg": "sum"},
        formulas=[{"question": "har city ki total sales", "intent": "City wise total",
                   "formula": '=SUMIFS($H$2:$H$49,$C$2:$C$49,"Delhi")'}],
        insights=rule_based_insights(cleaned),
    )
    wb = load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["Cleaned_Data", "Quality_Report", "Pivot", "Formulas", "Insights"]
    pivot_ws = wb["Pivot"]
    formula_cells = [
        pivot_ws.cell(row=r, column=2).value for r in range(5, 5 + len(pivot))
    ]
    assert all(isinstance(v, str) and v.startswith("=SUMIFS(Cleaned_Data!") for v in formula_cells)
    assert len(pivot_ws._charts) == 1  # native Excel chart present
    formulas_ws = wb["Formulas"]
    assert "SUMIFS" in formulas_ws["C4"].value
    assert formulas_ws["C4"].quotePrefix  # shown as text, not executed
    assert wb["Cleaned_Data"].max_row == len(cleaned) + 1


def test_formula_injection_sanitised():
    assert sanitize_cell("=2+5") == "'=2+5"
    assert sanitize_cell("+SUM(A1:A2)") == "'+SUM(A1:A2)"
    assert sanitize_cell("-cmd") == "'-cmd"
    assert sanitize_cell("@import") == "'@import"
    assert sanitize_cell("  =HYPERLINK(x)") == "'  =HYPERLINK(x)"
    assert sanitize_cell("Jaipur") == "Jaipur"
    assert sanitize_cell(-500) == -500  # real numbers untouched
    evil = pd.DataFrame({"Name": ["=HYPERLINK(\"http://bad\")", "Safe"], "Sales": [1, 2]})
    csv_text = frame_to_csv_bytes(evil).decode("utf-8-sig")
    assert "'=HYPERLINK" in csv_text
    wb = load_workbook(io.BytesIO(frame_to_excel_bytes(evil)))
    assert wb.active["A2"].value.startswith("'=")


def test_sanitize_frame_headers():
    df = pd.DataFrame([[1]], columns=["=evil"])
    assert list(sanitize_frame(df).columns) == ["'=evil"]


@pytest.mark.parametrize("name", list(TEMPLATES))
def test_templates_loadable_and_downloadable(name):
    frame = template_frame(name)
    assert len(frame) >= 8
    wb = load_workbook(io.BytesIO(template_workbook_bytes(name)))
    assert "Instructions" in wb.sheetnames
    assert name in wb.sheetnames
    ws = wb[name]
    assert ws.max_row == len(frame) + 1
    assert ws.freeze_panes == "A2"
    if name == "Attendance":
        assert len(ws.data_validations.dataValidation) == 1


def test_template_unknown_name():
    with pytest.raises(ValueError):
        template_frame("Nope")
