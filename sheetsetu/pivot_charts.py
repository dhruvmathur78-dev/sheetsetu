"""Auto pivot + chart suggestions and Plotly chart builders."""
from __future__ import annotations

import pandas as pd
import plotly.express as px

TEAL = "#0F766E"
INDIGO = "#3730A3"
CORAL = "#FF6B4A"
PALETTE = [TEAL, CORAL, INDIGO, "#F59E0B", "#0EA5E9", "#84CC16", "#EC4899", "#64748B"]

AGG_LABELS = {"sum": "Total", "mean": "Average", "count": "Count",
              "max": "Maximum", "min": "Minimum"}


def column_types(df: pd.DataFrame) -> dict[str, list[str]]:
    numeric, date, categorical, text = [], [], [], []
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            numeric.append(col)
        elif pd.api.types.is_datetime64_any_dtype(df[col]):
            date.append(col)
        elif df[col].nunique(dropna=True) <= 30:
            categorical.append(col)
        else:
            text.append(col)
    return {"numeric": numeric, "date": date, "categorical": categorical, "text": text}


def _main_metric(numeric: list[str]) -> str | None:
    for hint in ("sales", "amount", "revenue", "total", "profit", "price"):
        for col in numeric:
            if hint in str(col).lower():
                return col
    return numeric[-1] if numeric else None


def suggest_pivots(df: pd.DataFrame) -> list[dict]:
    """Top pivot/chart ideas for this data, best first, one-click applyable."""
    types = column_types(df)
    metric = _main_metric(types["numeric"])
    suggestions: list[dict] = []
    if metric is None:
        return suggestions
    for cat in types["categorical"][:3]:
        suggestions.append(
            {
                "title": f"{cat} wise total {metric}",
                "rows": cat, "values": metric, "agg": "sum", "chart": "bar",
                "reason": f"{cat} ke har group ka total {metric} — sabse pehle yahi dekha jata hai.",
            }
        )
    for date_col in types["date"][:1]:
        suggestions.append(
            {
                "title": f"Month wise {metric} trend",
                "rows": date_col, "values": metric, "agg": "sum", "chart": "line",
                "reason": "Time ke saath badhaav-ghataav trend line me saaf dikhta hai.",
                "date_group": "month",
            }
        )
    for cat in types["categorical"]:
        if 2 <= df[cat].nunique(dropna=True) <= 8:
            suggestions.append(
                {
                    "title": f"{cat} ka share (pie)",
                    "rows": cat, "values": metric, "agg": "sum", "chart": "pie",
                    "reason": f"Kam categories hain, isliye {cat} ka hissa pie me samajh aayega.",
                }
            )
            break
    if len(types["numeric"]) >= 2:
        x, y = types["numeric"][0], metric if metric != types["numeric"][0] else types["numeric"][1]
        suggestions.append(
            {
                "title": f"{x} vs {y} (scatter)",
                "rows": x, "values": y, "agg": "sum", "chart": "scatter",
                "reason": "Do number columns ka rishta (correlation) dekhne ke liye.",
            }
        )
    suggestions.append(
        {
            "title": f"{metric} ka distribution (histogram)",
            "rows": metric, "values": metric, "agg": "count", "chart": "histogram",
            "reason": f"{metric} ki values kis range me zyada hain, ye dikhata hai.",
        }
    )
    return suggestions


def make_pivot(
    df: pd.DataFrame,
    rows: str,
    values: str,
    agg: str = "sum",
    date_group: str | None = None,
) -> pd.DataFrame:
    if rows not in df.columns or values not in df.columns:
        raise ValueError("Pivot ke column data me nahi mile.")
    if agg not in AGG_LABELS:
        raise ValueError(f"Unknown aggregation: {agg}")
    work = df.copy()
    group_col = rows
    if date_group == "month" and pd.api.types.is_datetime64_any_dtype(work[rows]):
        group_col = f"{rows} (Month)"
        work[group_col] = work[rows].dt.to_period("M").dt.to_timestamp()
    label = f"{AGG_LABELS[agg]} {values}" if agg != "count" else "Count"
    if agg == "count":
        pivot = work.groupby(group_col, dropna=True).size().rename(label).reset_index()
    else:
        pivot = (
            work.groupby(group_col, dropna=True)[values]
            .agg(agg)
            .rename(label)
            .reset_index()
        )
    if date_group == "month":
        pivot = pivot.sort_values(group_col)
    else:
        pivot = pivot.sort_values(label, ascending=False)
    return pivot.reset_index(drop=True)


def make_chart(
    df: pd.DataFrame,
    chart_type: str,
    x: str,
    y: str | None = None,
    title: str = "",
):
    """Plotly figure with SheetSetu palette. df is usually a pivot result,
    except scatter/histogram which take the raw cleaned frame."""
    layout = dict(
        # Title pinned top-left with a taller top margin so the Plotly
        # modebar (top-right) never overlaps it on phone widths.
        title=dict(text=title or f"{y or ''} by {x}".strip(),
                   x=0.01, xanchor="left", y=0.97, yanchor="top",
                   font=dict(size=15)),
        template="plotly_white",
        margin=dict(l=40, r=20, t=84, b=40),
        font=dict(family="Inter, Segoe UI, sans-serif", color="#134E4A"),
    )
    if chart_type == "bar":
        fig = px.bar(df, x=x, y=y, color_discrete_sequence=[TEAL], text_auto=".2s")
    elif chart_type == "line":
        fig = px.line(df, x=x, y=y, markers=True, color_discrete_sequence=[INDIGO])
        fig.update_traces(line=dict(width=3), marker=dict(size=7, color=CORAL))
    elif chart_type == "pie":
        fig = px.pie(df, names=x, values=y, color_discrete_sequence=PALETTE, hole=0.45)
    elif chart_type == "scatter":
        fig = px.scatter(df, x=x, y=y, color_discrete_sequence=[CORAL], opacity=0.75)
    elif chart_type == "histogram":
        fig = px.histogram(df, x=x, color_discrete_sequence=[TEAL], nbins=20)
    else:
        raise ValueError(f"Unknown chart type: {chart_type}")
    fig.update_layout(**layout)
    return fig
