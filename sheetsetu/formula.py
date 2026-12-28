"""Plain-language formula builder (rule-based, no API key needed).

The user writes Hindi / Hinglish / English — "har city ki total sales",
"average price by category", "price × quantity par 18% GST" — and gets
back the understood intent, the computed result, and the real Excel
formula (SUMIFS / AVERAGEIFS / COUNTIFS / MAXIFS ...) with correct
column letters and ranges for the loaded sheet.

If the intent is unclear the builder says so and suggests example
phrasings. It never invents a result.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pandas as pd
from openpyxl.utils import get_column_letter

# Concept -> words users may type, and column-name keywords that match.
CONCEPTS: dict[str, dict[str, list[str]]] = {
    "sales": {"query": ["sales", "bikri", "बिक्री", "revenue", "amount", "kamai"],
              "columns": ["sales", "revenue", "amount", "total"]},
    "price": {"query": ["price", "daam", "दाम", "rate", "mrp"],
              "columns": ["price", "rate", "mrp"]},
    "quantity": {"query": ["quantity", "qty", "matra", "मात्रा", "units", "unit"],
                 "columns": ["quantity", "qty", "units", "unit"]},
    "profit": {"query": ["profit", "munafa", "मुनाफा", "laabh", "लाभ"],
               "columns": ["profit", "margin_amount"]},
    "city": {"query": ["city", "shahar", "शहर", "sheher"],
             "columns": ["city", "location", "town"]},
    "category": {"query": ["category", "cat", "shreni", "श्रेणी", "type"],
                 "columns": ["category", "cat", "type", "segment"]},
    "product": {"query": ["product", "item", "saman", "सामान", "cheez"],
                "columns": ["product", "item", "sku"]},
    "customer": {"query": ["customer", "grahak", "ग्राहक", "client"],
                 "columns": ["customer", "client"]},
    "region": {"query": ["region", "state", "rajya", "राज्य", "area", "zone"],
               "columns": ["region", "state", "area", "zone"]},
    "date": {"query": ["date", "tarikh", "तारीख", "month", "mahina", "महीना", "din"],
             "columns": ["date", "month", "day"]},
    "status": {"query": ["status", "stithi", "स्थिति"],
               "columns": ["status", "stage"]},
    "stock": {"query": ["stock", "inventory", "godam"],
              "columns": ["stock", "inventory", "on_hand"]},
    "salary": {"query": ["salary", "vetan", "वेतन", "tankhwah"],
               "columns": ["salary", "pay", "wage"]},
    "marks": {"query": ["marks", "ank", "अंक", "score"],
              "columns": ["marks", "score"]},
}

COUNT_WORDS = ["kitne", "kitni", "kitna", "कितने", "कितनी", "count", "sankhya",
               "number of", "how many", "orders", "order"]
AVERAGE_WORDS = ["average", "avg", "ausat", "औसत", "mean", "per order average"]
MAX_WORDS = ["sabse zyada", "sabse jyada", "सबसे ज़्यादा", "सबसे ज्यादा",
             "maximum", "max", "highest", "top", "sabse bada", "sabse badi"]
MIN_WORDS = ["sabse kam", "सबसे कम", "minimum", "min", "lowest", "sabse chhota"]
SUM_WORDS = ["total", "kul", "कुल", "sum", "jod", "जोड़", "sab milakar"]
SHARE_WORDS = ["share", "hissa", "हिस्सा", "percentage share", "percent share",
               "% of total", "kitne percent", "kitna percent", "pratishat", "प्रतिशत"]


@dataclass
class FormulaResult:
    understood: bool
    intent: str = ""
    result_table: pd.DataFrame | None = None
    value: float | None = None
    value_label: str = ""
    formula: str = ""
    explanation: str = ""
    suggestions: list[str] = field(default_factory=list)


def _normalise(text: str) -> str:
    text = str(text).lower().replace("×", " x ").replace("*", " x ")
    text = re.sub(r"[?!.,;:'\"()\[\]]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _column_range(df: pd.DataFrame, column: str) -> str:
    letter = get_column_letter(list(df.columns).index(column) + 1)
    last_row = len(df) + 1  # header is row 1
    return f"${letter}$2:${letter}${last_row}"


def _criteria(value) -> str:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(value)
    return '"' + str(value).replace('"', '""') + '"'


def _find_column(query: str, df: pd.DataFrame, exclude: str | None = None) -> str | None:
    """Best column match for a query (or query fragment)."""
    best, best_score = None, 0
    for column in df.columns:
        if column == exclude:
            continue
        name = _normalise(str(column).replace("_", " "))
        score = 0
        if name and name in query:
            score += 10 + len(name)
        for token in name.split():
            if len(token) > 2 and re.search(rf"\b{re.escape(token)}\b", query):
                score += 4
        for concept in CONCEPTS.values():
            if any(word in query for word in concept["query"]):
                if any(key in name for key in concept["columns"]):
                    score += 6
        if score > best_score:
            best, best_score = column, score
    return best if best_score >= 4 else None


def _find_group_column(query: str, df: pd.DataFrame) -> str | None:
    patterns = [
        r"\bhar\s+(.+?)\s+(?:ki|ka|ke|me|mein|par)\b",
        r"\b(.+?)\s+wise\b",
        r"\bby\s+(.+?)(?:\s+ki|\s+ka|\s*$)",
        r"\bper\s+(.+?)(?:\s+ki|\s+ka|\s*$)",
        r"\bkis\s+(.+?)\s+(?:ki|ka|ke)\b",
        r"\b(.+?)\s+ke hisaab se\b",
        r"\bहर\s+(.+?)\s+(?:की|का|के|में)\b",
        r"\bकिस\s+(.+?)\s+(?:की|का|के)\b",
    ]
    for pattern in patterns:
        match = re.search(pattern, query)
        if match:
            fragment = match.group(1).strip()
            # "har city ki total sales" -> fragment may drag extra words; try
            # progressively shorter tails.
            words = fragment.split()
            for start in range(len(words)):
                column = _find_column(" ".join(words[start:]), df)
                if column is not None:
                    return column
    return None


def _numeric_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]


def _suggestions(df: pd.DataFrame) -> list[str]:
    numeric = _numeric_columns(df)
    categorical = [
        c for c in df.columns
        if c not in numeric and df[c].nunique(dropna=True) <= 30
    ]
    examples = []
    if categorical and numeric:
        examples.append(f"har {str(categorical[0]).lower()} ki total {str(numeric[-1]).lower()}")
        examples.append(f"average {str(numeric[0]).lower()} by {str(categorical[-1]).lower()}")
        examples.append(f"kitne orders har {str(categorical[0]).lower()} me")
    if numeric:
        examples.append(f"total {str(numeric[-1]).lower()}")
    examples.append("price x quantity par 18% GST")
    return examples


def _unclear(df: pd.DataFrame, reason: str) -> FormulaResult:
    return FormulaResult(
        understood=False,
        intent="Samajh nahi aaya — result invent nahi karunga.",
        explanation=reason,
        suggestions=_suggestions(df),
    )


def _group_result(df, group_col, metric_col, agg, query) -> FormulaResult:
    group_range = _column_range(df, group_col)
    grouped = df.dropna(subset=[group_col])
    if agg == "count":
        series = grouped.groupby(group_col, dropna=True).size()
        label = "Count"
        formulas = {
            value: f"=COUNTIFS({group_range},{_criteria(value)})"
            for value in series.index
        }
        main_formula = f'=COUNTIFS({group_range},"{group_col} ka naam")'
        intent = f"Har {group_col} me kitni rows/orders hain (count)"
    else:
        metric_range = _column_range(df, metric_col)
        agg_fn = {"sum": "sum", "mean": "mean", "max": "max", "min": "min"}[agg]
        series = grouped.groupby(group_col, dropna=True)[metric_col].agg(agg_fn)
        fn_name = {"sum": "SUMIFS", "mean": "AVERAGEIFS",
                   "max": "MAXIFS", "min": "MINIFS"}[agg]
        label = {"sum": f"Total {metric_col}", "mean": f"Average {metric_col}",
                 "max": f"Maximum {metric_col}", "min": f"Minimum {metric_col}"}[agg]
        formulas = {
            value: f"={fn_name}({metric_range},{group_range},{_criteria(value)})"
            for value in series.index
        }
        main_formula = f'={fn_name}({metric_range},{group_range},"{group_col} ka naam")'
        intent = f"Har {group_col} ke liye {label.lower()}"
        if agg in ("max", "min"):
            intent += " (MAXIFS/MINIFS Excel 2019+ me chalta hai)"

    table = pd.DataFrame(
        {
            group_col: series.index,
            label: series.values,
            "Excel Formula": [formulas[v] for v in series.index],
        }
    ).sort_values(label, ascending=False).reset_index(drop=True)
    return FormulaResult(
        understood=True,
        intent=intent,
        result_table=table,
        formula=main_formula,
        explanation=(
            f"Formula {group_col} column me match karke {label.lower()} nikaalta hai. "
            "Har row ka exact formula table me diya hai — copy karke Excel me paste kar sakte ho."
        ),
    )


def _share_result(df, group_col, metric_col) -> FormulaResult:
    group_range = _column_range(df, group_col)
    metric_range = _column_range(df, metric_col)
    series = df.dropna(subset=[group_col]).groupby(group_col)[metric_col].sum()
    total = series.sum()
    if total == 0:
        return _unclear(df, f"Total {metric_col} zero hai, share nikaalna possible nahi.")
    table = pd.DataFrame(
        {
            group_col: series.index,
            f"Total {metric_col}": series.values,
            "Share %": (100 * series / total).round(2).values,
            "Excel Formula": [
                f"=SUMIFS({metric_range},{group_range},{_criteria(v)})/SUM({metric_range})"
                for v in series.index
            ],
        }
    ).sort_values("Share %", ascending=False).reset_index(drop=True)
    return FormulaResult(
        understood=True,
        intent=f"Har {group_col} ka total {metric_col} me share (percentage)",
        result_table=table,
        formula=f'=SUMIFS({metric_range},{group_range},"{group_col} ka naam")/SUM({metric_range})',
        explanation="Excel me is formula wale cell ko Percentage format kar dena, share % me dikhega.",
    )


def _top_group_result(df, group_col, metric_col, agg) -> FormulaResult:
    series = df.dropna(subset=[group_col]).groupby(group_col)[metric_col].sum()
    if series.empty:
        return _unclear(df, "Group karne ke liye data nahi mila.")
    ordered = series.sort_values(ascending=(agg == "min"))
    top_value, top_amount = ordered.index[0], float(ordered.iloc[0])
    group_range = _column_range(df, group_col)
    metric_range = _column_range(df, metric_col)
    table = pd.DataFrame(
        {
            group_col: ordered.index,
            f"Total {metric_col}": ordered.values,
            "Excel Formula": [
                f"=SUMIFS({metric_range},{group_range},{_criteria(v)})"
                for v in ordered.index
            ],
        }
    ).reset_index(drop=True)
    word = "sabse zyada" if agg == "max" else "sabse kam"
    return FormulaResult(
        understood=True,
        intent=f"{word} total {metric_col} kis {group_col} ki hai",
        result_table=table,
        value=top_amount,
        value_label=f"{top_value} — total {metric_col}",
        formula=f'=SUMIFS({metric_range},{group_range},"{group_col} ka naam")',
        explanation=(
            f"Har {group_col} ka total SUMIFS se nikaala, phir {word} wala chuna: "
            f"{top_value}. Poori ranking table me hai."
        ),
    )


def _gst_result(df, query) -> FormulaResult | None:
    match = re.search(r"(\d+(?:\.\d+)?)\s*%", query)
    if not match or not any(w in query for w in ("gst", "tax", "जीएसटी")):
        return None
    rate = float(match.group(1))
    price_col = _find_column("price", df)
    qty_col = _find_column("quantity", df)
    metric_col = _find_column(query, df)
    if price_col and qty_col and ("price" in query or "quantity" in query or "qty" in query):
        taxable = float((df[price_col].fillna(0) * df[qty_col].fillna(0)).sum())
        base_formula = (
            f"=SUMPRODUCT({_column_range(df, price_col)},{_column_range(df, qty_col)})"
        )
        base_label = f"Taxable amount ({price_col} x {qty_col} ka total)"
    elif metric_col and pd.api.types.is_numeric_dtype(df[metric_col]):
        taxable = float(df[metric_col].fillna(0).sum())
        base_formula = f"=SUM({_column_range(df, metric_col)})"
        base_label = f"Taxable amount (total {metric_col})"
    else:
        return _unclear(df, "GST kis amount par lagana hai, wo column nahi mila.")
    gst = taxable * rate / 100.0
    rate_text = f"{rate:g}%"
    table = pd.DataFrame(
        {
            "Hisab": [base_label, f"GST @ {rate_text}", "Total (GST ke saath)"],
            "Amount": [round(taxable, 2), round(gst, 2), round(taxable + gst, 2)],
            "Excel Formula": [
                base_formula,
                f"={base_formula[1:]}*{rate_text}",
                f"={base_formula[1:]}*(1+{rate_text})",
            ],
        }
    )
    return FormulaResult(
        understood=True,
        intent=f"{rate_text} GST ka hisab",
        result_table=table,
        value=round(gst, 2),
        value_label=f"GST @ {rate_text}",
        formula=f"={base_formula[1:]}*{rate_text}",
        explanation="Pehle taxable amount, phir us par GST. Har row ka formula table me hai.",
    )


def _margin_result(df, query) -> FormulaResult | None:
    if "margin" not in query:
        return None
    profit_col = _find_column("profit", df)
    sales_col = _find_column("sales", df)
    if not profit_col or not sales_col or profit_col == sales_col:
        return _unclear(
            df, "Profit margin ke liye Profit aur Sales dono column chahiye — ek nahi mila."
        )
    total_profit = float(df[profit_col].fillna(0).sum())
    total_sales = float(df[sales_col].fillna(0).sum())
    if total_sales == 0:
        return _unclear(df, f"Total {sales_col} zero hai, margin nahi nikal sakta.")
    margin = 100 * total_profit / total_sales
    return FormulaResult(
        understood=True,
        intent="Overall profit margin percentage",
        value=round(margin, 2),
        value_label="Profit margin %",
        formula=(
            f"=SUM({_column_range(df, profit_col)})/SUM({_column_range(df, sales_col)})"
        ),
        explanation=(
            f"Total {profit_col} ÷ total {sales_col}. Excel me cell ko Percentage "
            "format karna, value % me dikhegi."
        ),
    )


def _multiply_result(df, query) -> FormulaResult | None:
    if " x " not in f" {query} ":
        return None
    left_text, _, right_text = query.partition(" x ")
    left_col = _find_column(left_text, df)
    right_col = _find_column(right_text, df, exclude=left_col)
    if not left_col or not right_col:
        return None
    left_letter = get_column_letter(list(df.columns).index(left_col) + 1)
    right_letter = get_column_letter(list(df.columns).index(right_col) + 1)
    preview = df[[left_col, right_col]].head(10).copy()
    preview[f"{left_col} x {right_col}"] = (
        pd.to_numeric(preview[left_col], errors="coerce").fillna(0)
        * pd.to_numeric(preview[right_col], errors="coerce").fillna(0)
    )
    preview["Excel Formula"] = [
        f"={left_letter}{i + 2}*{right_letter}{i + 2}" for i in range(len(preview))
    ]
    total = float(
        (pd.to_numeric(df[left_col], errors="coerce").fillna(0)
         * pd.to_numeric(df[right_col], errors="coerce").fillna(0)).sum()
    )
    return FormulaResult(
        understood=True,
        intent=f"Har row me {left_col} x {right_col}",
        result_table=preview.reset_index(drop=True),
        value=round(total, 2),
        value_label=f"Sab rows ka total ({left_col} x {right_col})",
        formula=f"={left_letter}2*{right_letter}2",
        explanation="Formula pehli data row (row 2) ke liye hai — Excel me neeche drag karne se har row par lag jayega.",
    )


def answer_query(query: str, df: pd.DataFrame) -> FormulaResult:
    """Answer a plain-language question about df, with the Excel formula."""
    if df is None or len(df) == 0 or len(df.columns) == 0:
        return FormulaResult(
            understood=False,
            intent="Pehle data load karo.",
            explanation="Formula builder ke liye cleaned data chahiye.",
            suggestions=["Pehle sample data load karo ya Excel file upload karo"],
        )
    text = _normalise(query)
    if not text:
        return _unclear(df, "Kuch likho — jaise 'har city ki total sales'.")

    for special in (_gst_result, _margin_result, _multiply_result):
        result = special(df, text)
        if result is not None:
            return result

    group_col = _find_group_column(text, df)
    metric_col = _find_column(text, df, exclude=group_col)
    if metric_col is not None and not pd.api.types.is_numeric_dtype(df[metric_col]):
        # A text column named in the query is more likely the group.
        if group_col is None and df[metric_col].nunique(dropna=True) <= 50:
            group_col, metric_col = metric_col, _find_column(text, df, exclude=metric_col)
        if metric_col is not None and not pd.api.types.is_numeric_dtype(df[metric_col]):
            metric_col = None

    is_count = any(w in text for w in COUNT_WORDS)
    is_average = any(w in text for w in AVERAGE_WORDS)
    is_max = any(w in text for w in MAX_WORDS)
    is_min = any(w in text for w in MIN_WORDS)
    is_share = any(w in text for w in SHARE_WORDS)

    if group_col is not None:
        if is_share and metric_col:
            return _share_result(df, group_col, metric_col)
        if (is_max or is_min) and metric_col and ("kis" in text or "किस" in text or "which" in text):
            return _top_group_result(df, group_col, metric_col, "max" if is_max else "min")
        if is_count and not is_average:
            return _group_result(df, group_col, None, "count", text)
        if metric_col is None:
            return _unclear(
                df,
                f"{group_col} wise hisab samajh aaya, par kaunsi number wali column "
                "ka total/average chahiye wo clear nahi hai.",
            )
        agg = "mean" if is_average else "max" if is_max else "min" if is_min else "sum"
        return _group_result(df, group_col, metric_col, agg, text)

    # No group: overall figure.
    if is_count and metric_col is None:
        first_col = df.columns[0]
        return FormulaResult(
            understood=True,
            intent="Total rows/orders ki sankhya",
            value=float(len(df)),
            value_label="Total rows",
            formula=f"=ROWS({_column_range(df, first_col)})",
            explanation="ROWS formula data rows gin deta hai (header ke bina).",
        )
    if metric_col is None:
        return _unclear(
            df,
            "Kaunsi column ka hisab chahiye, wo samajh nahi aaya. "
            "Column ka naam saath me likho.",
        )
    metric_range = _column_range(df, metric_col)
    if is_average:
        fn, label, value = "AVERAGE", f"Average {metric_col}", df[metric_col].mean()
    elif is_max:
        fn, label, value = "MAX", f"Maximum {metric_col}", df[metric_col].max()
    elif is_min:
        fn, label, value = "MIN", f"Minimum {metric_col}", df[metric_col].min()
    elif is_count:
        fn, label, value = "COUNT", f"{metric_col} ki count", df[metric_col].count()
    else:
        fn, label, value = "SUM", f"Total {metric_col}", df[metric_col].sum()
    return FormulaResult(
        understood=True,
        intent=label,
        value=round(float(value), 2),
        value_label=label,
        formula=f"={fn}({metric_range})",
        explanation=f"{fn} formula poori {metric_col} column par lagta hai.",
    )
