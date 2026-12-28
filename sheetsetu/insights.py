"""Insights summary: rule-based always, optional Groq AI on top.

Privacy rule: the optional AI call receives only an aggregated summary
(totals, top groups, missing counts) — never raw rows. Without a key
the rule-based insights are the full product, not a demo.
"""
from __future__ import annotations

import json
import logging

import pandas as pd

from .pivot_charts import column_types
from .quality import is_missing
from .security import AI_SESSION_CAP

logger = logging.getLogger("sheetsetu")
GROQ_MODEL = "openai/gpt-oss-120b"
GROQ_URL = "https://api.groq.com/openai/v1/chat/completions"


def _fmt(number: float) -> str:
    return f"{number:,.0f}" if abs(number) >= 100 else f"{number:,.2f}"


def rule_based_insights(df: pd.DataFrame, lang: str = "hinglish") -> list[str]:
    """Deterministic insights computed from the data itself."""
    hindi = lang == "hinglish"
    insights: list[str] = []
    if df is None or len(df) == 0:
        return ["Data load karo, phir insights yahan aayenge." if hindi
                else "Load data to see insights here."]
    types = column_types(df)
    insights.append(
        f"Data me {len(df):,} rows aur {len(df.columns)} columns hain."
        if hindi else f"The data has {len(df):,} rows and {len(df.columns)} columns."
    )

    metric = None
    for hint in ("sales", "amount", "revenue", "total", "profit"):
        metric = next((c for c in types["numeric"] if hint in str(c).lower()), None)
        if metric:
            break
    if metric is None and types["numeric"]:
        metric = types["numeric"][-1]

    if metric:
        total = float(df[metric].fillna(0).sum())
        average = float(df[metric].mean())
        insights.append(
            f"Total {metric} ₹{_fmt(total)} hai, average per row ₹{_fmt(average)}."
            if hindi else
            f"Total {metric} is ₹{_fmt(total)}, averaging ₹{_fmt(average)} per row."
        )
        for cat in types["categorical"][:2]:
            grouped = df.dropna(subset=[cat]).groupby(cat)[metric].sum()
            if len(grouped) >= 2 and grouped.sum() > 0:
                top_name, top_value = grouped.idxmax(), float(grouped.max())
                share = 100 * top_value / float(df[metric].fillna(0).sum())
                insights.append(
                    f"{cat} me '{top_name}' sabse aage hai — ₹{_fmt(top_value)} "
                    f"({share:.1f}% hissa)."
                    if hindi else
                    f"In {cat}, '{top_name}' leads with ₹{_fmt(top_value)} ({share:.1f}% share)."
                )

    for date_col in types["date"][:1]:
        if metric:
            monthly = (
                df.dropna(subset=[date_col])
                .assign(_month=lambda d: d[date_col].dt.to_period("M"))
                .groupby("_month")[metric]
                .sum()
            )
            if len(monthly) >= 2:
                best_month, best_value = monthly.idxmax(), float(monthly.max())
                first, last = float(monthly.iloc[0]), float(monthly.iloc[-1])
                direction = (
                    ("badha" if last > first else "ghata") if hindi
                    else ("grew" if last > first else "fell")
                )
                insights.append(
                    f"Sabse best mahina {best_month} raha (₹{_fmt(best_value)}); "
                    f"pehle mahine se aakhiri mahine tak {metric} {direction} hai."
                    if hindi else
                    f"Best month was {best_month} (₹{_fmt(best_value)}); "
                    f"{metric} {direction} from the first to the last month."
                )

    for col in ([metric] if metric else types["numeric"][:1]):
        series = df[col].dropna()
        if len(series) >= 8:
            q1, q3 = series.quantile(0.25), series.quantile(0.75)
            iqr = q3 - q1
            outliers = int(((series < q1 - 1.5 * iqr) | (series > q3 + 1.5 * iqr)).sum())
            if outliers:
                insights.append(
                    f"'{col}' me {outliers} outlier value(s) hain — galti ho sakti hai, check kar lo."
                    if hindi else
                    f"'{col}' has {outliers} outlier value(s) worth double-checking."
                )

    missing_by_col = {
        col: int(df[col].map(is_missing).sum())
        for col in df.columns
        if int(df[col].map(is_missing).sum()) > 0
    }
    if missing_by_col:
        worst = max(missing_by_col, key=missing_by_col.get)
        insights.append(
            f"Missing data: '{worst}' me sabse zyada {missing_by_col[worst]} khaali cells hain. "
            "Report banane se pehle inhe bharna ya note karna sahi rahega."
            if hindi else
            f"Missing data: '{worst}' has the most blanks ({missing_by_col[worst]}). "
            "Fill or footnote them before sharing a report."
        )
    else:
        insights.append(
            "Koi missing value nahi hai — data report ke liye taiyaar hai."
            if hindi else "No missing values — the data is report-ready."
        )

    duplicates = int(df.duplicated().sum())
    if duplicates:
        insights.append(
            f"{duplicates} duplicate row(s) abhi bhi hain."
            if hindi else f"{duplicates} duplicate row(s) remain."
        )
    return insights


def aggregated_summary(df: pd.DataFrame) -> dict:
    """Aggregates only — safe to send to an optional AI provider."""
    types = column_types(df)
    summary: dict = {"rows": len(df), "columns": [str(c) for c in df.columns]}
    for col in types["numeric"]:
        series = df[col].dropna()
        summary[str(col)] = {
            "total": round(float(series.sum()), 2),
            "average": round(float(series.mean()), 2) if len(series) else None,
            "min": round(float(series.min()), 2) if len(series) else None,
            "max": round(float(series.max()), 2) if len(series) else None,
            "missing": int(df[col].isna().sum()),
        }
    metric = types["numeric"][-1] if types["numeric"] else None
    if metric:
        for cat in types["categorical"][:2]:
            grouped = df.dropna(subset=[cat]).groupby(cat)[metric].sum()
            summary[f"top_{cat}_by_{metric}"] = {
                str(k): round(float(v), 2)
                for k, v in grouped.sort_values(ascending=False).head(5).items()
            }
    return summary


def ai_insights(
    df: pd.DataFrame,
    api_key: str | None,
    session_calls_used: int = 0,
    lang: str = "hinglish",
) -> dict:
    """Optional Groq summary. Returns {ok, text, message}; never raises,
    never logs the key or the data."""
    if not api_key:
        return {
            "ok": False,
            "text": "",
            "message": (
                "AI mode off hai (koi Groq key nahi mili) — upar wale rule-based "
                "insights bina key ke bhi poore kaam ke hain. Key last me host "
                "settings me daalna hai, chat/GitHub me kabhi nahi."
            ),
        }
    if session_calls_used >= AI_SESSION_CAP:
        return {
            "ok": False,
            "text": "",
            "message": (
                f"Is session ki AI limit ({AI_SESSION_CAP} baar) poori ho gayi. "
                "Rule-based insights phir bhi chal rahe hain; naya session kholne par limit reset hogi."
            ),
        }
    try:
        import requests

        language = "simple Hinglish" if lang == "hinglish" else "simple English"
        response = requests.post(
            GROQ_URL,
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
                "User-Agent": "SheetSetu/1.0",
            },
            json={
                "model": GROQ_MODEL,
                "temperature": 0.3,
                "max_tokens": 500,
                "messages": [
                    {
                        "role": "system",
                        "content": (
                            "You are a data analyst assistant. Given only aggregated "
                            f"statistics, write 4-5 short bullet insights in {language}. "
                            "Use only the numbers provided; invent nothing."
                        ),
                    },
                    {"role": "user", "content": json.dumps(aggregated_summary(df))},
                ],
            },
            timeout=30,
        )
        response.raise_for_status()
        text = response.json()["choices"][0]["message"]["content"].strip()
        logger.info("ai_insights_ok")  # content-free log line
        return {"ok": True, "text": text, "message": ""}
    except Exception:
        logger.info("ai_insights_failed")  # no details, no key, no data
        return {
            "ok": False,
            "text": "",
            "message": (
                "AI insights abhi nahi ban paye (network/key issue ho sakta hai). "
                "Rule-based insights upar available hain."
            ),
        }
