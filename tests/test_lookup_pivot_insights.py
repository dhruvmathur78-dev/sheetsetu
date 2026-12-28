import pandas as pd
import pytest

from sheetsetu.insights import aggregated_summary, ai_insights, rule_based_insights
from sheetsetu.lookup import lookup_join, suggest_key_pairs
from sheetsetu.pivot_charts import make_chart, make_pivot, suggest_pivots
from sheetsetu.quality import clean_dataframe
from sheetsetu.security import AI_SESSION_CAP
from sheetsetu.templates import sample_city_info, sample_dirty_sales


@pytest.fixture(scope="module")
def df():
    cleaned, _ = clean_dataframe(sample_dirty_sales())
    return cleaned


def test_suggest_key_pairs_finds_city(df):
    suggestions = suggest_key_pairs(df, sample_city_info())
    assert suggestions[0]["left_key"] == "City"
    assert suggestions[0]["right_key"] == "City"
    assert suggestions[0]["overlap_pct"] == 80.0


def test_lookup_matched_unmatched_and_formulas(df):
    outcome = lookup_join(df, sample_city_info(), "City", "City", ["Region", "Manager"],
                          right_sheet_name="City_Info")
    assert outcome["matched_rows"] + outcome["unmatched_rows"] == len(df)
    assert outcome["unmatched_rows"] > 0  # Surat + missing city
    assert set(outcome["unmatched"]["City"].dropna()) == {"Surat"}
    assert "Region" in outcome["merged"].columns
    jaipur = outcome["merged"][outcome["merged"]["City"] == "Jaipur"].iloc[0]
    assert jaipur["Region"] == "Rajasthan"
    assert outcome["formulas"]["XLOOKUP"].startswith("=XLOOKUP($C2,'City_Info'!$A$2:$A$6")
    assert "VLOOKUP" in outcome["formulas"]["VLOOKUP"]
    assert "INDEX" in outcome["formulas"]["INDEX+MATCH"]


def test_lookup_inner_and_duplicate_right_keys():
    left = pd.DataFrame({"City": ["Jaipur", "Surat", " jaipur "], "Sales": [1, 2, 3]})
    right = pd.DataFrame({"City": ["Jaipur", "JAIPUR"], "Region": ["Rajasthan", "Duplicate"]})
    outcome = lookup_join(left, right, "City", "City", ["Region"], how="inner")
    assert outcome["duplicate_right_keys"] == 1
    assert outcome["matched_rows"] == 2  # case/space-insensitive, first match wins
    assert len(outcome["merged"]) == 2
    assert set(outcome["merged"]["Region"]) == {"Rajasthan"}


def test_lookup_rejects_bad_columns(df):
    with pytest.raises(ValueError):
        lookup_join(df, sample_city_info(), "Nope", "City", ["Region"])
    with pytest.raises(ValueError):
        lookup_join(df, sample_city_info(), "City", "City", [])


def test_pivot_sum_and_month_trend(df):
    pivot = make_pivot(df, "City", "Sales", "sum")
    assert pivot["Total Sales"].sum() == pytest.approx(
        df.dropna(subset=["City"])["Sales"].sum()
    )
    monthly = make_pivot(df, "Date", "Sales", "sum", date_group="month")
    assert monthly.iloc[0, 0] <= monthly.iloc[-1, 0]  # chronological


def test_suggestions_and_charts(df):
    suggestions = suggest_pivots(df)
    titles = [s["title"] for s in suggestions]
    assert any("City wise total Sales" == t for t in titles)
    assert any("trend" in t for t in titles)
    pivot = make_pivot(df, "City", "Sales", "sum")
    for chart_type in ("bar", "line", "pie"):
        fig = make_chart(pivot, chart_type, "City", "Total Sales")
        assert len(fig.data) >= 1
    scatter = make_chart(df, "scatter", "Quantity", "Sales")
    assert len(scatter.data) == 1
    histogram = make_chart(df, "histogram", "Sales")
    assert len(histogram.data) == 1


def test_rule_based_insights_both_languages(df):
    hinglish = rule_based_insights(df, "hinglish")
    english = rule_based_insights(df, "english")
    assert any("Total Sales" in line for line in hinglish)
    assert any("sabse aage" in line for line in hinglish)
    assert any("Missing data" in line for line in english)
    assert rule_based_insights(pd.DataFrame(), "english")


def test_ai_insights_no_key_and_cap_fallback(df):
    no_key = ai_insights(df, None)
    assert not no_key["ok"] and "rule-based" in no_key["message"]
    capped = ai_insights(df, "dummy-not-a-real-key", session_calls_used=AI_SESSION_CAP)
    assert not capped["ok"] and "limit" in capped["message"]


def test_aggregated_summary_has_no_raw_rows(df):
    summary = aggregated_summary(df)
    assert summary["rows"] == len(df)
    assert "Sales" in summary and "total" in summary["Sales"]
    # No order-level identifiers leak into the AI payload.
    assert "ORD-" not in str(summary)
