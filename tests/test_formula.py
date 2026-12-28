import pandas as pd
import pytest

from sheetsetu.formula import answer_query
from sheetsetu.quality import clean_dataframe
from sheetsetu.templates import sample_dirty_sales


@pytest.fixture(scope="module")
def df():
    cleaned, _ = clean_dataframe(sample_dirty_sales())
    return cleaned


@pytest.mark.parametrize(
    "query",
    ["har city ki total sales", "city wise total sales", "total sales by city"],
)
def test_total_sales_by_city_phrasings(df, query):
    result = answer_query(query, df)
    assert result.understood
    assert result.formula.startswith("=SUMIFS($H$2:$H$49,$C$2:$C$49,")
    table = result.result_table.set_index("City")
    expected = df.groupby("City")["Sales"].sum()
    for city, total in expected.items():
        assert table.loc[city, "Total Sales"] == pytest.approx(total)
        assert f'"{city}"' in table.loc[city, "Excel Formula"]


def test_average_price_by_category(df):
    result = answer_query("average price by category", df)
    assert result.understood
    assert result.formula.startswith("=AVERAGEIFS($G$2:$G$49,$D$2:$D$49,")
    expected = df.groupby("Category")["Price"].mean()
    table = result.result_table.set_index("Category")
    for category, avg in expected.items():
        assert table.loc[category, "Average Price"] == pytest.approx(avg)


def test_count_orders_per_city(df):
    result = answer_query("kitne orders har city me", df)
    assert result.understood
    assert result.formula.startswith("=COUNTIFS($C$2:$C$49,")
    assert result.result_table["Count"].sum() == df["City"].notna().sum()


def test_top_city_by_sales(df):
    result = answer_query("sabse zyada sales kis city ki", df)
    assert result.understood
    expected_city = df.groupby("City")["Sales"].sum().idxmax()
    assert expected_city in result.value_label
    assert result.value == pytest.approx(df.groupby("City")["Sales"].sum().max())


def test_gst_on_price_times_quantity(df):
    result = answer_query("price × quantity par 18% GST", df)
    assert result.understood
    taxable = float((df["Price"] * df["Quantity"]).sum())
    assert result.value == pytest.approx(taxable * 0.18)
    assert result.formula == "=SUMPRODUCT($G$2:$G$49,$F$2:$F$49)*18%"


def test_profit_margin_percent(df):
    result = answer_query("profit margin percent", df)
    assert result.understood
    expected = 100 * df["Profit"].sum() / df["Sales"].sum()
    assert result.value == pytest.approx(round(expected, 2))
    assert result.formula == "=SUM($I$2:$I$49)/SUM($H$2:$H$49)"


def test_share_percentage(df):
    result = answer_query("city wise sales share percentage", df)
    assert result.understood
    assert result.result_table["Share %"].sum() == pytest.approx(100, abs=0.1)
    assert "/SUM($H$2:$H$49)" in result.formula


def test_overall_total_and_max(df):
    total = answer_query("total sales", df)
    assert total.understood and total.formula == "=SUM($H$2:$H$49)"
    assert total.value == pytest.approx(df["Sales"].sum())
    maximum = answer_query("maximum sales", df)
    assert maximum.formula == "=MAX($H$2:$H$49)"
    assert maximum.value == pytest.approx(df["Sales"].max())


def test_devanagari_query(df):
    result = answer_query("हर शहर की कुल बिक्री", df)
    assert result.understood
    assert result.formula.startswith("=SUMIFS(")


def test_multiply_columns(df):
    result = answer_query("price x quantity", df)
    assert result.understood
    assert result.formula == "=G2*F2"
    assert result.value == pytest.approx(float((df["Price"] * df["Quantity"]).sum()))


def test_unclear_query_never_invents(df):
    result = answer_query("kuch bhi ulta seedha batao", df)
    assert not result.understood
    assert result.value is None
    assert result.suggestions


def test_missing_column_query_is_honest():
    small = pd.DataFrame({"City": ["Jaipur"], "Sales": [100]})
    result = answer_query("profit margin percent", small)
    assert not result.understood


def test_empty_data_query():
    result = answer_query("total sales", pd.DataFrame())
    assert not result.understood
