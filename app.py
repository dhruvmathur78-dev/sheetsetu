"""SheetSetu — raw Excel do, ready report lo.

Streamlit UI over the sheetsetu package. Steps in the sidebar:
Upload → Clean → Formula → Connect → Pivot/Charts → Insights → Export.

Security notes:
- Upload capped at 10 MB / 50,000 rows / 100 columns (see security.py
  and .streamlit/config.toml).
- unsafe_allow_html is used only with static, author-written markup —
  never with user data (audited; grep for unsafe_allow_html).
- Optional Groq key is read from st.secrets / env only, never shown,
  never logged; AI receives aggregated statistics, not raw rows.
- Logging is content-free (event names only).
"""
from __future__ import annotations

import html
import logging
import os

import pandas as pd
import streamlit as st

from sheetsetu.export import build_export_workbook, frame_to_csv_bytes, frame_to_excel_bytes
from sheetsetu.formula import answer_query
from sheetsetu.insights import ai_insights, rule_based_insights
from sheetsetu.loading import load_upload
from sheetsetu.lookup import lookup_join, suggest_key_pairs
from sheetsetu.pivot_charts import AGG_LABELS, column_types, make_chart, make_pivot, suggest_pivots
from sheetsetu.quality import clean_dataframe, filter_dataframe, quality_report, sort_dataframe
from sheetsetu.security import AI_SESSION_CAP, UploadError
from sheetsetu.templates import (
    TEMPLATES,
    sample_city_info,
    sample_dirty_sales,
    sample_workbook_bytes,
    template_frame,
    template_workbook_bytes,
)

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(name)s %(message)s")
logger = logging.getLogger("sheetsetu")

st.set_page_config(page_title="SheetSetu — Raw Excel do, ready report lo",
                   page_icon="🌉", layout="wide")

# Static design CSS only — no user data is ever interpolated here.
st.markdown(
    """
    <style>
      .stApp { background: linear-gradient(180deg, #F0FDFA 0%, #FFFFFF 340px); }
      .block-container { padding-top: 1.2rem; max-width: 1180px; }
      .ss-hero {
        background: linear-gradient(120deg, #0F766E 0%, #155E75 55%, #3730A3 100%);
        border-radius: 20px; padding: 28px 30px; color: #FFFFFF;
        box-shadow: 0 14px 34px rgba(15,118,110,.28); margin-bottom: 18px;
        position: relative; overflow: hidden;
      }
      .ss-hero:after {
        content: ""; position: absolute; right: -70px; top: -90px;
        width: 280px; height: 280px; border-radius: 50%;
        border: 26px solid rgba(255,107,74,.35);
      }
      .ss-hero h1 { font-size: 2.35rem; margin: 0 0 4px 0; letter-spacing: -.5px; }
      .ss-hero .ss-tag { font-size: 1.18rem; font-weight: 650; color: #FDBA9B; margin: 0; }
      .ss-hero .ss-sub { color: #CCFBF1; margin: 8px 0 0 0; max-width: 760px; }
      .ss-badge {
        display: inline-block; background: rgba(255,255,255,.16);
        border: 1px solid rgba(255,255,255,.35); color: #FFFFFF;
        border-radius: 999px; padding: 2px 12px; font-size: .8rem; margin-bottom: 10px;
      }
      .ss-card {
        background: #FFFFFF; border: 1px solid #CCFBF1; border-left: 5px solid #FF6B4A;
        border-radius: 14px; padding: 14px 18px; margin: 10px 0;
        box-shadow: 0 4px 14px rgba(19,78,74,.07);
      }
      .ss-card h4 { margin: 0 0 4px 0; color: #134E4A; }
      .ss-card p { margin: 0; color: #475569; }
      section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #042F2E 0%, #134E4A 60%, #1E1B4B 100%);
      }
      section[data-testid="stSidebar"] * { color: #ECFDF5 !important; }
      section[data-testid="stSidebar"] .stRadio label { font-weight: 600; }
      div.stButton > button {
        border-radius: 999px; font-weight: 650; border: 1px solid #0F766E;
      }
      div.stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #FF6B4A, #F43F5E); border: none; color: #fff;
      }
      div[data-testid="stMetric"] {
        background: #FFFFFF; border: 1px solid #CCFBF1; border-radius: 14px;
        padding: 10px 14px; box-shadow: 0 4px 12px rgba(19,78,74,.06);
      }
    </style>
    """,
    unsafe_allow_html=True,
)

STEPS = [
    "1 · Upload",
    "2 · Clean",
    "3 · Formula Builder",
    "4 · Connect Sheets",
    "5 · Pivot & Charts",
    "6 · Insights & Templates",
    "7 · Export",
]


def init_state() -> None:
    defaults = {
        "sheets": None,          # {sheet_name: raw df}
        "source_name": "",
        "active_sheet": None,
        "cleaned": None,
        "clean_report": None,
        "quality": None,
        "formula_history": [],
        "last_formula": None,
        "pivot": None,
        "pivot_spec": None,
        "insights": [],
        "ai_calls": 0,
        "ai_text": "",
        "merged": None,
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def hero() -> None:
    st.markdown(
        """
        <div class="ss-hero">
          <span class="ss-badge">🌉 SheetSetu · Data Analytics Automator</span>
          <h1>Raw Excel do, ready report lo.</h1>
          <p class="ss-tag">Ek click clean · plain language formula · lookup · charts · insights</p>
          <p class="ss-sub">Ghanto ka Excel kaam minute me — formula yaad karne ki tension
          khatam. Hindi, Hinglish ya English me likho, SheetSetu result ke saath asli
          Excel formula bhi dega.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def set_data(sheets: dict, source_name: str) -> None:
    st.session_state.sheets = sheets
    st.session_state.source_name = source_name
    st.session_state.active_sheet = next(iter(sheets))
    st.session_state.cleaned = None
    st.session_state.clean_report = None
    st.session_state.quality = None
    st.session_state.pivot = None
    st.session_state.pivot_spec = None
    st.session_state.merged = None
    logger.info("data_loaded")


def active_raw() -> pd.DataFrame | None:
    sheets = st.session_state.sheets
    if not sheets:
        return None
    return sheets.get(st.session_state.active_sheet)


def need_data() -> bool:
    if st.session_state.sheets:
        return False
    st.info("Pehle **1 · Upload** step me sample data load karo ya apni Excel/CSV file upload karo.")
    return True


def need_cleaned() -> pd.DataFrame | None:
    df = st.session_state.cleaned
    if df is None:
        st.info("Pehle **2 · Clean** step me ek click **Auto-Clean** chalao — phir ye step khulega.")
    return df


def groq_key() -> str | None:
    try:
        key = st.secrets.get("GROQ_API_KEY")  # type: ignore[attr-defined]
    except Exception:
        key = None
    return key or os.environ.get("GROQ_API_KEY") or None


# ---------------------------------------------------------------- Upload
def page_upload() -> None:
    st.subheader("Step 1 · Data lao")
    col_a, col_b = st.columns(2)
    with col_a:
        st.markdown(
            '<div class="ss-card"><h4>🚀 Bina file ke demo</h4>'
            "<p>Sample dirty sales data (sample data hai) ek click me load karo — "
            "duplicates, missing values, text-me-number sab ke saath, taaki Auto-Clean "
            "ka kaam saaf dikhe.</p></div>",
            unsafe_allow_html=True,
        )
        if st.button("Sample data load karo", type="primary", use_container_width=True):
            set_data(
                {"Sales_Raw": sample_dirty_sales(), "City_Info": sample_city_info()},
                "Sample data (SheetSetu demo)",
            )
            st.success("Sample data load ho gaya — ab Step 2 · Clean par jao.")
        st.download_button(
            "Sample dirty Excel download karo",
            data=sample_workbook_bytes(),
            file_name="sheetsetu-sample-dirty-sales.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col_b:
        st.markdown(
            '<div class="ss-card"><h4>📁 Apni file upload karo</h4>'
            "<p>.xlsx, .xls ya .csv — max 10 MB, 50,000 rows, 100 columns. "
            "File sirf is session me rehti hai, kahin save/upload nahi hoti.</p></div>",
            unsafe_allow_html=True,
        )
        uploaded = st.file_uploader(
            "Excel / CSV file chuno", type=["xlsx", "xls", "csv"],
            label_visibility="collapsed",
        )
        if uploaded is not None:
            try:
                sheets = load_upload(uploaded.name, uploaded.getvalue())
            except UploadError as exc:
                st.error(str(exc))
            else:
                if st.session_state.source_name != uploaded.name:
                    set_data(sheets, uploaded.name)
                st.success(f"'{uploaded.name}' load ho gayi — {len(sheets)} sheet(s) mili.")

    if st.session_state.sheets:
        names = list(st.session_state.sheets)
        chosen = st.selectbox(
            "Kaunsi sheet par kaam karna hai?",
            names,
            index=names.index(st.session_state.active_sheet)
            if st.session_state.active_sheet in names else 0,
        )
        if chosen != st.session_state.active_sheet:
            st.session_state.active_sheet = chosen
            st.session_state.cleaned = None
            st.session_state.quality = None
        df = active_raw()
        st.caption(f"Source: {st.session_state.source_name} · Sheet: {chosen} · "
                   f"{len(df):,} rows × {len(df.columns)} columns (raw, bina saaf kiye)")
        st.dataframe(df.head(50), use_container_width=True)


# ----------------------------------------------------------------- Clean
def page_clean() -> None:
    st.subheader("Step 2 · Quality check + ek click Auto-Clean")
    if need_data():
        return
    df = active_raw()
    quality = quality_report(df)
    st.session_state.quality = quality
    m = st.columns(5)
    m[0].metric("Rows", f"{quality['rows']:,}")
    m[1].metric("Columns", quality["cols"])
    m[2].metric("Missing cells", quality["total_missing"])
    m[3].metric("Duplicate rows", quality["duplicate_rows"])
    m[4].metric("Blank rows/cols",
                f"{quality['blank_rows']} / {len(quality['blank_cols'])}")
    if quality["duplicate_headers"]:
        st.warning("Duplicate headers mile: " + ", ".join(quality["duplicate_headers"]))
    st.markdown("**Column-wise quality report**")
    st.dataframe(quality["per_column"], use_container_width=True, hide_index=True)

    strategy = st.radio(
        "Missing values ke saath kya karein? (default: waise hi rakho — data chhupana nahi hai)",
        ["keep", "drop_rows", "fill"],
        format_func=lambda s: {
            "keep": "Waise hi rakho (recommended)",
            "drop_rows": "Missing wali rows hata do",
            "fill": "Bhar do (number = median, text = 'Unknown')",
        }[s],
        horizontal=True,
    )
    if st.button("✨ Ek click Auto-Clean chalao", type="primary"):
        cleaned, report = clean_dataframe(df, missing_strategy=strategy)
        st.session_state.cleaned = cleaned
        st.session_state.clean_report = report
        logger.info("auto_clean_done")
        st.success("Clean ho gaya! Neeche dekho kya-kya badla.")

    if st.session_state.cleaned is not None:
        report = st.session_state.clean_report
        c = st.columns(4)
        c[0].metric("Pehle rows", report["before_rows"])
        c[1].metric("Ab rows", report["after_rows"])
        c[2].metric("Pehle columns", report["before_cols"])
        c[3].metric("Ab columns", report["after_cols"])
        st.markdown("**Kya-kya badla:**")
        for change in report["changes"]:
            st.markdown(f"- {html.escape(change)}")
        tab_clean, tab_raw = st.tabs(["Cleaned data", "Original data (jaisa tha)"])
        with tab_clean:
            st.dataframe(st.session_state.cleaned.head(100), use_container_width=True)
        with tab_raw:
            st.dataframe(df.head(100), use_container_width=True)

        st.markdown("**Ek click sort / filter**")
        cleaned = st.session_state.cleaned
        s1, s2, s3 = st.columns([2, 1, 1])
        sort_col = s1.selectbox("Sort column", list(cleaned.columns))
        ascending = s2.selectbox("Order", ["Chhota → Bada", "Bada → Chhota"]) == "Chhota → Bada"
        view = cleaned
        if s3.button("Sort karo", use_container_width=True):
            view = sort_dataframe(cleaned, sort_col, ascending)
            st.session_state.cleaned = view
            st.rerun()
        f1, f2, f3, f4 = st.columns([2, 2, 2, 1])
        filter_col = f1.selectbox("Filter column", list(cleaned.columns))
        operator = f2.selectbox(
            "Condition",
            ["equals", "contains", "greater", "less", "is_missing", "not_missing"],
            format_func=lambda o: {
                "equals": "Barabar hai", "contains": "Me ye text hai",
                "greater": "Se bada hai", "less": "Se chhota hai",
                "is_missing": "Khaali hai", "not_missing": "Khaali nahi hai",
            }[o],
        )
        filter_value = f3.text_input("Value", "")
        if f4.button("Filter karo", use_container_width=True):
            try:
                filtered = filter_dataframe(cleaned, filter_col, operator, filter_value)
            except ValueError as exc:
                st.error(str(exc))
            else:
                st.caption(f"Filter ke baad {len(filtered):,} rows")
                st.dataframe(filtered.head(100), use_container_width=True)
        d1, d2 = st.columns(2)
        d1.download_button(
            "Cleaned Excel download",
            data=frame_to_excel_bytes(cleaned, "Cleaned_Data"),
            file_name="sheetsetu-cleaned.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        d2.download_button(
            "Cleaned CSV download",
            data=frame_to_csv_bytes(cleaned),
            file_name="sheetsetu-cleaned.csv",
            mime="text/csv",
            use_container_width=True,
        )


# --------------------------------------------------------------- Formula
def page_formula() -> None:
    st.subheader("Step 3 · Plain language me formula banao")
    df = need_cleaned()
    if df is None:
        return
    st.caption("Hindi, Hinglish ya English — jaise likhoge, result + asli Excel formula milega.")
    examples = [
        "har city ki total sales",
        "average price by category",
        "kitne orders har city me",
        "sabse zyada sales kis city ki",
        "price x quantity par 18% GST",
        "profit margin percent",
        "city wise sales share percentage",
    ]
    cols = st.columns(4)
    for i, example in enumerate(examples):
        if cols[i % 4].button(example, use_container_width=True):
            st.session_state.formula_query = example
    query = st.text_input(
        "Apna sawal likho",
        value=st.session_state.get("formula_query", ""),
        placeholder="har city ki total sales",
    )
    if st.button("Formula banao", type="primary") and query.strip():
        result = answer_query(query, df)
        st.session_state.last_formula = (query, result)
        if result.understood:
            st.session_state.formula_history.append(
                {"question": query, "intent": result.intent, "formula": result.formula}
            )
        logger.info("formula_answered")
    if st.session_state.last_formula:
        asked, result = st.session_state.last_formula
        if not result.understood:
            st.warning(result.intent)
            st.markdown(html.escape(result.explanation))
            st.markdown("**Aise likh kar try karo:**")
            for suggestion in result.suggestions:
                st.markdown(f"- `{html.escape(suggestion)}`")
        else:
            st.success(f"Samjha: {result.intent}")
            if result.value is not None:
                st.metric(result.value_label, f"{result.value:,.2f}")
            if result.result_table is not None:
                st.dataframe(result.result_table, use_container_width=True, hide_index=True)
            st.markdown("**Excel formula (copy karo):**")
            st.code(result.formula, language="text")
            st.caption(result.explanation)


# --------------------------------------------------------------- Connect
def page_connect() -> None:
    st.subheader("Step 4 · Sheets connect karo (lookup, bina formula yaad kiye)")
    if need_data():
        return
    sheets = dict(st.session_state.sheets)
    if st.session_state.cleaned is not None:
        sheets = {"Cleaned_Data": st.session_state.cleaned, **sheets}
    second = st.file_uploader(
        "Dusri file (optional) — warna isi workbook ki dusri sheet use karo",
        type=["xlsx", "xls", "csv"], key="second_file",
    )
    if second is not None:
        try:
            for name, frame in load_upload(second.name, second.getvalue()).items():
                sheets[f"{second.name} · {name}"] = frame
        except UploadError as exc:
            st.error(str(exc))
    names = list(sheets)
    if len(names) < 2:
        st.info("Connect karne ke liye do sheets chahiye — sample data me Sales_Raw + City_Info ready hain.")
        return
    c1, c2 = st.columns(2)
    left_name = c1.selectbox("Left sheet (jisme data laana hai)", names, index=0,
                             key="connect_left_sheet")
    # Default right sheet: a lookup/info sheet if present, else the last one
    # that is not the left sheet (demo: Cleaned_Data + City_Info).
    right_default = next(
        (i for i, n in enumerate(names) if "info" in n.lower() and n != left_name),
        next((i for i in range(len(names) - 1, -1, -1) if names[i] != left_name), 0),
    )
    right_name = c2.selectbox(
        "Right sheet (jahan se data aayega)", names,
        index=right_default, key="connect_right_sheet",
    )
    left, right = sheets[left_name], sheets[right_name]
    suggestions = suggest_key_pairs(left, right)
    if suggestions:
        top = suggestions[0]
        st.caption(
            f"💡 Sujhaav: '{top['left_key']}' ↔ '{top['right_key']}' "
            f"({top['overlap_pct']}% values match hoti hain)"
        )
    k1, k2, k3 = st.columns(3)
    left_key = k1.selectbox(
        "Left key column", list(left.columns),
        index=list(left.columns).index(suggestions[0]["left_key"]) if suggestions else 0,
        key=f"connect_left_key_{left_name}_{right_name}",
    )
    right_key = k2.selectbox(
        "Right key column", list(right.columns),
        index=list(right.columns).index(suggestions[0]["right_key"]) if suggestions else 0,
        key=f"connect_right_key_{left_name}_{right_name}",
    )
    how = k3.selectbox(
        "Join type", ["left", "inner"],
        format_func=lambda h: "Left (sab rows rakho)" if h == "left" else "Inner (sirf matched)",
    )
    bring_options = [c for c in right.columns if c != right_key]
    bring = st.multiselect("Right sheet se kaunse column laane hain?", bring_options,
                            default=bring_options)
    if st.button("🔗 Sheets connect karo", type="primary"):
        try:
            outcome = lookup_join(left, right, left_key, right_key, bring,
                                  how=how, right_sheet_name=right_name.split(" · ")[-1])
        except ValueError as exc:
            st.error(str(exc))
        else:
            st.session_state.merged = outcome
            logger.info("lookup_done")
    outcome = st.session_state.merged
    if outcome:
        m = st.columns(4)
        m[0].metric("Left rows", outcome["total_left_rows"])
        m[1].metric("Matched", outcome["matched_rows"])
        m[2].metric("Unmatched", outcome["unmatched_rows"])
        m[3].metric("Right duplicate keys", outcome["duplicate_right_keys"])
        st.markdown("**Connected data**")
        st.dataframe(outcome["merged"].head(100), use_container_width=True)
        if outcome["unmatched_rows"]:
            st.markdown("**Unmatched rows (right sheet me nahi mili)**")
            st.dataframe(outcome["unmatched"].head(50), use_container_width=True)
        st.markdown("**Yahi kaam Excel formula se (copy karo):**")
        for name, formula in outcome["formulas"].items():
            st.caption(name)
            st.code(formula, language="text")
        st.download_button(
            "Connected Excel download",
            data=frame_to_excel_bytes(outcome["merged"], "Connected_Data"),
            file_name="sheetsetu-connected.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


# --------------------------------------------------------- Pivot & Charts
def page_pivot() -> None:
    st.subheader("Step 5 · Auto pivot + charts")
    df = need_cleaned()
    if df is None:
        return
    st.markdown("**SheetSetu ke sujhaav (data dekh kar)**")
    suggestions = suggest_pivots(df)
    for i, suggestion in enumerate(suggestions[:6]):
        col_text, col_btn = st.columns([5, 1])
        with col_text:
            st.markdown(
                f'<div class="ss-card"><h4>{html.escape(suggestion["title"])}</h4>'
                f'<p>{html.escape(suggestion["reason"])}</p></div>',
                unsafe_allow_html=True,
            )
        if col_btn.button("Apply", key=f"apply_{i}", use_container_width=True):
            if suggestion["chart"] in ("scatter", "histogram"):
                st.session_state.pivot = None
                st.session_state.pivot_spec = {**suggestion, "raw_chart": True}
            else:
                st.session_state.pivot = make_pivot(
                    df, suggestion["rows"], suggestion["values"],
                    suggestion["agg"], suggestion.get("date_group"),
                )
                st.session_state.pivot_spec = suggestion
            st.rerun()

    st.markdown("**Ya khud pivot banao**")
    types = column_types(df)
    group_options = types["categorical"] + types["date"] + types["numeric"]
    p1, p2, p3, p4 = st.columns(4)
    rows = p1.selectbox("Rows (group by)", group_options)
    values = p2.selectbox("Values", types["numeric"] or list(df.columns))
    agg = p3.selectbox("Hisab", list(AGG_LABELS),
                       format_func=lambda a: AGG_LABELS[a])
    chart_type = p4.selectbox("Chart", ["bar", "line", "pie"])
    if st.button("Pivot + chart banao", type="primary"):
        date_group = "month" if rows in types["date"] else None
        st.session_state.pivot = make_pivot(df, rows, values, agg, date_group)
        st.session_state.pivot_spec = {
            "rows": rows, "values": values, "agg": agg, "chart": chart_type,
            "title": f"{rows} wise {AGG_LABELS[agg].lower()} {values}",
            "date_group": date_group,
        }
    spec = st.session_state.pivot_spec
    if spec and spec.get("raw_chart"):
        fig = make_chart(df, spec["chart"], spec["rows"],
                         spec["values"] if spec["chart"] == "scatter" else None,
                         title=spec["title"])
        st.plotly_chart(fig, use_container_width=True)
    elif st.session_state.pivot is not None and spec:
        pivot = st.session_state.pivot
        st.dataframe(pivot, use_container_width=True, hide_index=True)
        fig = make_chart(pivot, spec.get("chart", "bar"), pivot.columns[0],
                         pivot.columns[1], title=spec.get("title", "Pivot chart"))
        st.plotly_chart(fig, use_container_width=True)


# ----------------------------------------------------- Insights/Templates
def page_insights() -> None:
    st.subheader("Step 6 · Insights + ready templates")
    df = need_cleaned()
    if df is not None:
        lang = st.radio("Insights ki bhasha", ["hinglish", "english"],
                        format_func=lambda l: "Hinglish" if l == "hinglish" else "English",
                        horizontal=True)
        insights = rule_based_insights(df, lang)
        st.session_state.insights = insights
        for line in insights:
            st.markdown(
                f'<div class="ss-card"><p>💡 {html.escape(line)}</p></div>',
                unsafe_allow_html=True,
            )
        st.markdown("**Optional AI insights (Groq)**")
        st.caption(
            f"AI ko sirf totals/top-groups jaisi aggregated jaankari jaati hai, raw rows kabhi nahi. "
            f"Per-session limit: {AI_SESSION_CAP} baar. Bina key ke upar wale insights hi poora kaam karte hain."
        )
        if st.button("AI insights banao"):
            outcome = ai_insights(df, groq_key(), st.session_state.ai_calls, lang)
            if outcome["ok"]:
                st.session_state.ai_calls += 1
                st.session_state.ai_text = outcome["text"]
            else:
                st.info(outcome["message"])
        if st.session_state.ai_text:
            st.markdown(st.session_state.ai_text)

    st.markdown("**Ready templates** — download karo, apna data bharo, wapas upload karo")
    cols = st.columns(3)
    for col, (name, spec) in zip(cols, TEMPLATES.items()):
        with col:
            st.markdown(
                f'<div class="ss-card"><h4>{html.escape(name)} Template</h4>'
                f'<p>{html.escape(spec["description"])}</p></div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                f"{name} template download",
                data=template_workbook_bytes(name),
                file_name=f"sheetsetu-{name.lower()}-template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            if st.button(f"{name} sample load karo", use_container_width=True):
                set_data({name: template_frame(name)}, f"{name} template sample")
                st.success(f"{name} sample load ho gaya — Step 2 se aage badho.")


# ---------------------------------------------------------------- Export
def page_export() -> None:
    st.subheader("Step 7 · Ready report Excel me lo")
    df = need_cleaned()
    if df is None:
        return
    pivot = st.session_state.pivot
    spec = st.session_state.pivot_spec
    pivot_spec = None
    if pivot is not None and spec and not spec.get("raw_chart") and not spec.get("date_group"):
        pivot_spec = {"rows": spec["rows"], "values": spec["values"], "agg": spec["agg"]}
    insights = st.session_state.insights or rule_based_insights(df)
    st.markdown(
        "Export workbook me hoga: **Cleaned_Data** (styled, filters ke saath) · "
        "**Quality_Report** · **Pivot** (real SUMIFS formulas + native Excel chart) · "
        "**Formulas** (tumhare banaye formulas) · **Insights**. "
        "Pivot formulas live hain — Cleaned_Data badloge to pivot khud update hoga."
    )
    if pivot is None:
        st.caption("Tip: Step 5 me ek pivot apply karoge to wo bhi export me chart ke saath aayega.")
    workbook = build_export_workbook(
        cleaned=df,
        quality=st.session_state.quality,
        pivot=pivot,
        pivot_spec=pivot_spec,
        formulas=st.session_state.formula_history,
        insights=insights,
    )
    st.download_button(
        "📥 Poori report Excel download karo",
        data=workbook,
        file_name="sheetsetu-report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
    d1, d2 = st.columns(2)
    d1.download_button(
        "Sirf cleaned Excel",
        data=frame_to_excel_bytes(df, "Cleaned_Data"),
        file_name="sheetsetu-cleaned.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    d2.download_button(
        "Sirf cleaned CSV",
        data=frame_to_csv_bytes(df),
        file_name="sheetsetu-cleaned.csv",
        mime="text/csv",
        use_container_width=True,
    )
    st.caption(
        "Privacy: tumhari file is session ke bahar kahin save nahi hoti. "
        "Export me formula-injection protection lagi hai (=, +, -, @ se shuru hone "
        "wale text cells safe bante hain)."
    )


def main() -> None:
    init_state()
    with st.sidebar:
        st.markdown("## 🌉 SheetSetu")
        st.caption("Raw Excel do, ready report lo.")
        step = st.radio("Steps", STEPS, label_visibility="collapsed")
        st.divider()
        if st.session_state.sheets:
            st.caption(f"📄 {st.session_state.source_name}")
            st.caption(f"Sheet: {st.session_state.active_sheet}")
            if st.session_state.cleaned is not None:
                st.caption(f"✅ Cleaned: {len(st.session_state.cleaned):,} rows ready")
        else:
            st.caption("Abhi koi data load nahi hai.")
        st.divider()
        st.caption("By Dhruv Mathur · Free tool · Bina API key ke chalta hai")
    hero()
    pages = {
        STEPS[0]: page_upload,
        STEPS[1]: page_clean,
        STEPS[2]: page_formula,
        STEPS[3]: page_connect,
        STEPS[4]: page_pivot,
        STEPS[5]: page_insights,
        STEPS[6]: page_export,
    }
    pages[step]()


if __name__ == "__main__":
    main()
