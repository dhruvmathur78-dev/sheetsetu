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
import streamlit.components.v1 as components

from sheetsetu.export import build_export_workbook, frame_to_csv_bytes, frame_to_excel_bytes
from sheetsetu.flow import (
    CLEAN_STEP,
    STEP_SHORT,
    STEPS,
    next_step,
    prev_step,
    should_auto_advance,
)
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

def init_state() -> None:
    defaults = {
        "step": STEPS[0],
        "pending_step": None,
        "advanced_for": None,    # loaded_id we already auto-advanced for
        "flash": "",             # success note shown on the step we land on
        "scroll_nonce": 0,
        "scroll_target": "top",  # "top" | "result"
        "_scroll_rendered": 0,
        "_last_step": None,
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


def request_scroll(target: str = "result") -> None:
    """Ask for a scroll on this/next render (top of step, or result)."""
    st.session_state.scroll_target = target
    st.session_state.scroll_nonce += 1


def goto(step: str, flash: str = "") -> None:
    """Move to another step and rerun.

    The sidebar radio owns the "step" widget state, so the change is
    parked in pending_step and applied in main() before the radio is
    created — setting a widget's state after it renders raises.
    """
    st.session_state.pending_step = step
    if flash:
        st.session_state.flash = flash
    request_scroll("top")
    st.rerun()


def nav_to(step: str, flash: str = "") -> None:
    """Button on_click version of goto(): callbacks run before the
    script reruns, so they may set the radio's "step" state directly
    and no explicit rerun is needed."""
    st.session_state.step = step
    st.session_state.pending_step = None
    if flash:
        st.session_state.flash = flash
    request_scroll("top")


def render_scroll() -> None:
    """Emit the scroll snippet once per request (static JS only).

    The nonce is an internal integer and the target an internal enum —
    no user data is interpolated. On narrow screens it also tries to
    close the sidebar after a step change so the new step is visible
    (best effort: Streamlit exposes no Python API for this).
    """
    nonce = st.session_state.scroll_nonce
    if nonce == st.session_state._scroll_rendered:
        return
    st.session_state._scroll_rendered = nonce
    target = "result" if st.session_state.scroll_target == "result" else "top"
    components.html(
        f"""
        <script>
        // sheetsetu-scroll-{nonce}-{target}
        setTimeout(function () {{
          try {{
            var doc = window.parent.document;
            if (window.parent.innerWidth < 768) {{
              var btn = doc.querySelector(
                '[data-testid="stSidebarCollapseButton"] button, ' +
                'button[data-testid="stSidebarCollapseButton"]');
              var sb = doc.querySelector('section[data-testid="stSidebar"]');
              if (btn && sb && sb.getAttribute('aria-expanded') === 'true') {{
                btn.click();
              }}
            }}
            if ("{target}" === "result") {{
              var el = doc.getElementById('ss-result');
              if (el) {{ el.scrollIntoView({{behavior: 'smooth', block: 'start'}}); return; }}
            }}
            var main = doc.querySelector('[data-testid="stAppViewContainer"]') ||
                       doc.querySelector('section.main');
            if (main) main.scrollTo({{top: 0, behavior: 'smooth'}});
            window.parent.scrollTo({{top: 0, behavior: 'smooth'}});
          }} catch (e) {{}}
        }}, 350);
        </script>
        """,
        height=0,
    )


def result_anchor() -> None:
    """Static anchor that render_scroll() scrolls into view."""
    st.markdown('<div id="ss-result"></div>', unsafe_allow_html=True)


def step_nav(step: str, where: str) -> None:
    """Visible main-area prev/next buttons — phone users never need
    the hidden sidebar to move forward."""
    prev_s, next_s = prev_step(step), next_step(step)
    idx = STEPS.index(step) + 1
    st.caption(f"Step {idx} / {len(STEPS)} · {STEP_SHORT[step]}")
    col_prev, col_next = st.columns(2)
    if prev_s:
        col_prev.button(
            f"← {STEP_SHORT[prev_s]}", key=f"nav_prev_{where}",
            use_container_width=True, on_click=nav_to, args=(prev_s,),
        )
    if next_s:
        col_next.button(
            f"Agla step: {STEP_SHORT[next_s]} →", key=f"nav_next_{where}",
            type="primary", use_container_width=True,
            on_click=nav_to, args=(next_s,),
        )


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
        def load_sample() -> None:
            set_data(
                {"Sales_Raw": sample_dirty_sales(), "City_Info": sample_city_info()},
                "Sample data (SheetSetu demo)",
            )
            st.session_state.advanced_for = "sample"
            nav_to(CLEAN_STEP,
                   flash="✅ Sample data load ho gaya (52 rows) — ye raha Step 2 · Clean. "
                         "Neeche quality report dekho, phir Auto-Clean chalao 👇")

        st.button("🧪 Sample data load karo", type="primary",
                  use_container_width=True, on_click=load_sample)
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
                loaded_id = f"upload:{uploaded.name}:{uploaded.size}"
                if should_auto_advance(loaded_id, st.session_state.advanced_for):
                    set_data(sheets, uploaded.name)
                    st.session_state.advanced_for = loaded_id
                    goto(CLEAN_STEP,
                         flash=f"✅ '{uploaded.name}' load ho gayi — "
                               f"{len(sheets)} sheet(s) mili. Ye raha Step 2 · Clean 👇")
                elif st.session_state.source_name != uploaded.name:
                    set_data(sheets, uploaded.name)
                st.success(f"'{uploaded.name}' load hai — {len(sheets)} sheet(s).")

    if st.session_state.sheets:
        st.button("Step 2 · Clean par jao →", type="primary",
                  use_container_width=True, key="upload_next",
                  on_click=nav_to, args=(CLEAN_STEP,))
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
        request_scroll("result")
        st.success("Clean ho gaya! Neeche dekho kya-kya badla.")

    if st.session_state.cleaned is not None:
        result_anchor()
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
    def run_formula(text: str) -> None:
        result = answer_query(text, df)
        st.session_state.last_formula = (text, result)
        if result.understood:
            st.session_state.formula_history.append(
                {"question": text, "intent": result.intent, "formula": result.formula}
            )
        logger.info("formula_answered")
        request_scroll("result")

    st.caption("Example par tap karo — formula turant ban jayega:")
    cols = st.columns(4)
    for i, example in enumerate(examples):
        if cols[i % 4].button(example, use_container_width=True,
                              key=f"formula_example_{i}"):
            # Set before the text_input below is created this run, so the
            # box shows the example; then run it immediately (Update 7 —
            # a chip tap must not feel like "nothing happened").
            st.session_state.formula_query_input = example
            run_formula(example)
    query = st.text_input(
        "Apna sawal likho",
        key="formula_query_input",
        placeholder="har city ki total sales",
    )
    if st.button("Formula banao", type="primary") and query.strip():
        run_formula(query)
    if st.session_state.last_formula:
        result_anchor()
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
            request_scroll("result")
    outcome = st.session_state.merged
    if outcome:
        result_anchor()
        st.success(f"✅ Connect ho gaya! {outcome['matched_rows']} rows match hue, "
                   f"{outcome['unmatched_rows']} rows ka match nahi mila.")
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
        def apply_suggestion(sugg: dict = suggestion) -> None:
            if sugg["chart"] in ("scatter", "histogram"):
                st.session_state.pivot = None
                st.session_state.pivot_spec = {**sugg, "raw_chart": True}
            else:
                st.session_state.pivot = make_pivot(
                    df, sugg["rows"], sugg["values"],
                    sugg["agg"], sugg.get("date_group"),
                )
                st.session_state.pivot_spec = sugg
            request_scroll("result")

        col_btn.button("Apply", key=f"apply_{i}", use_container_width=True,
                       on_click=apply_suggestion)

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
        request_scroll("result")
    spec = st.session_state.pivot_spec
    chart_config = {"displaylogo": False,
                    "modeBarButtonsToRemove": ["lasso2d", "select2d"]}
    if spec and spec.get("raw_chart"):
        result_anchor()
        fig = make_chart(df, spec["chart"], spec["rows"],
                         spec["values"] if spec["chart"] == "scatter" else None,
                         title=spec["title"])
        st.plotly_chart(fig, use_container_width=True, config=chart_config)
    elif st.session_state.pivot is not None and spec:
        result_anchor()
        pivot = st.session_state.pivot
        st.dataframe(pivot, use_container_width=True, hide_index=True)
        fig = make_chart(pivot, spec.get("chart", "bar"), pivot.columns[0],
                         pivot.columns[1], title=spec.get("title", "Pivot chart"))
        st.plotly_chart(fig, use_container_width=True, config=chart_config)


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
            def load_template(tname: str = name) -> None:
                set_data({tname: template_frame(tname)}, f"{tname} template sample")
                st.session_state.advanced_for = f"template:{tname}"
                nav_to(CLEAN_STEP,
                       flash=f"✅ {tname} sample load ho gaya — ye raha Step 2 · Clean 👇")

            st.button(f"{name} sample load karo", use_container_width=True,
                      on_click=load_template)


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
    # Apply a parked step change before the sidebar radio (which owns
    # the "step" widget state) is created.
    if st.session_state.pending_step in STEPS:
        st.session_state.step = st.session_state.pending_step
    st.session_state.pending_step = None
    with st.sidebar:
        st.markdown("## 🌉 SheetSetu")
        st.caption("Raw Excel do, ready report lo.")
        step = st.radio("Steps", STEPS, key="step", label_visibility="collapsed")
        st.divider()
        # Placeholder filled AFTER the page runs, so the status can
        # never be stale (Update 7: it used to say "koi data load
        # nahi hai" right after the sample loaded).
        status_slot = st.empty()
        st.divider()
        st.caption("By Dhruv Mathur · Free tool · Bina API key ke chalta hai")
    if step != st.session_state._last_step:
        if st.session_state._last_step is not None:
            request_scroll("top")
        st.session_state._last_step = step
    hero()
    if st.session_state.flash:
        st.success(st.session_state.flash)
        st.session_state.flash = ""
    step_nav(step, "top")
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
    st.divider()
    step_nav(step, "bottom")
    with status_slot.container():
        if st.session_state.sheets:
            st.caption(f"📄 {st.session_state.source_name}")
            st.caption(f"Sheet: {st.session_state.active_sheet}")
            if st.session_state.cleaned is not None:
                st.caption(f"✅ Cleaned: {len(st.session_state.cleaned):,} rows ready")
        else:
            st.caption("Abhi koi data load nahi hai.")
    render_scroll()


if __name__ == "__main__":
    main()
