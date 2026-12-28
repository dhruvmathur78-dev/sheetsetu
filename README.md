# 🌉 SheetSetu — Raw Excel do, ready report lo

**SheetSetu** automates a data analyst's everyday Excel work. Upload a raw
Excel/CSV file and, one click at a time, get it cleaned, ask questions in
plain Hindi/Hinglish/English and receive both the answer **and the real
Excel formula**, connect two sheets without remembering lookup formulas,
auto-build pivots and charts, read an insights summary, and export a
ready report workbook whose pivot values are live Excel formulas with a
native chart.

Built by **Dhruv Mathur** (MCA student, Jaipur) as a company-ready Data
Analytics + Generative AI portfolio project. Free to run, no card, and
fully usable **without any API key**.

## 30-second demo flow

1. **Upload** → click **"Sample data load karo"** (dirty sample sales data:
   duplicates, missing values, numbers/dates as text, casing variants).
2. **Clean** → see the data quality report, click **"Ek click Auto-Clean"**,
   check before/after counts and exactly what changed.
3. **Formula Builder** → type `har city ki total sales` → result table +
   `=SUMIFS(...)` formula for every city, ready to copy.
4. **Connect Sheets** → Sales_Raw + City_Info are pre-suggested on the
   `City` key → matched/unmatched rows + XLOOKUP/VLOOKUP/INDEX+MATCH.
5. **Pivot & Charts** → apply "City wise total Sales" → pivot + chart.
6. **Insights & Templates** → Hinglish insights; download Sales /
   Attendance / Inventory templates.
7. **Export** → download the full report workbook (Cleaned_Data,
   Quality_Report, Pivot with live formulas + native chart, Formulas,
   Insights).

## Features

- **Upload** `.xlsx` / `.xls` / `.csv`, multi-sheet picker, built-in dirty
  sample dataset, second-file upload for lookups.
- **Data quality report** — rows/columns, missing per column, duplicate
  rows/headers, blank rows/columns, mixed types, numbers/dates stored as
  text, extra spaces, casing variants.
- **One-click Auto-Clean** — header cleanup, trimming, casing unification,
  type conversion (≥80% parse rule), duplicate/blank removal, with a
  before/after report. Missing values are kept by default (never silently
  hidden); dropping or filling them is an explicit choice. Original data
  stays viewable.
- **Sort & filter** in one click (equals / contains / greater / less /
  missing checks).
- **Plain-language formula builder** (rule-based, no key): Hindi, Hinglish
  and English — totals, averages, counts, max/min, top group, share %,
  GST, profit margin, column multiplication. Shows understood intent,
  result, and the exact Excel formula (`SUMIFS`, `AVERAGEIFS`, `COUNTIFS`,
  `MAXIFS`, `SUMPRODUCT`, …) with correct column letters/ranges. Unclear
  questions get an honest "samajh nahi aaya" plus example phrasings —
  results are never invented.
- **Sheet connect / lookup** — auto-suggested key columns (name + value
  overlap), left/inner join, matched/unmatched counts, unmatched rows
  table, and equivalent XLOOKUP, VLOOKUP and INDEX+MATCH formulas.
- **Auto pivot + chart suggestions** from column types (categorical /
  numeric / date), one-click apply, manual pivot builder, Plotly bar /
  line / pie / scatter / histogram.
- **Insights summary** — rule-based totals, top category, monthly trend,
  outliers, missing-data warnings, in Hinglish or English. Optional Groq
  AI summary on top (aggregated statistics only, never raw rows).
- **Ready templates** — Sales, Attendance (with status dropdown),
  Inventory: downloadable formatted Excel + loadable sample data.
- **Export** — styled workbook with real pivot formulas referencing the
  cleaned data and a native Excel chart, plus cleaned Excel/CSV.

## Tech & architecture

| Layer | Choice |
| --- | --- |
| UI | Streamlit (free Streamlit Community Cloud deploy, no card) |
| Data engine | pandas + NumPy |
| Excel read/write | openpyxl (`.xlsx`), xlrd (`.xls`) |
| Charts | Plotly (in-app) + native openpyxl chart (export) |
| Optional AI | Groq API (`openai/gpt-oss-120b`), key last, strong no-key fallback |

```
app.py                  Streamlit UI (sidebar steps, design system)
sheetsetu/
  loading.py            raw Excel/CSV loading with caps
  quality.py            quality report, auto-clean, sort, filter
  formula.py            plain-language -> result + Excel formula
  lookup.py             sheet connect, key suggestions, lookup formulas
  pivot_charts.py       pivot/chart suggestions, Plotly builders
  insights.py           rule-based insights + optional Groq summary
  templates.py          sample dirty data + Sales/Attendance/Inventory
  export.py             report workbook with live formulas + chart
  security.py           upload caps, formula-injection sanitisation
tests/                  pytest suite (core logic, export read-back, edges)
docs/DEMO_SCRIPT.md     word-for-word company demo script
```

Core logic is UI-independent and unit-tested; `app.py` is a thin shell.

## Privacy, limits & security

- Uploaded files live only in the browser session — nothing is saved to
  disk or sent anywhere. The optional AI call sends **aggregated
  statistics only** (totals, top groups, missing counts), never raw rows.
- Caps: **10 MB** upload, **50,000 rows**, **100 columns**, 20 sheets.
- CSV/Excel **formula-injection sanitisation** on every export
  (cells starting with `= + - @` are neutralised).
- `unsafe_allow_html` is used only with static author-written markup;
  user data is always escaped or rendered through Streamlit widgets.
- AI insights capped at **5 calls per session**; logging is content-free.
- The Groq key, if used, lives only in Streamlit Secrets / environment —
  never in code, GitHub or chat. See `.streamlit/secrets.toml.example`.

Known limits: formula builder covers common analyst questions (group
totals/averages/counts, share, GST, margin) rather than arbitrary Excel;
`MAXIFS`/`MINIFS` need Excel 2019+; very wide/merged-cell report-style
sheets should be flattened to a header row first.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Tests:

```bash
pip install -r requirements-dev.txt
python -m pytest tests -q
```

## Deploy (free, no card) — Streamlit Community Cloud

1. Push this folder to a GitHub repository (after the owner's OK).
2. Go to [share.streamlit.io](https://share.streamlit.io), sign in with
   GitHub, **New app** → pick the repo, branch `main`, main file `app.py`.
3. Deploy. The app works immediately with no key.
4. **Optional, last step:** for AI insights, open App settings → Secrets
   and paste `GROQ_API_KEY = "your-key"` (create a free key at
   console.groq.com). Never commit the key.

## Author & license

**Dhruv Mathur** — MCA, IIIM (IIS University), Jaipur. Targeting
entry-level Data Analytics and Generative AI roles; Python developer.

No license has been chosen yet — all rights reserved by Dhruv Mathur.
