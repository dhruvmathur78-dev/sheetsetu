# SheetSetu — Company Demo Script (2 minutes)

**One-line pitch:** "Sir/Ma'am, data analyst ka ghanto ka Excel kaam —
cleaning, formula, lookup, pivot, chart — SheetSetu ek-ek click me kar
deta hai, aur formula bhi sikha deta hai."

## Flow (sample data, no file needed)

1. **Upload (10 sec)** — "File na ho to bhi demo ready hai."
   Click **Sample data load karo**. Point at the raw sheet: duplicates,
   missing values, `₹` wale text numbers, alag-alag date formats.
   *"Ye waisa hi raw data hai jaisa real office me milta hai."*

2. **Clean (25 sec)** — Quality report dikhao: 52 rows, 3 duplicates,
   1 blank row, missing cells, numbers-as-text.
   Click **Ek click Auto-Clean**. Before/after: 52 → 48 rows,
   10 → 9 columns, aur "kya-kya badla" ki list.
   *"Missing values maine chhupaye nahi — analyst ko pata hona chahiye.
   Bharna ya hatana uski choice hai."*

3. **Formula Builder (30 sec)** — Type karo: `har city ki total sales`
   Result table + har city ka `=SUMIFS(...)` formula.
   Phir ek aur: `price x quantity par 18% GST` ya
   `sabse zyada sales kis city ki`.
   *"Hindi/Hinglish/English — jaise analyst sochta hai, waise likho.
   Formula yaad nahi karna, par formula milta bhi hai, seekhne ke liye.
   Samajh na aaye to tool jhootha result nahi banata, example deta hai."*

4. **Connect Sheets (25 sec)** — Sales_Raw + City_Info, key `City`
   auto-suggested. **Sheets connect karo** → matched/unmatched counts,
   Surat unmatched dikhega. Neeche XLOOKUP, VLOOKUP, INDEX+MATCH teeno.
   *"Lookup formula yaad kiye bina sheets jud gayi, aur formula bhi mil gaya."*

5. **Pivot & Charts (15 sec)** — "City wise total Sales" suggestion
   **Apply** → pivot + bar chart. Month trend bhi dikha sakte ho.

6. **Insights (10 sec)** — Hinglish insights: total sales, top city,
   best month, missing-data warning. *"Bina AI key ke bhi ye sab chalta
   hai; Groq key ho to AI summary aur jud jata hai — sirf totals jaate
   hain, raw data kabhi nahi."*

7. **Export (15 sec)** — **Poori report Excel download** karke kholo:
   Cleaned_Data, Quality_Report, Pivot — *"Pivot ke numbers typed nahi
   hain, live SUMIFS formulas hain; data badlo, pivot khud update hoga"* —
   native Excel chart, Formulas sheet, Insights sheet.

## Agar sawal aaye

- **"AI kahan hai?"** — Formula builder rule-based hai isliye fast, free
  aur hamesha sahi formula deta hai. AI (Groq) insights summary ke liye
  optional hai, key last me host secrets me jaati hai.
- **"Data safe hai?"** — File session ke bahar save nahi hoti, 10 MB /
  50,000 rows cap hai, export me formula-injection protection hai.
- **"Tech stack?"** — Python, Streamlit, pandas, openpyxl, Plotly.
  Core logic UI se alag hai, 45 automated tests ke saath.
- **"Cost?"** — Streamlit Community Cloud par free deploy, card nahi.
