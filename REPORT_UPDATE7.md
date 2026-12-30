# SheetSetu Update 7 — Phone flow fix (report)

**LOCAL ONLY.** Ye fix sirf is computer par bana hai. Live site
https://sheetsetu.streamlit.app/ par abhi bhi **purana flow** chal raha
hai — jab tak Dhruv OK nahi karta, kuch GitHub par push nahi hoga aur
kuch deploy nahi hoga. Koi API key add/use nahi hui.

## Kya galat tha (Dhruv ki complaint)

Dhruv ne 2026-12-30 ko kaha: *"Mena sample pdf add kiya fir uske baad
kuch bhi nhi ho rha h fir se test karo"* (SheetSetu Excel/CSV tool hai,
PDF wala project AI PDF Assistant hai — lekin sample-data wala point
sahi tha).

Live phone-width retest me mila: app andar se pura chalta tha, lekin
phone par lagta tha kuch ho hi nahi raha:

1. "Sample data load karo" dabane par data load ho jata tha, par page
   na scroll hota tha, na Step 2 par jata tha. Success message screen
   ke neeche chhupa tha; main area me aage badhne ka koi button nahi tha.
   Steps chhupe hue sidebar ">" arrow ke peeche the.
2. Sidebar sample load ke baad bhi "Abhi koi data load nahi hai" dikhata
   tha (purana/stale status).
3. Step chunne ke baad sidebar poori phone screen dhak leta tha, "<"
   dabakar band karna padta tha.
4. Formula Builder ke example chips sirf text box bharte the; "Formula
   banao" dabaye bina kuch nahi hota tha.
5. Results screen ke neeche bante the, scroll nahi hota tha; naya step
   beech-page se khul sakta tha.
6. Pivot chart ka title toolbar icons se takrata tha.

## Kya badla (file-by-file)

### `sheetsetu/flow.py` (nayi file)
- Pure navigation logic, Streamlit import nahi — isliye unit-test ho
  sakta hai: `STEPS`, `next_step` / `prev_step`, aur
  `should_auto_advance(loaded_id, advanced_for)`.
- Auto-advance ek hi baar per loaded source: sample ya nayi file load
  hote hi Step 2 khulta hai, lekin Step 1 par wapas jaane par wahi file
  uploader me padi ho to app dobara aage nahi kheenchta. Dusri file
  load karne par phir advance hota hai.

### `app.py`
- **Auto-advance:** Sample button, file upload (parse safal hote hi,
  file naam+size se pehchan ke saath), aur template sample — teeno ab
  seedha **Step 2 · Clean** par le jate hain, upar green message ke
  saath ("✅ Sample data load ho gaya (52 rows) — ye raha Step 2 ·
  Clean…"). Step 1 par data pehle se load ho to bada primary button
  "Step 2 · Clean par jao →" bhi dikhta hai.
- **Main-area navigation:** Har step par upar aur neeche bade
  "← Pichla" / "Agla step: … →" button + "Step X / 7" caption. Phone
  user ko sidebar kholne ki zaroorat hi nahi. Sidebar bhi rakha hai.
- **Sidebar status fresh:** Status ab page chalne ke *baad* bharta hai
  (placeholder slot), isliye load ke turant baad sahi source/rows
  dikhte hain — stale "koi data load nahi hai" khatm.
- **Scroll:** Step badalne par page upar se khulta hai; Auto-Clean,
  Formula, Connect aur Pivot ke result par screen khud result tak
  scroll hoti hai. Chhota static JS snippet hai (sirf internal nonce +
  "top/result" enum, koi user data nahi) — `unsafe_allow_html` audit
  clean hai, saari jagah static/escaped markup hi hai.
- **Sidebar auto-close (best effort):** Chhoti screen (<768px) par step
  badalne ke baad wahi snippet sidebar band karne ki koshish karta hai.
- **Formula chips:** Example par tap karte hi formula **turant banta
  hai** aur result par scroll hota hai; text box me example bhi dikhta
  hai.
- Connect safal hone par ab upar "✅ Connect ho gaya! X rows match
  hue…" message bhi aata hai.
- Design, Hinglish labels, hero ("Raw Excel do, ready report lo."),
  security caps (10 MB / 50k rows / 100 cols) aur secrets handling
  (GROQ_API_KEY sirf st.secrets/env se, default blank) — sab waise ke
  waise. Koi nayi dependency nahi.

### `sheetsetu/pivot_charts.py`
- Chart title top-left pin kiya aur top margin 50 → 84 kiya, taaki
  Plotly toolbar (top-right) title se na takraye. App me chart config
  se logo/lasso/select buttons bhi hataye.

### `tests/test_flow.py` (nayi file, 3 tests)
- Auto-advance once-per-source rules, step navigation order, chart
  title/margin spacing.

### `scripts/make_preview_update7.py` (nayi file)
- Preview image banata hai asli sample pipeline ke numbers se
  (52 rows, Auto-Clean 52 → 48). Image par saaf likha hai:
  "Rendered preview (not a live screenshot)".

## Kya use kiya

Python + Streamlit 1.41.1 (pinned requirements wali hi), pandas,
Plotly, Pillow (sirf preview ke liye, pehle se tha). Koi naya package,
koi API key, koi card/cost nahi.

## Test results

- **pytest: 48/48 passed** (pehle 45 the, 3 naye flow tests jude).
- **Headless AppTest flow (asli app.py chalakar):**
  - Sample button click → seedha Step 2 · Clean, quality report
    (Rows 52, Columns 10, Missing 13, Duplicates 3), green message
    dikha, sidebar status fresh (stale message nahi).
  - Auto-Clean click → 52 → 48 rows, 10 → 9 columns.
  - "Agla step" button → Step 3 · Formula Builder.
  - Example chip "har city ki total sales" tap → formula turant bana,
    `=SUMIFS($H$2:$H$49,$C$2:$C$49,"City ka naam")`, "Samjha" message.
  - Koi exception nahi.
- **Local server boot:** HTTP 200 (root aur health dono).
- Upload auto-advance ka logic unit tests se verified hai; AppTest is
  Streamlit version me file-uploader simulate nahi kar sakta, isliye
  upload wala rasta headless test me nahi chala — live par Dhruv ke
  phone test se confirm hoga.

## Known limits (imaandari se)

- **Sidebar auto-close best-effort hai.** Streamlit Python se sidebar
  band karne ka official tareeka nahi deta; chhota JS snippet collapse
  button dabane ki koshish karta hai. Agar Streamlit ka andar ka HTML
  badla to ye chup-chaap nahi chalega — lekin ab main-area buttons hain,
  isliye sidebar kholna zaroori hi nahi raha.
- Scroll bhi usi snippet se hota hai; kisi browser me na chale to bhi
  result page par maujood rahega, bas khud scroll karna padega.
- Asli phone look live deploy ke baad hi confirm hoga — preview
  rendered image hai, live screenshot nahi.
- Groq/AI insights is update me test nahi hue (key abhi bhi last step
  hai, secrets blank hain).

## Agla step

Dhruv OK kare to: GitHub push → Streamlit auto-redeploy → live phone
test (sample → Step 2 auto, Auto-Clean, formula chip) → report.
