# 台股新聞題材工具 — Implementation Plan

Build a local web dashboard with two features:
1. **話題股票對應表** — Google News "台股" topic scraper → match to stock list from Excel
2. **重大消息分類表** — MOPS major announcement scraper categorized into 5 types

---

## Proposed Changes

### Backend (Python + Flask)

#### [NEW] [backend.py](file:///d:/Antigravity專案/新聞to題材/backend.py)

A single Flask server exposing two REST endpoints.

**Stock Database (from Excel)**
- Load `殖利率精簡版20260228.xlsx` using `pandas`  
- Key columns: `股票代號`, `股票名稱`, `2026 經營項目`, `2026 營業焦點`, `2026 產業地位`  
- Build a searchable index: for each stock, combine its name + business description as keywords

**Feature 1 — `/api/topics` (GET)**
- Scrape Google News RSS feed for keyword `台股`:  
  `https://news.google.com/rss/search?q=台股&hl=zh-TW&gl=TW&ceid=TW:zh-Hant`
- Parse top 20 news titles
- For each news title, extract keywords and match against stock name/description
- Return: `[{ title, url, pubDate, matched_stocks: [{code, name, industry}] }]`

**Feature 2 — `/api/mops` (GET)**
- Scrape `https://mopsov.twse.com.tw/mops/web/t05st02` using `requests` + `BeautifulSoup`
- Filter/categorize announcements by keyword present in the subject:
  - `可轉債` — convertible bonds  
  - `法說會` — analyst meetings  
  - `庫藏股` — treasury stock  
  - `股利` — dividends  
  - `財務報告` — financial reports  
- Return: `{ 可轉債: [...], 法說會: [...], 庫藏股: [...], 股利: [...], 財務報告: [...] }`  
  Each item: `{ code, name, date, subject, url }`

> [!IMPORTANT]
> MOPS uses JavaScript/POST forms for data loading. We will use `requests` with the correct POST parameters to the MOPS API endpoint to fetch data directly (bypassing browser rendering).

**Dependencies**: `flask`, `flask-cors`, `pandas`, `openpyxl`, `requests`, `beautifulsoup4`, `feedparser`

---

### Frontend (Single Page HTML/JS)

#### [NEW] [index.html](file:///d:/Antigravity專案/新聞to題材/index.html)

Modern dark-mode single page with:
- Header with logo and current date
- Two large action buttons:
  - 🔍 **話題股票對應表** — fetches `/api/topics`, renders a table of news + matched stocks
  - 📋 **重大消息分類表** — fetches `/api/mops`, renders tab-based tables for each category
- Loading spinners while fetching
- Color-coded badges for industry/category
- Responsive layout (CSS Grid)

---

## Verification Plan

### Automated (via command line)
```powershell
# 1. Install dependencies
pip install flask flask-cors pandas openpyxl requests beautifulsoup4 feedparser

# 2. Start the backend
cd "d:\Antigravity專案\新聞to題材"
python backend.py

# 3. Test endpoints (in a second terminal)
curl http://localhost:5000/api/topics
curl http://localhost:5000/api/mops
```

### Manual Browser Verification
1. Open `http://localhost:5000` in a browser
2. Click **話題股票對應表** → should load a table of today's 台股 news with matched stock codes/names
3. Click **重大消息分類表** → should show 5 tabs with MOPS announcements per category
4. Verify each tab has data rows (or a clear "no data" message)
