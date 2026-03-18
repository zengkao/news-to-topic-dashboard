# -*- coding: utf-8 -*-
"""
台股新聞題材工具 - Flask Backend
功能1: Google News 台股新聞題材 -> 比對股票
功能2: 公開資訊觀測站重大訊息分類
"""

import logging
import os
import re
from datetime import datetime, timedelta
from typing import Dict, List

import feedparser
import pandas as pd
import requests
from bs4 import BeautifulSoup
from flask import Flask, jsonify, request
from flask_cors import CORS
from requests.exceptions import SSLError
from urllib3.exceptions import InsecureRequestWarning

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)
requests.packages.urllib3.disable_warnings(category=InsecureRequestWarning)

APP_ROOT = os.path.dirname(__file__)
EXCEL_PATH = os.path.join(APP_ROOT, "殖利率精簡版20260228.xlsx")
GOOGLE_NEWS_RSS = "https://news.google.com/rss/search?q={query}&hl=zh-TW&gl=TW&ceid=TW:zh-Hant"
MOPS_PAGE_URL = "https://mopsov.twse.com.tw/mops/web/t05st02"
MOPS_AJAX_URL = "https://mopsov.twse.com.tw/mops/web/ajax_t05st02"
HTTP_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    )
}
MOPS_SSL_FALLBACK_MESSAGE = "Missing Subject Key Identifier"

app = Flask(__name__, static_folder=".", static_url_path="")
CORS(app)

INDUSTRY_KEYWORDS = {
    "半導體": ["半導體", "晶片", "IC", "DRAM", "晶圓", "AI晶片", "CPU", "GPU", "TSMC", "台積", "封測"],
    "AI/伺服器": ["AI", "伺服器", "server", "雲端", "cloud", "資料中心", "ChatGPT", "機器學習", "機器人"],
    "PCB/電路板": ["PCB", "電路板", "基板", "ABF", "載板", "軟板"],
    "電動車": ["電動車", "EV", "電池", "充電", "車用", "車電"],
    "蘋果供應鏈": ["蘋果", "Apple", "iPhone", "AirPods", "MacBook", "Vision Pro"],
    "面板": ["面板", "LCD", "OLED", "顯示器"],
    "金融": ["銀行", "金融", "保險", "券商", "投信", "壽險"],
    "航運": ["航運", "貨櫃", "航空", "海運", "散裝", "船運"],
    "生技醫療": ["生技", "醫療", "藥", "醫材", "健康", "疫苗"],
    "太陽能": ["太陽能", "光電", "綠能", "風電", "儲能"],
    "傳產/原物料": ["鋼鐵", "塑化", "石化", "水泥", "橡膠", "紡織", "原料"],
}

MOPS_CATEGORIES = {
    "可轉債": ["可轉債", "轉換公司債", "CB", "海外可轉債"],
    "法說會": ["法說會", "法人說明會", "投資人說明會", "線上法說會"],
    "庫藏股": ["庫藏股", "買回庫藏股", "庫藏"],
    "股利": ["股利", "盈餘分配", "配息", "配股", "現金股利", "股票股利", "除息", "除權"],
    "財務報告": ["財務報告", "財務報表", "年報", "季報", "半年報", "合併財務", "財報"],
}

SHORT_NAME_CONTEXT = [
    "法說",
    "財報",
    "營收",
    "配息",
    "除息",
    "除權",
    "庫藏股",
    "董事會",
    "股東會",
    "漲停",
    "跌停",
    "概念股",
    "受惠",
    "擴產",
    "增資",
    "EPS",
    "ADR",
    "ETF",
    "AI",
]


def tw_now() -> datetime:
    return datetime.utcnow() + timedelta(hours=8)


def clean_text(value) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).replace("\u3000", " ").replace("\xa0", " ").strip()
    if text.lower() == "nan":
        return ""
    return re.sub(r"\s+", " ", text)


def guess_industry(keywords_str: str) -> str:
    haystack = (keywords_str or "").lower()
    for industry, keywords in INDUSTRY_KEYWORDS.items():
        if any(keyword.lower() in haystack for keyword in keywords):
            return industry
    return "其他"


def request_with_optional_ssl_fallback(method: str, url: str, **kwargs) -> requests.Response:
    try:
        response = requests.request(method, url, **kwargs)
        response.raise_for_status()
        return response
    except SSLError as exc:
        error_text = str(exc)
        if MOPS_SSL_FALLBACK_MESSAGE not in error_text:
            raise

        retry_kwargs = {**kwargs, "verify": False}
        log.warning("SSL verification failed for %s, retrying without certificate verification", url)
        response = requests.request(method, url, **retry_kwargs)
        response.raise_for_status()
        return response


def find_columns(columns, fragments: List[str]) -> List[str]:
    found = []
    for column in columns:
        if any(fragment in column for fragment in fragments):
            found.append(column)
    return found


def load_stock_df() -> pd.DataFrame:
    df = pd.read_excel(EXCEL_PATH)
    df = df.rename(columns=lambda value: clean_text(value))

    if "股票代號" not in df.columns or "股票名稱" not in df.columns:
        raise ValueError("Excel 缺少必要欄位: 股票代號 / 股票名稱")

    info_columns = find_columns(df.columns, ["經營項目", "營業焦點", "產業地位"])
    volume_column = next((column for column in df.columns if "成交量" in column), "")

    df["股票代號"] = df["股票代號"].astype(str).str.extract(r"(\d+)").fillna("").iloc[:, 0].str.zfill(4)
    df["股票名稱"] = df["股票名稱"].map(clean_text)

    if volume_column:
        df["_sort_volume"] = pd.to_numeric(df[volume_column], errors="coerce").fillna(0)
    else:
        df["_sort_volume"] = 0

    def build_keyword_text(row) -> str:
        parts = [row["股票名稱"]]
        for column in info_columns:
            value = clean_text(row.get(column))
            if value:
                parts.append(value)
        return " ".join(parts)

    df["_keyword_text"] = df.apply(build_keyword_text, axis=1)
    df["_industry"] = df["_keyword_text"].map(guess_industry)
    df = df[df["股票代號"].astype(bool) & df["股票名稱"].astype(bool)].copy()
    df = df.sort_values(["_sort_volume", "股票代號"], ascending=[False, True]).reset_index(drop=True)
    log.info("Loaded %s stocks from Excel", len(df))
    return df


try:
    STOCK_DF = load_stock_df()
except Exception as exc:
    log.error("Failed to load Excel: %s", exc)
    STOCK_DF = pd.DataFrame(columns=["股票代號", "股票名稱", "_keyword_text", "_industry", "_sort_volume"])

STOCK_RECORDS = STOCK_DF[
    ["股票代號", "股票名稱", "_keyword_text", "_industry", "_sort_volume"]
].to_dict("records")
STOCK_BY_CODE = {record["股票代號"]: record for record in STOCK_RECORDS}

STOCKS_BY_INDUSTRY: Dict[str, List[dict]] = {}
for stock in STOCK_RECORDS:
    STOCKS_BY_INDUSTRY.setdefault(stock["_industry"], []).append(stock)


def title_contains_name(title: str, name: str) -> bool:
    if not name or name not in title:
        return False

    if len(name) >= 3:
        return True

    escaped = re.escape(name)
    context_pattern = "|".join(re.escape(token) for token in SHORT_NAME_CONTEXT)
    boundary_pattern = (
        rf"(?:^|[「【(（、，,/\\s]){escaped}"
        rf"(?=$|[」】)） 、，,:：]|(?:{context_pattern}))"
    )
    return bool(re.search(boundary_pattern, title))


def build_match_item(stock: dict, score: int, match_type: str) -> dict:
    return {
        "code": stock["股票代號"],
        "name": stock["股票名稱"],
        "industry": stock["_industry"],
        "match_type": match_type,
        "_score": score,
        "_volume": float(stock["_sort_volume"] or 0),
    }


def match_stocks_to_title(title: str, top_n: int = 8) -> List[dict]:
    title = clean_text(title)
    if not title:
        return []

    matches = []
    mentioned_codes = {
        code for code in re.findall(r"(?<!\d)\d{4}(?!\d)", title) if code in STOCK_BY_CODE
    }

    for code in mentioned_codes:
        matches.append(build_match_item(STOCK_BY_CODE[code], 180, "code"))

    for stock in STOCK_RECORDS:
        name = stock["股票名稱"]
        if stock["股票代號"] in mentioned_codes:
            continue
        if title_contains_name(title, name):
            score = 120 if len(name) >= 3 else 95
            matches.append(build_match_item(stock, score, "name"))

    deduped = {}
    for match in matches:
        current = deduped.get(match["code"])
        if not current or match["_score"] > current["_score"]:
            deduped[match["code"]] = match

    if deduped:
        ranked = sorted(
            deduped.values(),
            key=lambda item: (-item["_score"], -item["_volume"], item["code"]),
        )
        return [
            {key: value for key, value in item.items() if not key.startswith("_")}
            for item in ranked[:top_n]
        ]

    title_lower = title.lower()
    for industry, keywords in INDUSTRY_KEYWORDS.items():
        if any(keyword.lower() in title_lower for keyword in keywords):
            return [
                {
                    "code": stock["股票代號"],
                    "name": stock["股票名稱"],
                    "industry": industry,
                    "match_type": "industry",
                }
                for stock in STOCKS_BY_INDUSTRY.get(industry, [])[:top_n]
            ]
    return []


def fetch_google_news(query: str = "台股", limit: int = 20) -> List[dict]:
    url = GOOGLE_NEWS_RSS.format(query=requests.utils.quote(query))
    try:
        response = requests.get(url, headers=HTTP_HEADERS, timeout=15)
        response.raise_for_status()
        feed = feedparser.parse(response.content)
    except Exception as exc:
        log.error("Google News fetch failed: %s", exc)
        return []

    news_items = []
    for entry in feed.entries[:limit]:
        source = entry.get("source", {})
        news_items.append(
            {
                "title": clean_text(entry.get("title")),
                "url": entry.get("link", ""),
                "pubDate": clean_text(entry.get("published")),
                "source": source.get("title", "") if hasattr(source, "get") else "",
            }
        )
    return news_items


def normalize_query_date(date_str: str) -> str:
    if not date_str:
        return tw_now().strftime("%Y%m%d")

    compact = re.sub(r"\D", "", date_str)
    if len(compact) != 8:
        raise ValueError("日期格式需為 YYYYMMDD 或 YYYY-MM-DD")

    datetime.strptime(compact, "%Y%m%d")
    return compact


def extract_hidden_detail(row) -> str:
    form = row.find("form")
    if not form:
        return ""

    hidden_values = []
    for field in form.select("input[type='hidden']"):
        name = field.get("name", "")
        if re.fullmatch(r"h\d+", name):
            hidden_values.append(clean_text(field.get("value", "")))

    return hidden_values[-1] if hidden_values else ""


def fetch_mops_announcements(date_str: str = "") -> List[dict]:
    query_date = normalize_query_date(date_str)
    dt = datetime.strptime(query_date, "%Y%m%d")
    payload = {
        "step": "1",
        "step00": "0",
        "firstin": "ture",
        "off": "1",
        "TYPEK": "all",
        "year": str(dt.year - 1911),
        "month": str(dt.month),
        "day": str(dt.day),
    }
    headers = {
        **HTTP_HEADERS,
        "Referer": MOPS_PAGE_URL,
        "Content-Type": "application/x-www-form-urlencoded",
    }

    try:
        response = request_with_optional_ssl_fallback(
            "post",
            MOPS_AJAX_URL,
            data=payload,
            headers=headers,
            timeout=20,
        )
        response.encoding = "utf-8"
    except Exception as exc:
        log.error("MOPS fetch failed: %s", exc)
        return []

    soup = BeautifulSoup(response.text, "html.parser")
    rows = soup.find_all("tr")
    announcements = []

    for row in rows:
        cells = row.find_all("td")
        if len(cells) < 5:
            continue

        texts = [clean_text(cell.get_text(" ", strip=True)) for cell in cells]
        if texts[:5] == ["發言日期", "發言時間", "公司代號", "公司名稱", "主旨"]:
            continue
        if not texts[2].isdigit():
            continue

        form = row.find("form")
        form_name = form.get("name", "") if form else ""
        market = form_name.split("_", 1)[0] if "_" in form_name else ""
        detail = extract_hidden_detail(row)

        announcements.append(
            {
                "date": texts[0],
                "time": texts[1],
                "code": texts[2],
                "name": texts[3],
                "subject": texts[4],
                "detail": detail,
                "market": market or "all",
                "url": MOPS_PAGE_URL,
            }
        )

    return announcements


def categorize_announcement(subject: str) -> List[str]:
    categories = []
    for category, keywords in MOPS_CATEGORIES.items():
        if any(keyword in subject for keyword in keywords):
            categories.append(category)
    return categories


@app.route("/api/topics")
def api_topics():
    query = clean_text(request.args.get("q", "台股")) or "台股"
    try:
        limit = max(1, min(int(request.args.get("limit", 20)), 50))
    except ValueError:
        limit = 20

    news_items = fetch_google_news(query=query, limit=limit)
    results = [{**item, "matched_stocks": match_stocks_to_title(item["title"])} for item in news_items]
    return jsonify({"status": "ok", "query": query, "count": len(results), "data": results})


@app.route("/api/mops")
def api_mops():
    try:
        date_str = normalize_query_date(request.args.get("date", ""))
    except ValueError as exc:
        return jsonify({"status": "error", "message": str(exc)}), 400

    announcements = fetch_mops_announcements(date_str)
    categorized = {category: [] for category in MOPS_CATEGORIES}
    categorized["其他"] = []

    for item in announcements:
        matched_categories = categorize_announcement(item["subject"])
        if matched_categories:
            for category in matched_categories:
                categorized[category].append(item)
        else:
            categorized["其他"].append(item)

    counts = {category: len(items) for category, items in categorized.items()}
    return jsonify(
        {
            "status": "ok",
            "date": date_str,
            "total": len(announcements),
            "counts": counts,
            "data": categorized,
        }
    )


@app.route("/api/stocks")
def api_stocks():
    stocks = [
        {"code": stock["股票代號"], "name": stock["股票名稱"], "industry": stock["_industry"]}
        for stock in STOCK_RECORDS
    ]
    return jsonify({"status": "ok", "count": len(stocks), "data": stocks})


@app.route("/")
def index():
    return app.send_static_file("index.html")


if __name__ == "__main__":
    log.info("Starting 台股新聞題材工具 on http://localhost:5000")
    app.run(host="0.0.0.0", port=5000, debug=False)
