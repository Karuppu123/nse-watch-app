import os
import re
import csv
import io
import time
import logging
from concurrent.futures import ThreadPoolExecutor
import requests
from requests.adapters import HTTPAdapter
import openpyxl
from flask import Flask, render_template, jsonify, request

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = "/tmp/error.log" if os.environ.get("VERCEL") else os.path.join(BASE_DIR, "error.log")

logging.basicConfig(
    filename=LOG_FILE,
    level=logging.ERROR,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)

app = Flask(__name__, template_folder=os.path.join(BASE_DIR, "templates"))

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
})
ADAPTER = HTTPAdapter(pool_connections=30, pool_maxsize=30)
SESSION.mount("https://", ADAPTER)

CACHE = {}
ALL_NSE_CACHE = []
IGNORE_WORDS = {"SYMBOL", "SYMBOLS", "STOCK", "STOCKS", "TICKER", "NAME", "COMPANY", "SR", "NO", "S.NO", "SL"}


def _format_row(sym, price, prev, high, low):
    price = round(float(price), 2)
    prev = round(float(prev or price), 2)
    high = round(float(high or price), 2)
    low = round(float(low or price), 2)
    chg = round(price - prev, 2)
    pct = round((chg / prev) * 100, 2) if prev else 0.0
    hpct = round(((high - prev) / prev) * 100, 2) if prev else 0.0
    lpct = round(((low - prev) / prev) * 100, 2) if prev else 0.0
    return {
        "symbol": sym,
        "price": price,
        "day_high": high,
        "high_pct": hpct,
        "day_low": low,
        "low_pct": lpct,
        "change": chg,
        "pct_change": pct,
    }


def fetch_stock(symbol):
    sym = symbol.replace(".NS", "").strip().upper()
    now = time.time()
    if sym in CACHE and now - CACHE[sym]["t"] < 55:
        return CACHE[sym]["d"]

    # 1. Primary: Yahoo Finance Chart API (fast & reliable on cloud servers)
    try:
        y_url = f"https://yahoo.com{sym}.NS?interval=1d&range=1d"
        r = SESSION.get(y_url, timeout=5)
        if r.status_code == 200:
            meta = r.json()["chart"]["result"][0]["meta"]
            price = meta.get("regularMarketPrice")
            if price:
                prev = meta.get("chartPreviousClose") or meta.get("previousClose") or price
                high = meta.get("regularMarketDayHigh") or price
                low = meta.get("regularMarketDayLow") or price
                data = _format_row(sym, price, prev, high, low)
                CACHE[sym] = {"t": now, "d": data}
                return data
    except Exception as e:
        logging.error(f"{sym} Yahoo failed -> {e}")

    # 2. Fallback: Google Finance
    try:
        g_url = f"https://google.com{sym}:NSE"
        resp = SESSION.get(g_url, timeout=5)
        m_p = re.search(r'data-last-price="([0-9.]+)"', resp.text)
        m_c = re.search(r'Previous close</div><div[^>]*>₹?([0-9,.]+)', resp.text)
        if m_p:
            price = float(m_p.group(1))
            prev = float(m_c.group(1).replace(",", "")) if m_c else price
            m_r = re.search(r'Day range</div><div[^>]*>₹?([0-9,.]+)\s*-\s*₹?([0-9,.]+)', resp.text)
            if m_r:
                low = float(m_r.group(1).replace(",", ""))
                high = float(m_r.group(2).replace(",", ""))
            else:
                low, high = price, price
            data = _format_row(sym, price, prev, high, low)
            CACHE[sym] = {"t": now, "d": data}
            return data
    except Exception as e:
        logging.error(f"{sym} Google failed -> {e}")

    data = {
        "symbol": sym,
        "price": "N/A",
        "day_high": "N/A",
        "high_pct": 0,
        "day_low": "N/A",
        "low_pct": 0,
        "change": 0,
        "pct_change": 0,
    }
    CACHE[sym] = {"t": now, "d": data}
    return data


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/manifest.json")
def manifest():
    return jsonify({
        "name": "NSE Live Watchlist",
        "short_name": "NSE Watch",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#eef2ff",
        "theme_color": "#4f46e5"
    })


@app.route("/api/all-nse", methods=["GET"])
def all_nse():
    global ALL_NSE_CACHE
    if ALL_NSE_CACHE:
        return jsonify({"symbols": ALL_NSE_CACHE})
    try:
        url = "https://nseindia.com"
        resp = SESSION.get(url, timeout=8)
        reader = csv.DictReader(io.StringIO(resp.text))
        syms = [
            row["SYMBOL"].strip().upper()
            for row in reader
            if row.get("SYMBOL") and row.get("SERIES", "").strip() == "EQ"
        ]
        if syms:
            ALL_NSE_CACHE = list(dict.fromkeys(syms))
            return jsonify({"symbols": ALL_NSE_CACHE})
    except Exception as e:
        logging.error(f"All NSE CSV error -> {e}")

    fallback = [
        "RELIANCE","TCS","HDFCBANK","INFY","ICICIBANK","HINDUNILVR","SBIN","BHARTIARTL","ITC","LT",
        "BAJFINANCE","ASIANPAINT","MARUTI","SUNPHARMA","TITAN","TATAMOTORS","NTPC","AXISBANK","ULTRACEMCO","WIPRO",
        "ADANIENT","ADANIPORTS","APOLLOHOSP","BAJAJ-AUTO","BAJAJFINSV","BEL","BPCL","BRITANNIA","CIPLA","COALINDIA",
        "DRREDDY","EICHERMOT","GRASIM","HCLTECH","HDFCLIFE","HEROMOTOCO","HINDALCO","INDUSINDBK","JSWSTEEL","KOTAKBANK",
        "M&M","NESTLEIND","ONGC","POWERGRID","SBILIFE","SHRIRAMFIN","TATACONSUM","TATASTEEL","TECHM","TRENT",
        "ZOMATO","IRCTC","HAL","VBL","DLF","SIEMENS","JIOFIN","PIDILITIND","IOC","DIVISLAB","BAJAJHLDNG",
        "CHOLAFIN","BANKBARODA","PNB","CANBK","UNIONBANK","IDFCFIRSTB","AUBANK","FEDERALBNK","INDHOTEL","TATAPOWER",
        "NHPC","PFC","RECLTD","IRFC","RVNL","MAZDOCK","COCHINSHIP","BHEL","SAIL","NMDC","VEDL","GAIL","PETRONET",
        "IGL","MGL","BOSCHLTD","MOTHERSON","TVSMOTOR","ASHOKLEY","MRF","BALKRISIND","PIIND","UPL","SRF","ATUL",
        "DEEPAKNTR","NAVINFLUOR","POLYCAB","HAVELLS","VOLTAS","BLUESTARCO","CROMPTON","DIXON","KAYNES","SUZLON"
    ]
    return jsonify({"symbols": fallback})


@app.route("/api/prices", methods=["POST"])
def api_prices():
    symbols = request.json.get("symbols", [])[:60]
    with ThreadPoolExecutor(max_workers=20) as ex:
        results = list(ex.map(fetch_stock, symbols))
    return jsonify(results)


@app.route("/api/parse-excel", methods=["POST"])
def parse_excel():
    file = request.files.get("file")
    if not file:
        return jsonify({"symbols": []}), 400
    try:
        wb = openpyxl.load_workbook(file, data_only=True, read_only=True)
        syms = []
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                if not row:
                    continue
                for cell in row:
                    if cell is None:
                        continue
                    s = str(cell).strip().upper().replace(".NS", "").replace(".BO", "")
                    if re.match(r'^[A-Z][A-Z0-9&-]{1,19}$', s) and s not in IGNORE_WORDS:
                        syms.append(s)
                        break
        wb.close()
        return jsonify({"symbols": list(dict.fromkeys(syms))})
    except Exception as e:
        logging.error(f"Excel error -> {e}")
        return jsonify({"symbols": [], "error": str(e)}), 400


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
