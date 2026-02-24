# ╔══════════════════════════════════════════════════════════════╗
# ║       📊 Price Fetcher v5.0 - Google Colab (Final Fix)      ║
# ╚══════════════════════════════════════════════════════════════╝
#
# ▶ قدم اول - حتماً این دو خط رو اول اجرا کن:
#   !pip install -U bonbast
#   !pip install yfinance openpyxl
#
# ════════════════════════════════════════════════════════════
# ⚙️  تنظیمات
# ════════════════════════════════════════════════════════════

SOURCE     = "iran"    # "iran" یا "global"
ASSET      = "usd"     # کلید از جدول پایین
INTERVAL   = "1d"      # فقط global: "1d" | "1wk" | "1mo"
YEARS_BACK = 3

# ════════════════════════════════════════════════════════════
# 📋  جدول کامل دارایی‌ها
# ════════════════════════════════════════════════════════════
#
# ┌──────────────── بازار ایران (SOURCE = "iran") ─────────────────┐
# │  "usd"  دلار    "eur"  یورو     "gbp"  پوند    "cad"  CAD    │
# │  "aud"  AUD     "chf"  CHF      "sek"  SEK     "nok"  NOK    │
# │  "rub"  روبل    "thb"  THB      "sgd"  SGD     "hkd"  HKD    │
# │  "azn"  منات    "amd"  درام     "dkk"  DKK     "aed"  درهم  │
# │  "jpy"  ین      "try"  لیر      "cny"  یوان    "sar"  ریال  │
# │  "inr"  روپیه   "myr"  MYR      "afn"  افغانی  "kwd"  دینار │
# │  "iqd"  دینار   "bhd"  BHD      "omr"  OMR     "qar"  QAR   │
# │                                                               │
# │  طلا و سکه:                                                  │
# │  "gold_18"      طلای ۱۸ عیار (هر گرم) به تومان              │
# │  "gold_24"      طلای ۲۴ عیار / آبشده به تومان               │
# │  "gold_ounce"   انس جهانی طلا به تومان                      │
# │  "sekke_emami"  سکه امامی                                    │
# │  "sekke_bahar"  سکه بهار آزادی                               │
# │  "nim_sekke"    نیم سکه                                      │
# │  "rob_sekke"    ربع سکه                                      │
# └────────────────────────────────────────────────────────────────┘
#
# ┌──────────────── بازارهای جهانی (SOURCE = "global") ────────────┐
# │  "GC=F"     طلا (دلار)        "CL=F"    نفت WTI              │
# │  "BZ=F"     نفت برنت          "SI=F"    نقره                 │
# │  "NG=F"     گاز طبیعی         "HG=F"    مس                   │
# │  "BTC-USD"  بیت‌کوین           "ETH-USD" اتریوم               │
# │  "EURUSD=X" یورو/دلار          "GBPUSD=X" پوند/دلار          │
# │  "USDJPY=X" دلار/ین           "USDTRY=X" دلار/لیر           │
# │  "^GSPC"    S&P 500           "^IXIC"   نزدک                 │
# └────────────────────────────────────────────────────────────────┘


# ════════════════════════════════════════════════════════════
# 🚀  کد اصلی - نیازی به تغییر نیست
# ════════════════════════════════════════════════════════════
import subprocess, json, sys
import pandas as pd
from datetime import datetime, timedelta
from google.colab import files

end_date   = datetime.today() - timedelta(days=1)
start_date = end_date - timedelta(days=365 * YEARS_BACK)
s_str = start_date.strftime("%Y-%m-%d")
e_str = end_date.strftime("%Y-%m-%d")

print(f"\n{'='*57}")
print(f"  دارایی: {ASSET}  |  منبع: {SOURCE}  |  بازه: {YEARS_BACK} سال")
print(f"  از: {s_str}  تا: {e_str}")
print(f"{'='*57}\n")


# ─── نگاشت کلید → فیلد JSON ─────────────────────────────────
CURRENCIES = {
    "usd","eur","gbp","cad","aud","chf","sek","nok","rub","thb",
    "sgd","hkd","azn","amd","dkk","aed","jpy","try","cny","sar",
    "inr","myr","afn","kwd","iqd","bhd","omr","qar"
}
GOLD_FIELDS = {
    "gold_18":     "gold",
    "gold_24":     "mithqal",
    "gold_ounce":  "ounce",
    "sekke_emami": "emami",
    "sekke_bahar": "azadi",
    "nim_sekke":   "nim",
    "rob_sekke":   "rob",
}

def extract_value(data: dict, asset_key: str):
    """مقدار قیمت رو از JSON خروجی bonbast استخراج کن"""
    if asset_key in CURRENCIES:
        curr = data.get(asset_key, {})
        if isinstance(curr, dict):
            return curr.get("sell") or curr.get("buy")
        return curr
    elif asset_key in GOLD_FIELDS:
        field = GOLD_FIELDS[asset_key]
        val = data.get(field)
        if val is None:
            # گاهی داخل "gold" یا "coin" nested هست
            for section in ["gold", "coin", "coins"]:
                if section in data and isinstance(data[section], dict):
                    val = data[section].get(field)
                    if val is not None:
                        break
        return val
    return None


# ─── تابع دریافت داده ایران ──────────────────────────────────
def fetch_iran(asset_key, s, e):
    if asset_key not in CURRENCIES and asset_key not in GOLD_FIELDS:
        print(f"❌ کلید '{asset_key}' شناخته نشد.")
        return None

    # ── روش ۱: range (نسخه جدید bonbast) ──────────────────
    print("⏳ تلاش با --start-date / --end-date (نیاز به نسخه جدید)...")
    cmd = [sys.executable, "-m", "bonbast", "history",
           "--start-date", s, "--end-date", e, "--json"]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=600)

    if r.returncode == 0 and r.stdout.strip():
        print("✅ range mode موفق!")
        return parse_history_json(r.stdout, asset_key)

    # ── روش ۲: روز به روز (همه نسخه‌ها) ───────────────────
    print(f"   ↳ range کار نکرد، تلاش روز‌به‌روز...\n")
    return fetch_day_by_day(asset_key, s, e)


def parse_history_json(raw, asset_key):
    """پارس خروجی JSON برای هر دو حالت (آرایه یا خط‌های جداگانه)"""
    rows = []
    # ممکنه آرایه باشه یا هر خط یه JSON جداگانه
    try:
        items = json.loads(raw)
        if isinstance(items, dict):
            items = [items]
    except:
        items = []
        for line in raw.strip().split("\n"):
            try:
                items.append(json.loads(line.strip()))
            except:
                pass

    for item in items:
        date_str = item.get("date") or item.get("Date") or item.get("time")
        val = extract_value(item, asset_key)
        if date_str and val is not None:
            try:
                rows.append({
                    "Date":  str(date_str)[:10],
                    "Price": float(str(val).replace(",", "").replace(" ", ""))
                })
            except:
                pass
    return pd.DataFrame(rows) if rows else None


def fetch_day_by_day(asset_key, s, e):
    """دریافت روز‌به‌روز — syntax صحیح: history --date DATE --json"""
    start = datetime.strptime(s, "%Y-%m-%d")
    end   = datetime.strptime(e, "%Y-%m-%d")
    total = (end - start).days + 1
    rows  = []
    cur   = start
    done  = 0

    while cur <= end:
        d_str = cur.strftime("%Y-%m-%d")

        # ✅ سینتکس درست: بدون آرگومان اضافه
        cmd = [sys.executable, "-m", "bonbast", "history",
               "--date", d_str, "--json"]

        try:
            r = subprocess.run(cmd, capture_output=True, text=True, timeout=20)
            if r.returncode == 0 and r.stdout.strip():
                item = json.loads(r.stdout.strip())
                val  = extract_value(item, asset_key)
                if val is not None:
                    rows.append({
                        "Date":  d_str,
                        "Price": float(str(val).replace(",", "").replace(" ", ""))
                    })
        except Exception:
            pass  # روزهای تعطیل یا بدون داده، رد می‌شیم

        done += 1
        cur  += timedelta(days=1)
        if done % 100 == 0:
            pct = int(done / total * 100)
            count = len(rows)
            print(f"   {pct}%  ({done}/{total} روز | {count} ردیف ذخیره شد)")

    return pd.DataFrame(rows) if rows else None


# ─── تابع دریافت جهانی ───────────────────────────────────────
def fetch_global(ticker, interval, start, end):
    import yfinance as yf
    print(f"⏳ دریافت از Yahoo Finance ({ticker})...")
    raw = yf.download(ticker, start=s_str, end=e_str,
                      interval=interval, auto_adjust=True, progress=False)
    if raw.empty:
        return None
    df = raw[["Close"]].copy()
    df.index = pd.to_datetime(df.index).tz_localize(None)
    df.reset_index(inplace=True)
    df.columns = ["Date", "Price"]
    df["Date"]  = df["Date"].dt.strftime("%Y-%m-%d")
    df["Price"] = df["Price"].round(4)
    return df


# ─── اجرا ────────────────────────────────────────────────────
df = None
if   SOURCE == "iran":   df = fetch_iran(ASSET, s_str, e_str)
elif SOURCE == "global": df = fetch_global(ASSET, INTERVAL, start_date, end_date)
else: print("❌ SOURCE باید 'iran' یا 'global' باشد")


# ─── ذخیره اکسل ──────────────────────────────────────────────
if df is not None and not df.empty:
    df = df.drop_duplicates("Date").sort_values("Date").reset_index(drop=True)
    print(f"\n✅ {len(df)} ردیف دریافت شد\n")
    print(df.head(5).to_string(index=False))
    print("   ...")
    print(df.tail(3).to_string(index=False))

    suffix   = f"_{INTERVAL}" if SOURCE == "global" else "_daily"
    filename = f"{ASSET}{suffix}_{YEARS_BACK}Y.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Price Data")
        ws = writer.sheets["Price Data"]
        from openpyxl.styles import Font, PatternFill, Alignment
        hf = Font(bold=True, color="FFFFFF", size=11)
        hb = PatternFill("solid", fgColor="2E75B6")
        for cell in ws[1]:
            cell.font = hf; cell.fill = hb
            cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 15
        ws.column_dimensions["B"].width = 20
        for row in ws.iter_rows(min_row=2):
            row[0].alignment = Alignment(horizontal="center")
            row[1].alignment = Alignment(horizontal="right")
            row[1].number_format = '#,##0'

    print(f"\n💾 {filename}")
    files.download(filename)
    print("📥 دانلود شروع شد!")

else:
    print("\n❌ داده‌ای دریافت نشد.")
    print("\n🔍 بررسی نسخه bonbast و ساختار JSON یک روز نمونه:")
    import subprocess, sys
    r = subprocess.run([sys.executable, "-m", "bonbast", "history",
                        "--date", "2024-01-15", "--json", "--pretty"],
                       capture_output=True, text=True)
    print("stdout:", r.stdout[:1000])
    print("stderr:", r.stderr[:300])
