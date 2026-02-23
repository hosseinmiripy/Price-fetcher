# ╔══════════════════════════════════════════════════════════════╗
# ║       📊 Price Fetcher v2.0 - Google Colab                  ║
# ║  بازارهای جهانی (yfinance) + بازار ایران (bonbast)          ║
# ╚══════════════════════════════════════════════════════════════╝
#
# ▶ قدم اول: این سلول رو در Colab اجرا کن:
#   !pip install yfinance bonbast openpyxl
#
# ▶ بعد تنظیمات زیر رو عوض کن و کد رو اجرا کن
# ============================================================


# ════════════════════════════════════════════════════════════
# ⚙️  تنظیمات اصلی - فقط همین بخش رو تغییر بده
# ════════════════════════════════════════════════════════════

# ── منبع داده ──────────────────────────────────────────────
#  "global"  →  بازارهای جهانی (yfinance)
#  "iran"    →  بازار ایران به تومان (bonbast)
SOURCE = "iran"

# ── دارایی ─────────────────────────────────────────────────
# برای SOURCE = "global"  →  یکی از نمادهای جدول پایین
# برای SOURCE = "iran"    →  یکی از کلیدهای جدول پایین
ASSET = "usd"

# ── تایم‌فریم (فقط برای global) ────────────────────────────
# "1d" = روزانه | "1wk" = هفتگی | "1mo" = ماهانه
INTERVAL = "1d"

# ── بازه زمانی ─────────────────────────────────────────────
YEARS_BACK = 3       # چند سال به عقب (برای بازار ایران: از ۲۰۱۲ قابل دسترسه)

# ════════════════════════════════════════════════════════════


# ────────────────────────────────────────────────────────────
#  📋  راهنمای کامل داریی‌ها
# ────────────────────────────────────────────────────────────
#
#  ┌─────────────────── بازار ایران (iran) ─────────────────┐
#  │  کلید (ASSET)      توضیح                               │
#  │  ─────────────     ──────────────────────────────────  │
#  │  "usd"             دلار آمریکا به تومان                │
#  │  "eur"             یورو به تومان                       │
#  │  "gbp"             پوند انگلیس به تومان                │
#  │  "chf"             فرانک سوئیس به تومان                │
#  │  "cad"             دلار کانادا به تومان                │
#  │  "aud"             دلار استرالیا به تومان              │
#  │  "sek"             کرون سوئد به تومان                  │
#  │  "nok"             کرون نروژ به تومان                  │
#  │  "rub"             روبل روسیه به تومان                 │
#  │  "thb"             بات تایلند به تومان                 │
#  │  "sgd"             دلار سنگاپور به تومان               │
#  │  "hkd"             دلار هنگ‌کنگ به تومان               │
#  │  "azn"             منات آذربایجان به تومان             │
#  │  "amd"             درام ارمنستان به تومان              │
#  │  "dkk"             کرون دانمارک به تومان               │
#  │  "aed"             درهم امارات به تومان                │
#  │  "jpy"             ین ژاپن به تومان                   │
#  │  "try"             لیر ترکیه به تومان                  │
#  │  "cny"             یوان چین به تومان                   │
#  │  "sar"             ریال عربستان به تومان               │
#  │  "inr"             روپیه هند به تومان                  │
#  │  "myr"             رینگیت مالزی به تومان               │
#  │  "afn"             افغانی به تومان                     │
#  │  "kwd"             دینار کویت به تومان                 │
#  │  "iqd"             دینار عراق به تومان                 │
#  │  "bhd"             دینار بحرین به تومان                │
#  │  "omr"             ریال عمان به تومان                  │
#  │  "qar"             ریال قطر به تومان                   │
#  │  "gold_18"         طلای ۱۸ عیار (هر گرم) به تومان     │
#  │  "gold_24"         طلای ۲۴ عیار / آبشده به تومان      │
#  │  "gold_ounce"      انس جهانی طلا به تومان              │
#  │  "sekke_emami"     سکه امامی به تومان                  │
#  │  "sekke_bahar"     سکه بهار آزادی به تومان             │
#  │  "nim_sekke"       نیم سکه به تومان                    │
#  │  "rob_sekke"       ربع سکه به تومان                    │
#  └────────────────────────────────────────────────────────┘
#
#  ┌──────────────── بازارهای جهانی (global) ───────────────┐
#  │  کلید (ASSET)      توضیح                               │
#  │  ─────────────     ──────────────────────────────────  │
#  │  "GC=F"            طلا (اونس جهانی، دلار)             │
#  │  "SI=F"            نقره (دلار)                         │
#  │  "PL=F"            پلاتین (دلار)                       │
#  │  "PA=F"            پالادیوم (دلار)                     │
#  │  "CL=F"            نفت خام WTI (دلار)                 │
#  │  "BZ=F"            نفت خام برنت (دلار)                │
#  │  "NG=F"            گاز طبیعی (دلار)                   │
#  │  "HG=F"            مس (دلار)                           │
#  │  "ZW=F"            گندم (دلار)                         │
#  │  "ZC=F"            ذرت (دلار)                          │
#  │  "BTC-USD"         بیت‌کوین (دلار)                    │
#  │  "ETH-USD"         اتریوم (دلار)                       │
#  │  "BNB-USD"         بایننس کوین (دلار)                 │
#  │  "XRP-USD"         ریپل (دلار)                         │
#  │  "EURUSD=X"        یورو / دلار                         │
#  │  "GBPUSD=X"        پوند / دلار                         │
#  │  "USDJPY=X"        دلار / ین ژاپن                     │
#  │  "USDTRY=X"        دلار / لیر ترکیه                   │
#  │  "USDCNY=X"        دلار / یوان چین                    │
#  │  "^GSPC"           شاخص S&P 500                        │
#  │  "^IXIC"           شاخص نزدک                          │
#  │  "^DJI"            شاخص داو جونز                       │
#  │  "AAPL"            سهام اپل                            │
#  │  "MSFT"            سهام مایکروسافت                     │
#  │  "TSLA"            سهام تسلا                           │
#  └────────────────────────────────────────────────────────┘


# ════════════════════════════════════════════════════════════
# 🚀  کد اصلی - نیازی به تغییر نیست
# ════════════════════════════════════════════════════════════

import pandas as pd
from datetime import datetime, timedelta
from google.colab import files

end_date   = datetime.today()
start_date = end_date - timedelta(days=365 * YEARS_BACK)


# ─── تابع برای بازارهای جهانی ────────────────────────────
def fetch_global(ticker, interval, start, end):
    import yfinance as yf
    raw = yf.download(
        ticker,
        start=start.strftime("%Y-%m-%d"),
        end=end.strftime("%Y-%m-%d"),
        interval=interval,
        auto_adjust=True,
        progress=False
    )
    if raw.empty:
        return None
    df = raw[["Close"]].copy()
    df.index = pd.to_datetime(df.index)
    df.index = df.index.tz_localize(None)
    df.reset_index(inplace=True)
    df.columns = ["Date", "Price"]
    df["Date"] = df["Date"].dt.strftime("%Y-%m-%d")
    df["Price"] = df["Price"].round(4)
    return df


# ─── تابع برای بازار ایران (bonbast) ────────────────────
IRAN_FIELD_MAP = {
    "usd":          ("usd",   "sell"),
    "eur":          ("eur",   "sell"),
    "gbp":          ("gbp",   "sell"),
    "chf":          ("chf",   "sell"),
    "cad":          ("cad",   "sell"),
    "aud":          ("aud",   "sell"),
    "sek":          ("sek",   "sell"),
    "nok":          ("nok",   "sell"),
    "rub":          ("rub",   "sell"),
    "thb":          ("thb",   "sell"),
    "sgd":          ("sgd",   "sell"),
    "hkd":          ("hkd",   "sell"),
    "azn":          ("azn",   "sell"),
    "amd":          ("amd",   "sell"),
    "dkk":          ("dkk",   "sell"),
    "aed":          ("aed",   "sell"),
    "jpy":          ("jpy",   "sell"),
    "try":          ("try",   "sell"),
    "cny":          ("cny",   "sell"),
    "sar":          ("sar",   "sell"),
    "inr":          ("inr",   "sell"),
    "myr":          ("myr",   "sell"),
    "afn":          ("afn",   "sell"),
    "kwd":          ("kwd",   "sell"),
    "iqd":          ("iqd",   "sell"),
    "bhd":          ("bhd",   "sell"),
    "omr":          ("omr",   "sell"),
    "qar":          ("qar",   "sell"),
    "gold_18":      ("gold",   None),
    "gold_24":      ("mithqal", None),
    "gold_ounce":   ("ounce",  None),
    "sekke_emami":  ("emami",  None),
    "sekke_bahar":  ("azadi",  None),
    "nim_sekke":    ("nim",    None),
    "rob_sekke":    ("rob",    None),
}

def fetch_iran(asset_key, start, end):
    from bonbast import Client
    client = Client()

    field, sub = IRAN_FIELD_MAP[asset_key]
    records = []
    current = start

    print("⏳ در حال دریافت داده‌ها روز به روز...")
    total_days = (end - start).days
    done = 0

    while current < end:
        try:
            data = client.price(current.strftime("%Y-%m-%d"))
            price = None

            if sub:  # ارز → sell price
                if hasattr(data, field):
                    currency = getattr(data, field)
                    price = getattr(currency, sub, None)
            else:    # طلا / سکه → مقدار مستقیم
                if hasattr(data, field):
                    price = getattr(data, field)

            if price is not None:
                records.append({"Date": current.strftime("%Y-%m-%d"), "Price": float(price)})
        except Exception:
            pass  # اگر روز خاصی داده نداشت، رد می‌شیم

        current += timedelta(days=1)
        done += 1
        if done % 90 == 0:
            pct = int(done / total_days * 100)
            print(f"   {pct}% ({done}/{total_days} روز)")

    return pd.DataFrame(records) if records else None


# ─── اجرای اصلی ─────────────────────────────────────────
print(f"\n{'='*55}")
print(f"  دارایی: {ASSET}  |  منبع: {SOURCE}  |  بازه: {YEARS_BACK} سال")
print(f"  از: {start_date.strftime('%Y-%m-%d')}  تا: {end_date.strftime('%Y-%m-%d')}")
print(f"{'='*55}\n")

df = None

if SOURCE == "global":
    df = fetch_global(ASSET, INTERVAL, start_date, end_date)
elif SOURCE == "iran":
    if ASSET not in IRAN_FIELD_MAP:
        print(f"❌ کلید '{ASSET}' در جدول ایران یافت نشد!")
        print(f"   کلیدهای معتبر: {list(IRAN_FIELD_MAP.keys())}")
    else:
        df = fetch_iran(ASSET, start_date, end_date)
else:
    print("❌ SOURCE باید 'global' یا 'iran' باشد")


# ─── ذخیره اکسل ─────────────────────────────────────────
if df is not None and not df.empty:
    print(f"\n✅ {len(df)} ردیف دریافت شد")
    print(df.head(5))
    print("...")
    print(df.tail(3))

    # نام فایل
    interval_label = f"_{INTERVAL}" if SOURCE == "global" else "_daily"
    filename = f"{ASSET}{interval_label}_{YEARS_BACK}Y.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Price Data")

        wb  = writer.book
        ws  = writer.sheets["Price Data"]

        from openpyxl.styles import Font, PatternFill, Alignment, numbers

        # ستون‌ها
        ws.column_dimensions["A"].width = 15
        ws.column_dimensions["B"].width = 20

        # هدر
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill("solid", fgColor="2E75B6")
        for cell in ws[1]:
            cell.font      = header_font
            cell.fill      = header_fill
            cell.alignment = Alignment(horizontal="center")

        # داده‌ها
        for row in ws.iter_rows(min_row=2):
            row[0].alignment = Alignment(horizontal="center")
            row[1].alignment = Alignment(horizontal="right")
            row[1].number_format = '#,##0.####'

    print(f"\n💾 فایل ذخیره شد: {filename}")
    files.download(filename)
    print("📥 دانلود شروع شد!")
else:
    print("\n❌ داده‌ای دریافت نشد. تنظیمات را بررسی کنید.")
