# ============================================================
#  📦 Price Fetcher - Google Colab
#  دریافت قیمت هر دارایی با هر تایم‌فریم و بازه زمانی
# ============================================================
# اول این رو اجرا کن تا کتابخانه نصب بشه:
# !pip install yfinance openpyxl

import yfinance as yf
import pandas as pd
from datetime import datetime, timedelta
from google.colab import files

# ============================================================
# ⚙️  تنظیمات - فقط این بخش رو عوض کن
# ============================================================

ASSET_NAME = "نفت خام WTI"          # اسم دلخواه برای نام فایل و ستون
TICKER     = "CL=F"                  # نماد یاهو فایننس (جدول راهنما پایین)
INTERVAL   = "1d"                    # تایم‌فریم: 1d | 1wk | 1mo
YEARS_BACK = 3                       # چند سال به عقب برگردیم

# ============================================================
# 📋  راهنمای نمادها (Ticker)
# ============================================================
# نفت خام WTI      →  CL=F
# نفت خام برنت     →  BZ=F
# طلا              →  GC=F
# نقره             →  SI=F
# دلار/یورو        →  EURUSD=X
# دلار/پوند        →  GBPUSD=X
# بیت‌کوین         →  BTC-USD
# اتریوم           →  ETH-USD
# S&P 500          →  ^GSPC
# نزدک             →  ^IXIC
# مس               →  HG=F
# پلاتین           →  PL=F
# ============================================================

# ============================================================
# 🚀  کد اصلی - نیازی به تغییر نیست
# ============================================================

end_date   = datetime.today()
start_date = end_date - timedelta(days=365 * YEARS_BACK)

print(f"⏳ در حال دریافت داده‌های {ASSET_NAME} ({TICKER})...")
print(f"   بازه: {start_date.strftime('%Y-%m-%d')} تا {end_date.strftime('%Y-%m-%d')}")
print(f"   تایم‌فریم: {INTERVAL}\n")

# دریافت داده
raw = yf.download(
    TICKER,
    start=start_date.strftime("%Y-%m-%d"),
    end=end_date.strftime("%Y-%m-%d"),
    interval=INTERVAL,
    auto_adjust=True,
    progress=False
)

if raw.empty:
    print("❌ داده‌ای دریافت نشد! نماد را بررسی کنید.")
else:
    # پردازش و فرمت‌بندی
    df = raw[["Close"]].copy()
    df.index = pd.to_datetime(df.index)
    df.index = df.index.tz_localize(None)          # حذف timezone
    df.reset_index(inplace=True)
    df.columns = ["Date", f"Price_{TICKER}"]
    df["Date"] = df["Date"].dt.strftime("%Y-%m-%d")
    df[f"Price_{TICKER}"] = df[f"Price_{TICKER}"].round(2)

    print(f"✅ {len(df)} ردیف دریافت شد\n")
    print(df.head(10))
    print("...")
    print(df.tail(5))

    # ذخیره به اکسل
    filename = f"{ASSET_NAME.replace(' ', '_')}_{INTERVAL}_{YEARS_BACK}Y.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Price Data")

        # استایل ستون‌ها (مثل فایل نمونه)
        workbook  = writer.book
        worksheet = writer.sheets["Price Data"]

        # عرض ستون‌ها
        worksheet.column_dimensions["A"].width = 15
        worksheet.column_dimensions["B"].width = 18

        # هدر bold
        from openpyxl.styles import Font, PatternFill, Alignment
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", fgColor="2E75B6")
        for cell in worksheet[1]:
            cell.font      = header_font
            cell.fill      = header_fill
            cell.alignment = Alignment(horizontal="center")

        # راست‌چین کردن قیمت‌ها
        for row in worksheet.iter_rows(min_row=2):
            row[0].alignment = Alignment(horizontal="center")
            row[1].alignment = Alignment(horizontal="right")

    print(f"\n💾 فایل ذخیره شد: {filename}")

    # دانلود در Colab
    files.download(filename)
    print("📥 دانلود شروع شد!")
