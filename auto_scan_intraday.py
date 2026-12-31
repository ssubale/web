from datetime import datetime, time
import time as t_module
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import yfinance as yf

# Top liquid Nifty 50 stocks ideal for intraday trading on NSE
watchlist = [
    "RELIANCE.NS",
    "TCS.NS",
    "INFY.NS",
    "HDFCBANK.NS",
    "ICICIBANK.NS",
    "TATAMOTORS.NS",
    "SBIN.NS",
    "ITC.NS",
    "BHARTIARTL.NS",
    "LT.NS",
    "AXISBANK.NS",
    "KOTAKBANK.NS",
    "BAJFINANCE.NS",
    "SUNPHARMA.NS",
    "MARUTI.NS",
    "TITAN.NS",
    "TATASTEEL.NS",
    "NTPC.NS",
    "WIPRO.NS",
    "HCLTECH.NS",
]


def calculate_indicators(df):
  df["EMA9"] = df["Close"].ewm(span=9, adjust=False).mean()
  df["EMA21"] = df["Close"].ewm(span=21, adjust=False).mean()
  delta = df["Close"].diff()
  gain = delta.where(delta > 0, 0.0).rolling(window=14).mean()
  loss = (-delta.where(delta < 0, 0.0)).rolling(window=14).mean()
  rs = gain / loss
  df["RSI"] = 100 - (100 / (1 + rs))
  high_low = df["High"] - df["Low"]
  high_close = np.abs(df["High"] - df["Close"].shift())
  low_close = np.abs(df["Low"] - df["Close"].shift())
  tr = pd.concat([high_low, high_close, low_close], axis=1).max(axis=1)
  df["ATR"] = tr.rolling(window=14).mean()
  df["Vol_Avg"] = df["Volume"].rolling(window=20).mean()
  df["Vol_Ratio"] = df["Volume"] / df["Vol_Avg"]
  return df


def run_scanner():
  print(
      f"\n--- Running NSE Scan at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
      " ---"
  )
  results = []

  for ticker in watchlist:
    try:
      stock = yf.Ticker(ticker)
      df = stock.history(period="5d", interval="15m")

      if len(df) < 30:
        continue

      df = calculate_indicators(df)
      latest = df.iloc[-1]

      price = float(latest["Close"])
      ema9 = float(latest["EMA9"])
      ema21 = float(latest["EMA21"])
      rsi = float(latest["RSI"])
      atr = float(latest["ATR"])
      vol_ratio = float(latest["Vol_Ratio"])

      if pd.isna(atr) or pd.isna(rsi) or atr <= 0:
        continue

      # BUY SETUP
      if ema9 > ema21 and 55 <= rsi <= 72 and vol_ratio >= 1.2:
        signal = "STRONG BUY" if vol_ratio >= 1.5 else "BUY"
        buy_price = round(price, 2)
        stoploss = round(buy_price - (1.0 * atr), 2)
        target = round(buy_price + (2.0 * atr), 2)

        results.append({
            "Stock": ticker.replace(".NS", ""),
            "Signal": signal,
            "Buy / Entry (₹)": buy_price,
            "Target (₹)": target,
            "Stoploss (₹)": stoploss,
            "Risk:Reward": "1 : 2.0",
            "RSI (14)": round(rsi, 1),
            "Volume Surge": f"{round(vol_ratio, 1)}x",
            "Holding Duration": "Intraday (Exit by 3:15 PM IST)",
        })

      # SHORT SELL SETUP
      elif ema9 < ema21 and 28 <= rsi <= 45 and vol_ratio >= 1.2:
        signal = "STRONG SELL (SHORT)" if vol_ratio >= 1.5 else "SELL (SHORT)"
        entry_price = round(price, 2)
        stoploss = round(entry_price + (1.0 * atr), 2)
        target = round(entry_price - (2.0 * atr), 2)

        results.append({
            "Stock": ticker.replace(".NS", ""),
            "Signal": signal,
            "Buy / Entry (₹)": entry_price,
            "Target (₹)": target,
            "Stoploss (₹)": stoploss,
            "Risk:Reward": "1 : 2.0",
            "RSI (14)": round(rsi, 1),
            "Volume Surge": f"{round(vol_ratio, 1)}x",
            "Holding Duration": "Intraday (Exit by 3:15 PM IST)",
        })

    except Exception:
      continue

  # Export results to Excel with timestamped filenames
  timestamp = datetime.now().strftime("%Y%m%d_%H%M")
  excel_filename = f"NSE_Intraday_Picks_{timestamp}.xlsx"

  if results:
    df_results = pd.DataFrame(results)
    print(df_results.to_string(index=False))

    df_results.to_excel(excel_filename, index=False, sheet_name="Intraday Picks")
    wb = openpyxl.load_workbook(excel_filename)
    ws = wb["Intraday Picks"]

    header_fill = PatternFill(
        start_color="1F3864", end_color="1F3864", fill_type="solid"
    )
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
      cell.fill = header_fill
      cell.font = header_font
      cell.alignment = Alignment(horizontal="center")

    for col in ws.columns:
      max_len = max(len(str(cell.value or "")) for cell in col)
      ws.column_dimensions[col[0].column_letter].width = max_len + 5

    wb.save(excel_filename)
    print(f"[SUCCESS] Excel saved: {excel_filename}")
  else:
    print("No matching setups found in this scan cycle.")


# --- AUTOMATED LOOP FOR MARKET HOURS ---
print("==================================================")
print("  AUTOMATED NSE INTRADAY SCANNER (Every 15 Mins)  ")
print("==================================================")
print(
    "Keep this Command Prompt window open. It will automatically run every"
    " 15 mins."
)
print("To stop the script at any time, simply press Ctrl + C.")

while True:
  now = datetime.now()
  current_day = now.weekday()  # 0=Monday to 4=Friday
  current_time = now.time()

  market_start = time(9, 15)
  market_end = time(15, 30)

  # Check if weekday (Mon-Fri) and within trading hours (9:15 AM - 3:30 PM)
  if current_day < 5 and market_start <= current_time <= market_end:
    run_scanner()
    print(
        "\n[Waiting] Sleeping for 15 minutes until the next candle scan..."
    )
    t_module.sleep(900)  # 900 seconds = 15 minutes
  else:
    print(
        f"[{now.strftime('%A %H:%M')}] Market is closed. Checking again in 5"
        " minutes..."
    )
    t_module.sleep(300)  # 300 seconds = 5 minutes when market is closed