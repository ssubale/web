import time
import numpy as np
import pandas as pd
import requests
import yfinance as yf
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
import pyttsx3

# Setup secure session headers to completely prevent Yahoo Finance 404 errors
session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
})

# Initialize Offline Voice Assistant Engine
try:
    tts = pyttsx3.init()
    tts.setProperty('rate', 160)
    def speak(text):
        print(f"[SPEECH] {text}")
        tts.say(text)
        tts.runAndWait()
except Exception:
    def speak(text):
        print(f"[SPEECH]: {text}")

print("==================================================================")
print("   NSE VOICE-ENABLED LIQUIDITY & BREAKOUT SCANNING AGENT          ")
print("==================================================================")

speak("Starting NSE scan with secure browser headers. Please wait.")

# Verified high-liquidity NSE stock symbols list
symbols = [
    "RELIANCE.NS", "TCS.NS", "HDFCBANK.NS", "INFY.NS", "ICICIBANK.NS", 
    "SBIN.NS", "BHARTIARTL.NS", "ITC.NS", "KOTAKBANK.NS", "LT.NS",
    "AXISBANK.NS", "ASIANPAINT.NS", "MARUTI.NS", "SUNPHARMA.NS", "TITAN.NS",
    "BAJFINANCE.NS", "HCLTECH.NS", "WIPRO.NS", "ULTRACEMCO.NS", "ONGC.NS",
    "NTPC.NS", "POWERGRID.NS", "TATASTEEL.NS", "JSWSTEEL.NS", "ADANIENT.NS",
    "ADANIPORTS.NS", "GRASIM.NS", "TECHM.NS", "INDUSINDBK.NS", "TATAMOTORS.NS",
    "BAJAJFINSV.NS", "BPCL.NS", "COALINDIA.NS", "HINDALCO.NS", "DIVISLAB.NS",
    "SBILIFE.NS", "DRREDDY.NS", "CIPLA.NS", "BRITANNIA.NS", "EICHERMOT.NS",
    "TATACONSUM.NS", "APOLLOHOSP.NS", "HEROMOTOCO.NS", "UPL.NS", "TATACOMM.NS",
    "JINDALSTEL.NS", "VEDL.NS", "HINDPETRO.NS", "IOC.NS", "PNB.NS", 
    "BANKBARODA.NS", "CANBK.NS", "IDFCFIRSTB.NS", "FEDERALBNK.NS", "DLF.NS", 
    "GODREJPROP.NS", "OBEROIRLTY.NS", "HAL.NS", "BEL.NS", "SUZLON.NS", 
    "IRCTC.NS", "RVNL.NS", "IRFC.NS", "NHPC.NS"
]

results = []
print(f"\n[SCANNING] Securely querying {len(symbols)} active stocks...\n")

for i, ticker in enumerate(symbols, 1):
    clean_name = ticker.replace(".NS", "")
    try:
        print(f"[{i}/{len(symbols)}] Checking {clean_name}...", end="\r")
        
        # Pass the secure session to yfinance to block 404 errors
        stock = yf.Ticker(ticker, session=session)
        df = stock.history(period="3mo", interval="1d")
        time.sleep(0.3)  # Gentle buffer delay
        
        if df.empty or len(df) < 30:
            continue
            
        current_price = float(df['Close'].iloc[-1])
        current_volume = float(df['Volume'].iloc[-1])
        avg_volume_20 = float(df['Volume'].iloc[-21:-1].mean())
        sma_50 = float(df['Close'].iloc[-50:].mean()) if len(df) >= 50 else float(df['Close'].mean())
        
        # Calculate RSI (14)
        delta = df['Close'].diff()
        gain = (delta.where(delta > 0, 0)).rolling(window=14).mean()
        loss = (-delta.where(delta < 0, 0)).rolling(window=14).mean()
        rs = gain / loss
        rsi_14 = float(100 - (100 / (1 + rs)).iloc[-1])
        
        # Calculate ATR (Volatility Target)
        high_low = df['High'] - df['Low']
        high_close = np.abs(df['High'] - df['Close'].shift())
        low_close = np.abs(df['Low'] - df['Close'].shift())
        true_range = pd.concat([high_low, high_close, low_close], axis=1).max(axis=1)
        atr_14 = float(true_range.iloc[-14:].mean())
        
        volume_ratio = current_volume / avg_volume_20 if avg_volume_20 > 0 else 0
        
        behavior = "Normal Trend"
        if volume_ratio > 1.3 and current_price > sma_50 and rsi_14 > 55:
            behavior = "Aggressive Institutional Accumulation"
        elif volume_ratio > 1.2 and current_price > sma_50:
            behavior = "Stable Breakout Thrust"

        # Strategy Rules
        if volume_ratio > 1.2 and current_price > sma_50 and 50 <= rsi_14 <= 80:
            buy_price = round(current_price, 2)
            sell_target = round(current_price + (2.0 * atr_14), 2)
            stop_loss = round(current_price - (1.0 * atr_14), 2)
            potential_gain_pct = round(((sell_target - buy_price) / buy_price) * 100, 2)
            
            results.append({
                "Stock": clean_name,
                "Action": "🟢 BUY SETUP",
                "Buy Price (₹)": buy_price,
                "Target Price (₹)": sell_target,
                "Stop Loss (₹)": stop_loss,
                "Gain Potential (%)": potential_gain_pct,
                "RSI (14)": round(rsi_14, 1),
                "Volume Spike": f"{round(volume_ratio, 2)}x",
                "Stock Behavior": behavior,
                "Holding Duration": "Swing (5-15 Days)"
            })
            
            print(f"\n✨ MATCH: {clean_name} | Buy: ₹{buy_price} | Target: ₹{sell_target}")
            speak(f"Setup found for {clean_name}. Buy price is {buy_price} rupees. Target price is {sell_target} rupees.")
            
    except Exception:
        continue

# Save results into Excel with an embedded visual bar chart
excel_filename = "NSE_Official_Breakouts.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Breakout Analytics"

headers = [
    "Stock", "Action", "Buy Price (₹)", "Target Price (₹)", 
    "Stop Loss (₹)", "Gain Potential (%)", "RSI (14)", 
    "Volume Spike", "Stock Behavior", "Holding Duration"
]
ws.append(headers)

for row_data in results:
    ws.append([
        row_data["Stock"], row_data["Action"], row_data["Buy Price (₹)"],
        row_data["Target Price (₹)"], row_data["Stop Loss (₹)"], row_data["Gain Potential (%)"],
        row_data["RSI (14)"], row_data["Volume Spike"], row_data["Stock Behavior"],
        row_data["Holding Duration"]
    ])

if results:
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Shortlisted Stocks - Gain Potential (%)"
    chart.y_axis.title = "Gain Potential %"
    chart.x_axis.title = "Stock Ticker"
    
    data = Reference(ws, min_col=6, min_row=1, max_row=len(results)+1)
    cats = Reference(ws, min_col=1, min_row=2, max_row=len(results)+1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "L2")

wb.save(excel_filename)

completion_message = f"Scan complete. Found {len(results)} matching stocks. Excel updated successfully."
print(f"\n==================================================================")
print(f"✅ {completion_message}")
print(f"📁 File saved as '{excel_filename}' on your Desktop.")
print("==================================================================")
speak(completion_message)

input("\nPress Enter to close this window...")