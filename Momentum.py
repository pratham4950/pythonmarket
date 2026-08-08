import pandas as pd
import yfinance as yf
import numpy as np


def run_momentum_scanner(csv_filename):
    print("Reading Nifty 500 list...")
    try:
        df_symbols = pd.read_csv(csv_filename)
    except FileNotFoundError:
        print(f"Error: Could not find {csv_filename}. Make sure it's in the same folder.")
        return

    # Ensure column names match your CSV structure
    required_cols = ['Company Name', 'Industry', 'Symbol', 'Series', 'ISIN Code']
    for col in required_cols:
        if col not in df_symbols.columns:
            print(f"Missing required column in CSV: {col}")
            return

    selected_stocks = []

    print(f"Scanning {len(df_symbols)} stocks for momentum setup...")

    for index, row in df_symbols.iterrows():
        symbol = str(row['Symbol']).strip()
        company = row['Company Name']
        industry = row['Industry']

        # Format ticker for Yahoo Finance (NSE stocks append '.NS')
        ticker = f"{symbol}.NS"

        try:
            # Fetch historical daily data (enough for 20-day high, 20-day volume SMA, and RSI 14 + ATR 14)
            data = yf.download(ticker, period="6mo", interval="1d", progress=False)

            if data.empty or len(data) < 50:
                continue

            # Flatten multi-index columns if returned by yfinance version changes
            if isinstance(data.columns, pd.MultiIndex):
                data.columns = data.columns.get_level_values(0)

            close = data['Close']
            high = data['High']
            low = data['Low']
            volume = data['Volume']

            # --- 1. CORE CALCULATIONS ---
            # Price > 100
            current_close = close.iloc[-1]
            if current_close <= 100:
                continue

            # 20-Day Breakout (Close > Highest High of previous 20 bars, excluding current bar)
            prev_highest_high = high.iloc[-21:-1].max()
            is_breakout = current_close > prev_highest_high

            # Volume > 2 * 20-day SMA of Volume
            vol_sma_20 = volume.iloc[-20:].mean()
            is_volume_valid = volume.iloc[-1] > (2 * vol_sma_20)

            # Daily RSI (14) > 60
            delta = close.diff()
            gain = (delta.where(delta > 0, 0)).rolling(window=14).mean()
            loss = (-delta.where(delta < 0, 0)).rolling(window=14).mean()
            rs = gain / loss
            rsi = 100 - (100 / (1 + rs))
            current_rsi = rsi.iloc[-1]
            is_rsi_valid = current_rsi > 60

            # --- MASTER CONDITION CHECK ---
            if is_breakout and is_volume_valid and is_rsi_valid:
                # Calculate ATR (14)
                tr1 = high - low
                tr2 = abs(high - close.shift(1))
                tr3 = abs(low - close.shift(1))
                tr = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
                atr_14 = tr.rolling(window=14).mean().iloc[-1]

                # Risk Management Calculations (ATR Multiplier 1.8, RR Ratio 2.0)
                buying_price = current_close
                stop_loss = buying_price - (atr_14 * 1.8)
                target = buying_price + ((buying_price - stop_loss) * 2.0)

                selected_stocks.append({
                    'Symbol': symbol,
                    'Company Name': company,
                    'Industry': industry,
                    'Buying Price': round(buying_price, 2),
                    'Stop Loss (SL)': round(stop_loss, 2),
                    'Target (TP)': round(target, 2),
                    'Daily RSI': round(current_rsi, 2)
                })
                print(f"[MATCH FOUND] {symbol} - Price: {round(buying_price, 2)}")

        except Exception as e:
            # Skip errors for delisted or bad ticker lookups
            continue

    # Output Results
    if selected_stocks:
        result_df = pd.DataFrame(selected_stocks)
        print("\n--- SCAN COMPLETE: QUALIFIED MOMENTUM STOCKS ---")
        print(result_df.to_string(index=False))
        #result_df.to_csv("momentum_buy_signals.csv", index=False)
        result_df.to_csv(f"momentum_buy_signals_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.csv", index=False)
        #print("\nResults successfully saved to 'momentum_buy_signals.csv'")
        print(
            f"\nResults successfully saved to 'momentum_buy_signals_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.csv'")
    else:
        print("\nNo stocks matched the criteria today.")


if __name__ == "__main__":
    run_momentum_scanner("ind_nifty500list.csv")