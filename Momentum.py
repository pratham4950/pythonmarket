import pandas as pd
import yfinance as yf
import numpy as np
import os
import io

# ─── CONFIG ────────────────────────────────────────────────────────────────────
GITHUB_CSV_URL = (
    "https://raw.githubusercontent.com/pratham4950/pythonmarket/main/ind_nifty500list.csv"
)

def get_download_folder():
    """Return the user's Downloads folder, falling back to Desktop, then home."""
    home = os.path.expanduser("~")
    for candidate in ["Downloads", "Desktop"]:
        path = os.path.join(home, candidate)
        if os.path.isdir(path):
            return path
    return home  # last resort: home directory


def run_momentum_scanner():
    print("Fetching Nifty 500 list from GitHub...")
    try:
        df_symbols = pd.read_csv(GITHUB_CSV_URL)
    except Exception as e:
        print(f"Error: Could not fetch CSV from GitHub.\nReason: {e}")
        return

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

        ticker = f"{symbol}.NS"

        try:
            data = yf.download(ticker, period="6mo", interval="1d", progress=False)

            if data.empty or len(data) < 50:
                continue

            if isinstance(data.columns, pd.MultiIndex):
                data.columns = data.columns.get_level_values(0)

            close = data['Close']
            high = data['High']
            low = data['Low']
            volume = data['Volume']

            current_close = close.iloc[-1]
            if current_close <= 100:
                continue

            prev_highest_high = high.iloc[-21:-1].max()
            is_breakout = current_close > prev_highest_high

            vol_sma_20 = volume.iloc[-20:].mean()
            is_volume_valid = volume.iloc[-1] > (2 * vol_sma_20)

            delta = close.diff()
            gain = (delta.where(delta > 0, 0)).rolling(window=14).mean()
            loss = (-delta.where(delta < 0, 0)).rolling(window=14).mean()
            rs = gain / loss
            rsi = 100 - (100 / (1 + rs))
            current_rsi = rsi.iloc[-1]
            is_rsi_valid = current_rsi > 60

            if is_breakout and is_volume_valid and is_rsi_valid:
                tr1 = high - low
                tr2 = abs(high - close.shift(1))
                tr3 = abs(low - close.shift(1))
                tr = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
                atr_14 = tr.rolling(window=14).mean().iloc[-1]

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

        except Exception:
            continue

    if selected_stocks:
        result_df = pd.DataFrame(selected_stocks)
        print("\n--- SCAN COMPLETE: QUALIFIED MOMENTUM STOCKS ---")
        print(result_df.to_string(index=False))

        timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        filename = f"momentum_buy_signals_{timestamp}.csv"
        save_path = os.path.join(get_download_folder(), filename)

        result_df.to_csv(save_path, index=False)
        print(f"\nResults saved to: {save_path}")
    else:
        print("\nNo stocks matched the criteria today.")


if __name__ == "__main__":
    run_momentum_scanner()