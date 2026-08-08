"""
Relative Strength Multi-Period Scanner  (21 / 63 / 123)
========================================================
Replicates the Pine Script "RS Multi" indicator logic in Python.

Formula (same as Pine):
    RS(n) = (stock / stock[n]) / (index / index[n]) - 1

Zero Cross Detection:
    Cross UP   = RS_today > 0  AND  RS_yesterday <= 0
    Cross DOWN = RS_today < 0  AND  RS_yesterday >= 0

Output: Excel workbook saved to Downloads with 5 sheets:
  1. RS Summary (All 500)         – all stocks, RS values, above/below labels
  2. Zero Cross TODAY ⚡           – any period crossed zero on latest bar
  3. Bullish Cross ▲ (Above Zero) – crossed from below to above
  4. Bearish Cross ▼ (Below Zero) – crossed from above to below
  5. All RS Positive ▲            – all 3 RS currently above zero
"""

import os
import warnings
import numpy as np
import pandas as pd
import yfinance as yf
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")

# ─── CONFIG ──────────────────────────────────────────────────────────────────
GITHUB_CSV_URL = (
    "https://raw.githubusercontent.com/pratham4950/pythonmarket/main/ind_nifty500list.csv"
)
INDEX_TICKER  = "^NSEI"
DATA_PERIOD   = "12mo"
DATA_INTERVAL = "1d"
PERIODS       = [21, 63, 123]

# ─── STYLES ──────────────────────────────────────────────────────────────────
GREEN_FILL   = PatternFill("solid", fgColor="C6EFCE")
GREEN_DARK   = PatternFill("solid", fgColor="375623")
RED_FILL     = PatternFill("solid", fgColor="FFC7CE")
RED_DARK     = PatternFill("solid", fgColor="9C0006")
YELLOW_FILL  = PatternFill("solid", fgColor="FFEB9C")
ORANGE_FILL  = PatternFill("solid", fgColor="F4B942")
GRAY_FILL    = PatternFill("solid", fgColor="D9D9D9")
HEADER_FILL  = PatternFill("solid", fgColor="1F3864")
WHITE_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=10)
NORMAL_FONT  = Font(name="Arial", size=10)
BOLD_FONT    = Font(name="Arial", bold=True, size=10)
CENTER       = Alignment(horizontal="center", vertical="center", wrap_text=False)
LEFT         = Alignment(horizontal="left",   vertical="center")
THIN_BORDER  = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


# ─── HELPERS ─────────────────────────────────────────────────────────────────
def get_download_folder():
    home = os.path.expanduser("~")
    for name in ["Downloads", "Desktop"]:
        p = os.path.join(home, name)
        if os.path.isdir(p):
            return p
    return home


def to_series(raw):
    if isinstance(raw, pd.DataFrame):
        raw = raw.iloc[:, 0]
    return raw.dropna()


def calc_rs_pair(stock: pd.Series, index: pd.Series, length: int):
    """
    Returns (rs_today, rs_yesterday) as floats.
    rs_today    = RS on the most recent bar
    rs_yesterday= RS on the bar before (used for cross detection)
    """
    s, i = stock.align(index, join="inner")
    needed = length + 2          # need one extra bar for yesterday's RS
    if len(s) < needed:
        return np.nan, np.nan

    def _rs(offset):
        # offset=0 → today, offset=1 → yesterday
        base_cur  = s.iloc[-(1 + offset)]
        base_prev = s.iloc[-(1 + offset + length)]
        idx_cur   = i.iloc[-(1 + offset)]
        idx_prev  = i.iloc[-(1 + offset + length)]
        return float((base_cur / base_prev) / (idx_cur / idx_prev) - 1)

    return _rs(0), _rs(1)


def cross_label(today, yesterday):
    """Returns 'UP', 'DOWN', or '' (no cross)."""
    if np.isnan(today) or np.isnan(yesterday):
        return ""
    if today > 0 and yesterday <= 0:
        return "UP"
    if today < 0 and yesterday >= 0:
        return "DOWN"
    return ""


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill      = HEADER_FILL
        cell.font      = WHITE_FONT
        cell.alignment = CENTER
        cell.border    = THIN_BORDER
    ws.row_dimensions[row].height = 28


def dc(cell, fill=None, font=None, align=None):
    """Apply default cell styling."""
    cell.font      = font  or NORMAL_FONT
    cell.alignment = align or CENTER
    cell.border    = THIN_BORDER
    if fill:
        cell.fill = fill


def pct_fmt(cell, val):
    """Write RS value as percentage-formatted number."""
    if not np.isnan(val):
        cell.value = round(val, 6)
        cell.number_format = "0.00%"


# ─── SHEET WRITERS ───────────────────────────────────────────────────────────
def write_summary_sheet(ws, rows):
    headers = [
        "#", "Symbol", "Company Name", "Industry",
        "RS 21", "RS 63", "RS 123",
        "RS21 vs 0", "RS63 vs 0", "RS123 vs 0",
        "RS21 Cross", "RS63 Cross", "RS123 Cross",
        "Any Cross Today", "All RS > 0"
    ]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    for r_idx, r in enumerate(rows, start=2):
        num   = r_idx - 1
        rs21  = r.get("RS21",  np.nan)
        rs63  = r.get("RS63",  np.nan)
        rs123 = r.get("RS123", np.nan)
        c21   = r.get("Cross21",  "")
        c63   = r.get("Cross63",  "")
        c123  = r.get("Cross123", "")

        any_cross = any(x in ("UP", "DOWN") for x in [c21, c63, c123])
        all_pos   = not any(np.isnan(v) for v in [rs21, rs63, rs123]) and rs21 > 0 and rs63 > 0 and rs123 > 0

        row_vals = [num, r["Symbol"], r["Company Name"], r["Industry"],
                    rs21, rs63, rs123,
                    "▲" if not np.isnan(rs21) and rs21 >= 0 else ("▼" if not np.isnan(rs21) else "N/A"),
                    "▲" if not np.isnan(rs63) and rs63 >= 0 else ("▼" if not np.isnan(rs63) else "N/A"),
                    "▲" if not np.isnan(rs123) and rs123 >= 0 else ("▼" if not np.isnan(rs123) else "N/A"),
                    c21, c63, c123,
                    "YES" if any_cross else "",
                    "YES" if all_pos else ""]

        for c_idx, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            al = LEFT if c_idx == 3 else CENTER

            # RS value columns
            if c_idx in (5, 6, 7) and isinstance(v, float):
                pct_fmt(cell, v)
                fill = GREEN_FILL if not np.isnan(v) and v >= 0 else (RED_FILL if not np.isnan(v) else None)
                dc(cell, fill=fill, align=CENTER)
                continue

            # Above/Below labels
            if c_idx in (8, 9, 10):
                cell.value = v
                fill = GREEN_FILL if v == "▲" else (RED_FILL if v == "▼" else GRAY_FILL)
                dc(cell, fill=fill, align=CENTER)
                continue

            # Cross labels
            if c_idx in (11, 12, 13):
                cell.value = "▲ Cross UP" if v == "UP" else ("▼ Cross DOWN" if v == "DOWN" else "—")
                fill = YELLOW_FILL if v == "UP" else (ORANGE_FILL if v == "DOWN" else None)
                dc(cell, fill=fill, align=CENTER)
                continue

            # Any Cross / All Positive flags
            if c_idx == 14:
                cell.value = v
                dc(cell, fill=YELLOW_FILL if v == "YES" else None, font=BOLD_FONT if v == "YES" else None, align=CENTER)
                continue
            if c_idx == 15:
                cell.value = v
                dc(cell, fill=GREEN_FILL if v == "YES" else None, font=BOLD_FONT if v == "YES" else None, align=CENTER)
                continue

            cell.value = v
            dc(cell, align=al)

    widths = [4, 11, 34, 24, 9, 9, 9, 11, 11, 11, 13, 13, 13, 15, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def write_cross_sheet(ws, rows, direction=None):
    """
    direction: None = any cross, 'UP' = bullish only, 'DOWN' = bearish only
    """
    headers = [
        "#", "Symbol", "Company Name", "Industry",
        "RS21 Today", "RS21 Yest.", "RS21 Cross",
        "RS63 Today", "RS63 Yest.", "RS63 Cross",
        "RS123 Today", "RS123 Yest.", "RS123 Cross",
        "Crossed Periods"
    ]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    count = 0
    for r in rows:
        c21  = r.get("Cross21",  "")
        c63  = r.get("Cross63",  "")
        c123 = r.get("Cross123", "")

        crosses = []
        if direction is None:
            if c21  in ("UP", "DOWN"): crosses.append(f"RS21 {c21}")
            if c63  in ("UP", "DOWN"): crosses.append(f"RS63 {c63}")
            if c123 in ("UP", "DOWN"): crosses.append(f"RS123 {c123}")
        else:
            if c21  == direction: crosses.append("RS21")
            if c63  == direction: crosses.append("RS63")
            if c123 == direction: crosses.append("RS123")

        if not crosses:
            continue

        count += 1
        r_idx = count + 1

        row_fill = YELLOW_FILL if direction == "UP" or (direction is None and any("UP" in x for x in crosses)) else ORANGE_FILL

        cells = [
            count, r["Symbol"], r["Company Name"], r["Industry"],
            r.get("RS21",  np.nan), r.get("RS21_prev",  np.nan), c21,
            r.get("RS63",  np.nan), r.get("RS63_prev",  np.nan), c63,
            r.get("RS123", np.nan), r.get("RS123_prev", np.nan), c123,
            ", ".join(crosses)
        ]

        for c_idx, v in enumerate(cells, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            al = LEFT if c_idx == 3 else CENTER

            # RS value columns (today & yesterday)
            if c_idx in (5, 6, 8, 9, 11, 12) and isinstance(v, float):
                pct_fmt(cell, v)
                fill = GREEN_FILL if not np.isnan(v) and v >= 0 else (RED_FILL if not np.isnan(v) else None)
                dc(cell, fill=fill, align=CENTER)
                continue

            # Cross label columns
            if c_idx in (7, 10, 13):
                label = "▲ Cross UP" if v == "UP" else ("▼ Cross DOWN" if v == "DOWN" else "—")
                cell.value = label
                fill = YELLOW_FILL if v == "UP" else (ORANGE_FILL if v == "DOWN" else None)
                dc(cell, fill=fill, font=BOLD_FONT if v in ("UP","DOWN") else None, align=CENTER)
                continue

            # Crossed Periods summary
            if c_idx == 14:
                cell.value = v
                dc(cell, fill=row_fill, font=BOLD_FONT, align=CENTER)
                continue

            cell.value = v
            dc(cell, align=al)

    widths = [4, 11, 34, 24, 11, 11, 14, 11, 11, 14, 11, 11, 14, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    return count


def write_allpos_sheet(ws, rows):
    headers = ["#", "Symbol", "Company Name", "Industry", "RS 21", "RS 63", "RS 123"]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    count = 0
    for r in rows:
        rs21, rs63, rs123 = r.get("RS21", np.nan), r.get("RS63", np.nan), r.get("RS123", np.nan)
        if any(np.isnan(v) for v in [rs21, rs63, rs123]):
            continue
        if not (rs21 > 0 and rs63 > 0 and rs123 > 0):
            continue
        count += 1
        r_idx = count + 1
        for c_idx, v in enumerate([count, r["Symbol"], r["Company Name"], r["Industry"], rs21, rs63, rs123], start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            if c_idx in (5, 6, 7):
                pct_fmt(cell, v)
                dc(cell, fill=GREEN_FILL, align=CENTER)
            else:
                cell.value = v
                dc(cell, align=LEFT if c_idx == 3 else CENTER)

    widths = [4, 11, 34, 24, 11, 11, 11]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    return count


# ─── MAIN ────────────────────────────────────────────────────────────────────
def run():
    print("─" * 65)
    print("  Relative Strength Multi Scanner  (21 / 63 / 123)")
    print("  With Zero-Line Cross Detection")
    print("─" * 65)

    print("\n[1/3] Fetching Nifty 500 list from GitHub...")
    df_symbols = pd.read_csv(GITHUB_CSV_URL)
    print(f"      {len(df_symbols)} stocks loaded.")

    print("\n[2/3] Downloading Nifty 50 index data...")
    raw_idx = yf.download(INDEX_TICKER, period=DATA_PERIOD, interval=DATA_INTERVAL, progress=False)["Close"]
    index_close = to_series(raw_idx)
    print(f"      {len(index_close)} bars available.")

    if len(index_close) < 130:
        print("ERROR: Not enough index data. Aborting.")
        return

    print(f"\n[3/3] Scanning {len(df_symbols)} stocks...")
    results = []

    for i, row in df_symbols.iterrows():
        symbol   = str(row["Symbol"]).strip()
        company  = row["Company Name"]
        industry = row["Industry"]
        ticker   = f"{symbol}.NS"

        try:
            raw = yf.download(ticker, period=DATA_PERIOD, interval=DATA_INTERVAL, progress=False)["Close"]
            stock_close = to_series(raw)

            if len(stock_close) < 130:
                raise ValueError("Insufficient data")

            rs21_t,  rs21_y  = calc_rs_pair(stock_close, index_close, 21)
            rs63_t,  rs63_y  = calc_rs_pair(stock_close, index_close, 63)
            rs123_t, rs123_y = calc_rs_pair(stock_close, index_close, 123)

            c21  = cross_label(rs21_t,  rs21_y)
            c63  = cross_label(rs63_t,  rs63_y)
            c123 = cross_label(rs123_t, rs123_y)

            entry = {
                "Symbol":       symbol,
                "Company Name": company,
                "Industry":     industry,
                "RS21":         rs21_t,   "RS21_prev":  rs21_y,
                "RS63":         rs63_t,   "RS63_prev":  rs63_y,
                "RS123":        rs123_t,  "RS123_prev": rs123_y,
                "Cross21":      c21,
                "Cross63":      c63,
                "Cross123":     c123,
            }
            results.append(entry)

            cross_str = ""
            if c21 or c63 or c123:
                parts = []
                for lbl, cv in [("RS21", c21), ("RS63", c63), ("RS123", c123)]:
                    if cv:
                        parts.append(f"{lbl}:{cv}")
                cross_str = f"  ⚡ CROSS: {' | '.join(parts)}"

            print(f"  [{i+1:>3}] {symbol:<15} RS21={'▲' if rs21_t>=0 else '▼'} "
                  f"RS63={'▲' if rs63_t>=0 else '▼'} RS123={'▲' if rs123_t>=0 else '▼'}{cross_str}")

        except Exception as e:
            print(f"  [{i+1:>3}] {symbol:<15} SKIP ({e})")
            results.append({
                "Symbol": symbol, "Company Name": company, "Industry": industry,
                "RS21": np.nan, "RS21_prev": np.nan,
                "RS63": np.nan, "RS63_prev": np.nan,
                "RS123": np.nan, "RS123_prev": np.nan,
                "Cross21": "", "Cross63": "", "Cross123": "",
            })

    # ── Build workbook ────────────────────────────────────────────────────────
    print("\nBuilding Excel workbook...")
    wb = Workbook()

    ws1 = wb.active
    ws1.title = "RS Summary (All 500)"
    write_summary_sheet(ws1, results)

    ws2 = wb.create_sheet("⚡ Zero Cross TODAY")
    cross_any = write_cross_sheet(ws2, results, direction=None)

    ws3 = wb.create_sheet("▲ Bullish Cross (Above 0)")
    cross_bull = write_cross_sheet(ws3, results, direction="UP")

    ws4 = wb.create_sheet("▼ Bearish Cross (Below 0)")
    cross_bear = write_cross_sheet(ws4, results, direction="DOWN")

    ws5 = wb.create_sheet("✅ All RS Positive")
    all_pos = write_allpos_sheet(ws5, results)

    # ── Save ──────────────────────────────────────────────────────────────────
    ts        = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    filename  = f"RS_ZeroCross_Nifty500_{ts}.xlsx"
    out_path  = os.path.join(get_download_folder(), filename)
    wb.save(out_path)

    print("\n" + "─" * 65)
    print("  SCAN COMPLETE")
    print(f"  Stocks scanned          : {len(results)}")
    print(f"  Zero cross today (any)  : {cross_any}")
    print(f"    ▲ Bullish cross (UP)  : {cross_bull}")
    print(f"    ▼ Bearish cross (DOWN): {cross_bear}")
    print(f"  All 3 RS above zero     : {all_pos}")
    print(f"\n  File saved to: {out_path}")
    print("─" * 65)


if __name__ == "__main__":
    run()