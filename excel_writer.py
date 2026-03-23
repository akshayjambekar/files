"""
excel_writer.py
Creates and updates paper_trades.xlsx
Sheets: Dashboard | Trade Log | Open Positions | Signal Log
"""

import pandas as pd
import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
from datetime import datetime
from config import TOTAL_CAPITAL, MAX_POSITIONS, STOP_LOSS_PCT, TARGET_PCT, MAX_HOLD_DAYS, EXCEL_FILE

# ── Color Palette ─────────────────────────────────────────────────────────────
C_NAVY    = "1F3864"
C_GREEN   = "375623"
C_RED_H   = "C00000"
C_WHITE   = "FFFFFF"
C_LT_GRN  = "E2EFDA"
C_LT_RED  = "FCE4D6"
C_YELLOW  = "FFF9C4"
C_BLUE    = "DDEEFF"
C_ALT     = "F5F7FA"
C_ACCENT  = "2E75B6"
C_ORANGE  = "ED7D31"

thin   = Side(style="thin", color="D0D0D0")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def hdr(cell, bg=C_NAVY, fg=C_WHITE, size=9, bold=True, wrap=True):
    cell.font      = Font(bold=bold, color=fg, size=size, name="Arial")
    cell.fill      = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
    cell.border    = BORDER


def cell_style(cell, bg=None, bold=False, align="center", fmt=None, color=None):
    cell.font      = Font(name="Arial", size=9, bold=bold, color=color or "000000")
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border    = BORDER
    if bg:
        cell.fill  = PatternFill("solid", start_color=bg)
    if fmt:
        cell.number_format = fmt


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ── Sheet 1: Trade Log ────────────────────────────────────────────────────────
def setup_trade_log(wb):
    ws = wb.create_sheet("Trade Log")
    ws.sheet_view.showGridLines = False

    cols = [
        ("Sr.",          5),  ("Symbol",       13), ("Entry Date",   12),
        ("Entry Time",   10), ("Entry Price",  12), ("Quantity",      9),
        ("Invested ₹",   12), ("SL Price",     11), ("Target Price", 12),
        ("Type",          9), ("Status",       10), ("Hold Days",    10),
        ("Exit Date",    12), ("Exit Time",    10), ("Exit Price",   12),
        ("P&L ₹",        12), ("P&L %",         9), ("Exit Reason",  14),
        ("ADX",           8),  ("RSI",           8), ("Vol Ratio",    10),
    ]
    headers = [c[0] for c in cols]
    widths  = [c[1] for c in cols]
    set_col_widths(ws, widths)

    # Title row
    ws.merge_cells(f"A1:{get_column_letter(len(cols))}1")
    t = ws["A1"]
    t.value = "📊  PAPER TRADING — COMPLETE TRADE LOG"
    hdr(t, bg=C_ACCENT, size=12)
    ws.row_dimensions[1].height = 28

    # Header row
    for i, h in enumerate(headers, 1):
        hdr(ws.cell(row=2, column=i, value=h))
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"
    return ws


# ── Sheet 2: Open Positions ───────────────────────────────────────────────────
def setup_open_positions(wb):
    ws = wb.create_sheet("Open Positions")
    ws.sheet_view.showGridLines = False

    cols = [
        ("Symbol",       13), ("Entry Date",   12), ("Entry Time",   10),
        ("Entry Price",  12), ("Quantity",      9), ("Invested ₹",   12),
        ("SL Price",     11), ("Target Price", 12), ("Current Price",13),
        ("Unrealised ₹", 13), ("P&L %",         9), ("Hold Days",    10),
        ("ADX",           8), ("RSI",            8), ("Vol Ratio",   10),
    ]
    headers = [c[0] for c in cols]
    widths  = [c[1] for c in cols]
    set_col_widths(ws, widths)

    ws.merge_cells(f"A1:{get_column_letter(len(cols))}1")
    t = ws["A1"]
    t.value = "📂  OPEN POSITIONS"
    hdr(t, bg=C_GREEN, size=12)
    ws.row_dimensions[1].height = 28

    for i, h in enumerate(headers, 1):
        hdr(ws.cell(row=2, column=i, value=h))
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"
    return ws


# ── Sheet 3: Signal Log ───────────────────────────────────────────────────────
def setup_signal_log(wb):
    ws = wb.create_sheet("Signal Log")
    ws.sheet_view.showGridLines = False

    cols = [
        ("Date",         12), ("Alert Time",   11), ("Symbol",       13),
        ("Scanner",      20), ("Live Price",   12), ("ADX",           8),
        ("RSI",           8), ("Vol Ratio",    10), ("Action",        18),
    ]
    headers = [c[0] for c in cols]
    widths  = [c[1] for c in cols]
    set_col_widths(ws, widths)

    ws.merge_cells(f"A1:{get_column_letter(len(cols))}1")
    t = ws["A1"]
    t.value = "📡  DAILY SIGNAL LOG — All Chartink Alerts"
    hdr(t, bg=C_ORANGE, size=12)
    ws.row_dimensions[1].height = 28

    for i, h in enumerate(headers, 1):
        hdr(ws.cell(row=2, column=i, value=h))
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"
    return ws


# ── Sheet 4: Dashboard ────────────────────────────────────────────────────────
def setup_dashboard(wb, trades: pd.DataFrame):
    ws = wb.create_sheet("Dashboard")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.tabSelected   = True

    for col, w in [("A", 26), ("B", 16), ("C", 3), ("D", 26), ("E", 16)]:
        ws.column_dimensions[col].width = w

    # ── Title ──────────────────────────────────────────────────────────────────
    ws.merge_cells("A1:E1")
    t = ws["A1"]
    t.value = "🎯  PAPER TRADING DASHBOARD"
    hdr(t, bg=C_ACCENT, size=13)
    ws.row_dimensions[1].height = 32

    def section(row, text, bg=C_NAVY):
        ws.merge_cells(f"A{row}:B{row}")
        c = ws[f"A{row}"]
        c.value = text
        hdr(c, bg=bg, size=10)
        ws.row_dimensions[row].height = 22

    def kv(row, label, value, fmt=None, profit_flag=None, color=None):
        lc = ws.cell(row=row, column=1, value=label)
        vc = ws.cell(row=row, column=2, value=value)
        cell_style(lc, bg=C_ALT, align="left")
        c = color
        if c is None:
            if profit_flag is True:
                c = "375623"
            elif profit_flag is False:
                c = "C00000"
        cell_style(vc, bold=True, fmt=fmt, color=c)
        ws.row_dimensions[row].height = 20

    # ── Capital ────────────────────────────────────────────────────────────────
    section(2, "💰  CAPITAL")

    closed = trades[trades["Status"] == "CLOSED"] if not trades.empty else pd.DataFrame()
    open_t = trades[trades["Status"] == "OPEN"]   if not trades.empty else pd.DataFrame()

    deployed    = open_t["Actual_Invested"].sum() if not open_t.empty else 0
    realised    = closed["PnL"].sum()             if not closed.empty else 0
    available   = TOTAL_CAPITAL - deployed + realised

    kv(3,  "Total Capital",       TOTAL_CAPITAL,        "₹#,##0.00")
    kv(4,  "Deployed Capital",    deployed,             "₹#,##0.00")
    kv(5,  "Available Capital",   available,            "₹#,##0.00",
       profit_flag=(available >= TOTAL_CAPITAL/MAX_POSITIONS))
    kv(6,  "Open Positions",      f"{len(open_t)} / {MAX_POSITIONS}")
    kv(7,  "Last Updated",        datetime.now().strftime("%d-%b-%Y %H:%M"))

    # ── Performance ────────────────────────────────────────────────────────────
    section(9, "📈  PERFORMANCE", bg=C_GREEN)

    total_trades = len(closed)
    wins         = len(closed[closed["PnL"] > 0]) if not closed.empty else 0
    losses       = len(closed[closed["PnL"] < 0]) if not closed.empty else 0
    win_rate     = round((wins / total_trades * 100), 1) if total_trades > 0 else 0
    best         = closed["PnL"].max()  if not closed.empty else 0
    worst        = closed["PnL"].min()  if not closed.empty else 0
    avg_pnl      = closed["PnL"].mean() if not closed.empty else 0

    kv(10, "Total Closed Trades",   total_trades)
    kv(11, "Winning Trades ✅",      wins,  color="375623")
    kv(12, "Losing Trades ❌",       losses, color="C00000")
    kv(13, "Win Rate",              f"{win_rate}%",
       profit_flag=(win_rate >= 50))
    kv(14, "Total Realised P&L",    realised,  "₹#,##0.00",
       profit_flag=(realised >= 0))
    kv(15, "Best Trade P&L",        best,      "₹#,##0.00",
       profit_flag=(best >= 0))
    kv(16, "Worst Trade P&L",       worst,     "₹#,##0.00",
       profit_flag=(worst >= 0))
    kv(17, "Avg P&L per Trade",     avg_pnl,   "₹#,##0.00",
       profit_flag=(avg_pnl >= 0))

    # ── Settings ───────────────────────────────────────────────────────────────
    section(19, "⚙️  BOT SETTINGS", bg="7B3F00")
    kv(20, "Stop Loss",            f"{STOP_LOSS_PCT}%")
    kv(21, "Target",               f"{TARGET_PCT}%")
    kv(22, "Max Hold Days",        MAX_HOLD_DAYS)
    kv(23, "Capital per Trade",    f"₹{TOTAL_CAPITAL//MAX_POSITIONS:,}")

    # ── Instructions (right column) ────────────────────────────────────────────
    ws.merge_cells("D2:E2")
    ic = ws["D2"]
    ic.value = "ℹ️  HOW IT WORKS"
    hdr(ic, bg=C_NAVY, size=10)

    tips = [
        "2:00 PM → Bot reads Gmail for signals",
        "2:15 PM → Fetches live entry price",
        "Calculates SL (3%) and Target (6%)",
        "Picks best 3 stocks by ADX ranking",
        "9:30 AM → Checks BTST exits (gap up/down)",
        "Throughout day → Monitors SL/Target",
        "Max 5 days → Force exit if not hit",
        "Excel auto-updates after every run",
        "Green = Profit | Red = Loss | Yellow = Open",
        "Check Signal Log for ALL triggered stocks",
    ]
    for i, tip in enumerate(tips, 3):
        ws.merge_cells(f"D{i}:E{i}")
        c = ws.cell(row=i, column=4, value=f"  • {tip}")
        cell_style(c, bg="EEF4FF", align="left")
        ws.row_dimensions[i].height = 20

    return ws


# ── Main Functions ────────────────────────────────────────────────────────────
def create_excel():
    """Create fresh Excel file with all sheets."""
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    setup_dashboard(wb, pd.DataFrame())
    setup_trade_log(wb)
    setup_open_positions(wb)
    setup_signal_log(wb)

    wb.active = wb["Dashboard"]
    wb.save(EXCEL_FILE)
    print(f"✅ Created {EXCEL_FILE}")


def load_trades() -> pd.DataFrame:
    """Load trade log from Excel."""
    if not os.path.exists(EXCEL_FILE):
        return pd.DataFrame()
    try:
        wb  = load_workbook(EXCEL_FILE, data_only=True)
        ws  = wb["Trade Log"]
        cols = [
            "Sr", "Symbol", "Entry_Date", "Entry_Time", "Entry_Price",
            "Quantity", "Actual_Invested", "SL_Price", "Target_Price",
            "Trade_Type", "Status", "Hold_Days", "Exit_Date", "Exit_Time",
            "Exit_Price", "PnL", "PnL_Pct", "Exit_Reason",
            "ADX", "RSI", "Vol_Ratio"
        ]
        data = []
        for row in ws.iter_rows(min_row=3, values_only=True):
            if row[0] is None:
                continue
            data.append(dict(zip(cols, row)))
        return pd.DataFrame(data) if data else pd.DataFrame()
    except Exception as e:
        print(f"Warning loading trades: {e}")
        return pd.DataFrame()


def load_signal_log() -> pd.DataFrame:
    """Load signal log from Excel."""
    if not os.path.exists(EXCEL_FILE):
        return pd.DataFrame()
    try:
        wb  = load_workbook(EXCEL_FILE, data_only=True)
        ws  = wb["Signal Log"]
        cols = ["Signal_Date", "Alert_Time", "Symbol", "Scanner",
                "Live_Price", "ADX", "RSI", "Vol_Ratio", "Action"]
        data = []
        for row in ws.iter_rows(min_row=3, values_only=True):
            if row[0] is None:
                continue
            data.append(dict(zip(cols, row)))
        return pd.DataFrame(data) if data else pd.DataFrame()
    except Exception as e:
        print(f"Warning loading signal log: {e}")
        return pd.DataFrame()


def update_excel(trades: pd.DataFrame, new_signals: list):
    """Update all sheets in Excel."""
    if not os.path.exists(EXCEL_FILE):
        create_excel()

    wb = load_workbook(EXCEL_FILE)

    # ── Rebuild Trade Log ──────────────────────────────────────────────────────
    ws_log = wb["Trade Log"]
    # Clear old data
    for row in ws_log.iter_rows(min_row=3, max_row=ws_log.max_row):
        for cell in row:
            cell.value = None

    for sr, (_, row) in enumerate(trades.iterrows(), 1):
        r = sr + 2
        pnl = row.get("PnL", 0) or 0
        status = row.get("Status", "OPEN")
        bg = C_LT_GRN if pnl > 0 else (C_LT_RED if pnl < 0 else (C_YELLOW if status == "OPEN" else C_ALT))

        vals = [
            sr,
            row.get("Symbol"), row.get("Entry_Date"), row.get("Entry_Time"),
            row.get("Entry_Price"), row.get("Quantity"), row.get("Actual_Invested"),
            row.get("SL_Price"), row.get("Target_Price"),
            row.get("Trade_Type", "BTST/POSITIONAL"), status,
            row.get("Hold_Days", 0), row.get("Exit_Date", ""),
            row.get("Exit_Time", ""), row.get("Exit_Price", 0),
            pnl, row.get("PnL_Pct", 0), row.get("Exit_Reason", ""),
            row.get("ADX", 0), row.get("RSI", 0), row.get("Vol_Ratio", 0)
        ]
        for col, val in enumerate(vals, 1):
            c = ws_log.cell(row=r, column=col, value=val)
            cell_style(c, bg=bg)
            if col in [5, 7, 8, 9, 15, 16]:
                c.number_format = "₹#,##0.00"
            if col == 17:
                c.number_format = "0.00%"
        ws_log.row_dimensions[r].height = 18

    # ── Rebuild Open Positions ─────────────────────────────────────────────────
    ws_open = wb["Open Positions"]
    for row in ws_open.iter_rows(min_row=3, max_row=max(ws_open.max_row, 3)):
        for cell in row:
            cell.value = None

    open_trades = trades[trades["Status"] == "OPEN"] if not trades.empty else pd.DataFrame()
    for r_idx, (_, row) in enumerate(open_trades.iterrows(), 3):
        hold = (datetime.today() - pd.to_datetime(row["Entry_Date"])).days
        vals = [
            row.get("Symbol"), row.get("Entry_Date"), row.get("Entry_Time"),
            row.get("Entry_Price"), row.get("Quantity"), row.get("Actual_Invested"),
            row.get("SL_Price"), row.get("Target_Price"),
            "→ Check manually", "", "", hold,
            row.get("ADX", 0), row.get("RSI", 0), row.get("Vol_Ratio", 0)
        ]
        for col, val in enumerate(vals, 1):
            c = ws_open.cell(row=r_idx, column=col, value=val)
            cell_style(c, bg=C_YELLOW)
            if col in [4, 6, 7, 8]:
                c.number_format = "₹#,##0.00"
        ws_open.row_dimensions[r_idx].height = 18

    # ── Append Signal Log ──────────────────────────────────────────────────────
    ws_sig   = wb["Signal Log"]
    next_row = max(ws_sig.max_row + 1, 3)
    for sig in new_signals:
        vals = [
            sig.get("date"), sig.get("alert_time"), sig.get("symbol"),
            sig.get("scanner"), sig.get("entry_price", 0),
            sig.get("adx", 0), sig.get("rsi", 0), sig.get("vol_ratio", 0),
            sig.get("action", "")
        ]
        for col, val in enumerate(vals, 1):
            c = ws_sig.cell(row=next_row, column=col, value=val)
            bg = C_LT_GRN if "TRADE" in str(sig.get("action", "")) else C_ALT
            cell_style(c, bg=bg)
            if col == 5:
                c.number_format = "₹#,##0.00"
        ws_sig.row_dimensions[next_row].height = 18
        next_row += 1

    # ── Rebuild Dashboard ──────────────────────────────────────────────────────
    del wb["Dashboard"]
    setup_dashboard(wb, trades)
    # Move dashboard to first position
    wb.move_sheet("Dashboard", offset=-len(wb.sheetnames))

    wb.active = wb["Dashboard"]
    wb.save(EXCEL_FILE)
    print(f"✅ Excel updated: {EXCEL_FILE}")
