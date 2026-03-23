"""
main.py
Paper Trading Bot — Master Runner

SCHEDULES:
  9:30 AM → Check BTST exits + morning prices
  2:00 PM → Read Gmail signals + take new entries

HOW TO RUN:
  python main.py              → runs once immediately (for testing)
  python main.py --schedule   → runs on schedule (keep terminal open)
  python main.py --morning    → force run morning session
  python main.py --afternoon  → force run afternoon session

WINDOWS TASK SCHEDULER:
  Task 1: python main.py --morning   → trigger at 9:30 AM daily
  Task 2: python main.py --afternoon → trigger at 2:00 PM daily
"""

import argparse
import schedule
import time
import pandas as pd
from datetime import datetime
import logging
import os
# Fix Windows console encoding
import sys

from gmail_reader import read_todays_signals
from price_fetcher import get_multiple_prices, get_adx_rsi, get_live_price
from capital import (
    get_capital_state, calculate_trade,
    select_best_trades, check_exits, is_fresh_signal
)
from excel_writer import create_excel, load_trades, update_excel
from config import EXCEL_FILE, LOG_FILE, SIGNAL_CHECK_TIME, ENTRY_CHECK_TIME

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)


if sys.platform == "win32":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
log = logging.getLogger(__name__)

DIVIDER = "=" * 65


def banner(title):
    log.info(DIVIDER)
    log.info(f"  {title}")
    log.info(f"  {datetime.now().strftime('%d %b %Y | %H:%M:%S')}")
    log.info(DIVIDER)


# ── MORNING SESSION (9:30 AM) ─────────────────────────────────────────────────
def morning_session():
    """
    9:30 AM — Check BTST exits.
    If stock gapped up above target → EXIT (profit)
    If stock gapped down below SL   → EXIT (loss)
    Otherwise continue as positional.
    """
    banner("🌅 MORNING SESSION — BTST EXIT CHECK")

    if not os.path.exists(EXCEL_FILE):
        log.info("No Excel file found. Run afternoon session first.")
        return

    trades = load_trades()
    if trades.empty:
        log.info("No trades found.")
        return

    open_trades = trades[trades["Status"] == "OPEN"]
    if open_trades.empty:
        log.info("📭 No open positions to check.")
        return

    log.info(f"🔍 Checking {len(open_trades)} open position(s) at market open...")

    symbols = open_trades["Symbol"].tolist()
    prices  = get_multiple_prices(symbols, price_type="open")

    if not prices:
        log.warning("⚠️  Could not fetch opening prices.")
        return

    # Check exits
    trades = check_exits(trades, prices)

    # Log current status
    still_open = trades[trades["Status"] == "OPEN"]
    just_closed = trades[trades["Status"] == "CLOSED"]

    log.info(f"📊 After morning check:")
    log.info(f"   Still open (holding as positional): {len(still_open)}")
    log.info(f"   Exited today: {len(just_closed[just_closed['Exit_Date'] == datetime.today().strftime('%Y-%m-%d')])}")

    update_excel(trades, [])

    summary(trades)


# ── AFTERNOON SESSION (2:00 PM) ───────────────────────────────────────────────
def afternoon_session():
    """
    2:00 PM — Main session:
    1. Check exits on open positions (intraday SL/Target)
    2. Read Gmail for new signals
    3. Fetch live prices
    4. Select best trades
    5. Update Excel
    """
    banner("📈 AFTERNOON SESSION — SIGNAL SCAN & ENTRY")

    # Load existing trades
    if not os.path.exists(EXCEL_FILE):
        create_excel()
    trades = load_trades()

    # ── Step 1: Check exits on open positions ──────────────────────────────────
    if not trades.empty:
        open_t = trades[trades["Status"] == "OPEN"]
        if not open_t.empty:
            log.info(f"🔍 Checking {len(open_t)} open position(s) for exits...")
            prices = get_multiple_prices(open_t["Symbol"].tolist(), "live")
            trades = check_exits(trades, prices)

    # ── Step 2: Read Gmail ─────────────────────────────────────────────────────
    log.info("📧 Reading Gmail for today's Chartink alerts...")
    raw_signals = read_todays_signals()

    if not raw_signals:
        log.info("📭 No signals from Chartink today.")
        update_excel(trades, [])
        summary(trades)
        return

    log.info(f"📡 {len(raw_signals)} signal(s) received from Chartink:")
    for s in raw_signals:
        log.info(f"   → {s['symbol']} (alert at {s['alert_time']})")

    # ── Step 3: Filter fresh signals ──────────────────────────────────────────
    fresh = [s for s in raw_signals if is_fresh_signal(s["symbol"], trades)]
    skipped = [s for s in raw_signals if not is_fresh_signal(s["symbol"], trades)]

    for s in skipped:
        log.info(f"   ⏭ {s['symbol']} skipped — already traded in last 3 days")

    if not fresh:
        log.info("⏭  All signals already traded recently. No new entries.")
        update_excel(trades, _prepare_signal_log(raw_signals, [], trades))
        summary(trades)
        return

    # ── Step 4: Fetch live prices + indicators ────────────────────────────────
    log.info("💹 Fetching live prices and indicators...")
    for sig in fresh:
        price = get_live_price(sig["symbol"])
        ind   = get_adx_rsi(sig["symbol"])
        sig["entry_price"] = price
        sig["adx"]         = ind["adx"]
        sig["rsi"]         = ind["rsi"]
        sig["vol_ratio"]   = ind["vol_ratio"]
        log.info(f"   {sig['symbol']:12} ₹{price} | ADX:{ind['adx']} RSI:{ind['rsi']} Vol:{ind['vol_ratio']}x")

    # Remove signals where price fetch failed
    fresh = [s for s in fresh if s.get("entry_price")]

    # ── Step 5: Select best trades ────────────────────────────────────────────
    state = get_capital_state(trades)
    log.info(f"💰 Capital: ₹{state['available']} available | {state['positions_open']}/{3} positions open")

    selected = select_best_trades(fresh, trades)

    # ── Step 6: Build new trade records ───────────────────────────────────────
    new_trade_rows = []
    if selected:
        log.info(f"✅ Taking {len(selected)} new trade(s):")
        for sig in selected:
            trade = calculate_trade(sig["symbol"], sig["entry_price"], {
                "adx": sig["adx"], "rsi": sig["rsi"], "vol_ratio": sig["vol_ratio"]
            })
            if trade:
                new_trade_rows.append(trade)
                log.info(f"   📥 BUY {trade['Symbol']:12} | Entry: ₹{trade['Entry_Price']} | Qty: {trade['Quantity']}")
                log.info(f"      SL: ₹{trade['SL_Price']} | Target: ₹{trade['Target_Price']} | Invested: ₹{trade['Actual_Invested']}")

        new_df = pd.DataFrame(new_trade_rows)
        trades = pd.concat([trades, new_df], ignore_index=True) if not trades.empty else new_df

    # ── Step 7: Update Excel ───────────────────────────────────────────────────
    selected_symbols = [s["symbol"] for s in selected]
    signal_log_rows  = _prepare_signal_log(raw_signals, selected_symbols, trades)
    update_excel(trades, signal_log_rows)

    summary(trades)


def _prepare_signal_log(raw_signals, selected_symbols, trades):
    """Prepare signal log entries for Excel."""
    rows = []
    for sig in raw_signals:
        if sig["symbol"] in selected_symbols:
            action = "✅ TRADE TAKEN"
        elif not is_fresh_signal(sig["symbol"], trades):
            action = "⏭ SKIPPED — traded recently"
        else:
            action = "⏭ SKIPPED — no capital"

        rows.append({
            "date":        sig["date"],
            "alert_time":  sig["alert_time"],
            "symbol":      sig["symbol"],
            "scanner":     sig["scanner"],
            "entry_price": sig.get("entry_price", 0),
            "adx":         sig.get("adx", 0),
            "rsi":         sig.get("rsi", 0),
            "vol_ratio":   sig.get("vol_ratio", 0),
            "action":      action
        })
    return rows


def summary(trades: pd.DataFrame):
    """Print session summary."""
    log.info(DIVIDER)
    log.info("📊 SESSION SUMMARY")

    if trades.empty:
        log.info("   No trades yet.")
        log.info(DIVIDER)
        return

    open_t  = trades[trades["Status"] == "OPEN"]
    closed  = trades[trades["Status"] == "CLOSED"]
    total_pnl   = round(closed["PnL"].sum(), 2) if not closed.empty else 0
    wins        = len(closed[closed["PnL"] > 0]) if not closed.empty else 0
    total_c     = len(closed)
    win_rate    = round(wins / total_c * 100, 1) if total_c > 0 else 0

    log.info(f"   Open Positions   : {len(open_t)}")
    log.info(f"   Closed Trades    : {total_c}")
    log.info(f"   Win Rate         : {win_rate}%")
    log.info(f"   Total P&L        : ₹{total_pnl}")
    log.info(f"   Excel Updated    : {EXCEL_FILE}")
    log.info(DIVIDER)


# ── Entry Point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Paper Trading Bot")
    parser.add_argument("--schedule",  action="store_true", help="Run on schedule")
    parser.add_argument("--morning",   action="store_true", help="Run morning session")
    parser.add_argument("--afternoon", action="store_true", help="Run afternoon session")
    args = parser.parse_args()

    if args.morning:
        morning_session()

    elif args.afternoon:
        afternoon_session()

    elif args.schedule:
        log.info("⏰ Scheduler started")
        log.info(f"   Morning  session: {ENTRY_CHECK_TIME} daily")
        log.info(f"   Afternoon session: {SIGNAL_CHECK_TIME} daily")

        schedule.every().day.at(ENTRY_CHECK_TIME).do(morning_session)
        schedule.every().day.at(SIGNAL_CHECK_TIME).do(afternoon_session)

        while True:
            schedule.run_pending()
            time.sleep(30)

    else:
        # Default: run afternoon session (for testing)
        afternoon_session()
