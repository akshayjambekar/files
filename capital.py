"""
capital.py
Manages ₹50,000 paper trading capital.
Handles BTST + Positional logic.
Entry between 2-3:30 PM → BTST or hold as positional.
"""

import pandas as pd
from datetime import datetime, timedelta
import logging
from config import (
    TOTAL_CAPITAL, MAX_POSITIONS,
    STOP_LOSS_PCT, TARGET_PCT, MAX_HOLD_DAYS
)

log = logging.getLogger(__name__)


def get_capital_state(trades: pd.DataFrame) -> dict:
    """Calculate current capital availability."""
    if trades.empty:
        open_trades = pd.DataFrame()
    else:
        open_trades = trades[trades["Status"] == "OPEN"]

    deployed       = open_trades["Actual_Invested"].sum() if not open_trades.empty else 0
    positions      = len(open_trades)
    available      = TOTAL_CAPITAL - deployed
    alloc          = round(TOTAL_CAPITAL / MAX_POSITIONS, 2)
    can_open       = (available >= alloc) and (positions < MAX_POSITIONS)

    return {
        "total":            TOTAL_CAPITAL,
        "deployed":         round(deployed, 2),
        "available":        round(available, 2),
        "positions_open":   positions,
        "can_open":         can_open,
        "alloc_per_trade":  alloc,
        "slots_free":       MAX_POSITIONS - positions
    }


def get_position_size(adx: float) -> tuple:
    """
    ADX >= 25 → Full  ₹16,667 (strong trend)
    ADX 15-25 → Half  ₹8,000  (weak trend, cautious)
    ADX < 15  → Skip  ₹0      (no trend)
    """
    full_alloc = round(TOTAL_CAPITAL / MAX_POSITIONS, 2)

    if adx >= 25:
        return full_alloc, "FULL"
    elif adx >= 15:
        return 8000.0, "HALF"
    else:
        return 0.0, "SKIP"

def calculate_trade(symbol: str, entry_price: float, indicators: dict) -> dict:
    """Calculate all trade parameters from entry price."""
    adx = indicators.get("adx", 0)

    # Position size based on ADX strength
    alloc, conviction = get_position_size(adx)

    if conviction == "SKIP":
        log.info(f"   ⛔ {symbol} SKIPPED — ADX {adx} < 15, no clear trend")
        return {}

    if conviction == "HALF":
        log.info(f"   ⚡ {symbol} HALF POSITION — ADX {adx:.1f} (15-25), ₹8,000")
    else:
        log.info(f"   💪 {symbol} FULL POSITION — ADX {adx:.1f} >= 25, ₹{alloc:,.0f}")

    quantity = int(alloc // entry_price)

    if quantity == 0:
        return {}

    actual_invested = round(quantity * entry_price, 2)
    sl_price        = round(entry_price * (1 - STOP_LOSS_PCT / 100), 2)
    target_price    = round(entry_price * (1 + TARGET_PCT / 100), 2)

    return {
        "Symbol":          symbol,
        "Entry_Date":      datetime.today().strftime("%Y-%m-%d"),
        "Entry_Time":      datetime.now().strftime("%H:%M"),
        "Entry_Price":     entry_price,
        "Quantity":        quantity,
        "Allocated":       alloc,
        "Actual_Invested": actual_invested,
        "SL_Price":        sl_price,
        "Target_Price":    target_price,
        "ADX":             indicators.get("adx", 0),
        "RSI":             indicators.get("rsi", 0),
        "Vol_Ratio":       indicators.get("vol_ratio", 0),
        "Status":          "OPEN",
        "Trade_Type":      f"BTST/POSITIONAL ({conviction})",
        "Hold_Days":       0,
        "Exit_Date":       "",
        "Exit_Price":      0.0,
        "Exit_Time":       "",
        "PnL":             0.0,
        "PnL_Pct":         0.0,
        "Exit_Reason":     ""
    }


def select_best_trades(signals: list, trades: pd.DataFrame) -> list:
    """
    Capital-aware selection:
    - Sort by ADX descending
    - Check if capital available for each trade
    - FULL (₹16,667) for ADX >= 25
    - HALF (₹8,000)  for ADX 15-25
    - SKIP            for ADX < 15
    - Respects MAX_POSITIONS limit
    """
    state = get_capital_state(trades)

    if not state["can_open"]:
        log.info(f"⚠️  No capital — {state['positions_open']}/{MAX_POSITIONS} positions open")
        return []

    # Get already held symbols
    held = []
    if not trades.empty:
        held = trades[trades["Status"] == "OPEN"]["Symbol"].tolist()

    # Filter already held
    fresh_signals = [s for s in signals if s["symbol"] not in held]

    if not fresh_signals:
        log.info("⚠️  All triggered stocks already in portfolio")
        return []

    # Sort by ADX desc, then Vol_Ratio desc
    sorted_signals = sorted(
        fresh_signals,
        key=lambda x: (x.get("adx", 0), x.get("vol_ratio", 0)),
        reverse=True
    )

    selected    = []
    available   = state["available"]
    slots_used  = state["positions_open"]

    log.info(f"💰 Available: ₹{available:,.0f} | Slots: {slots_used}/{MAX_POSITIONS}")
    log.info(f"📋 Evaluating {len(sorted_signals)} stock(s)...")

    for sig in sorted_signals:
        symbol = sig["symbol"]
        adx    = sig.get("adx", 0)

        # Max positions check
        if slots_used >= MAX_POSITIONS:
            log.info(f"   ⏭ {symbol} skipped — max {MAX_POSITIONS} positions reached")
            continue

        # Get position size for this ADX
        alloc, conviction = get_position_size(adx)

        # Skip if ADX too weak
        if conviction == "SKIP":
            log.info(f"   ⛔ {symbol} skipped — ADX {adx:.1f} < 15, no trend")
            continue

        # Check capital
        if alloc > available:
            log.info(f"   ⏭ {symbol} skipped — need ₹{alloc:,.0f} but only ₹{available:,.0f} left")
            continue

        # All checks passed — select this stock
        selected.append(sig)
        available  -= alloc
        slots_used += 1
        log.info(f"   ✅ {symbol} SELECTED — {conviction} | ADX:{adx:.1f} | ₹{alloc:,.0f} | Remaining: ₹{available:,.0f}")

    log.info(f"📊 Final: {len(selected)} trade(s) selected from {len(sorted_signals)} signal(s)")
    return selected


def check_exits(trades: pd.DataFrame, prices: dict) -> pd.DataFrame:
    try:
        """
        Check all open positions for exit conditions.
        Exit if: SL hit, Target hit, or max hold days exceeded.
        """
        if trades.empty:
            return trades

        today = datetime.today().strftime("%Y-%m-%d")

        for idx, row in trades.iterrows():
            if row["Status"] != "OPEN":
                continue

            symbol        = row["Symbol"]
            current_price = prices.get(symbol)

            if not current_price:
                continue

            entry_date = pd.to_datetime(row["Entry_Date"])
            hold_days  = (datetime.today() - entry_date).days
            exit_reason = None

            # Check exit conditions
            if current_price <= row["SL_Price"]:
                exit_reason = "STOP_LOSS"
            elif current_price >= row["Target_Price"]:
                exit_reason = "TARGET_HIT"
            elif hold_days >= MAX_HOLD_DAYS:
                exit_reason = f"MAX_{MAX_HOLD_DAYS}_DAYS"

            if exit_reason:
                pnl     = round((current_price - row["Entry_Price"]) * row["Quantity"], 2)
                pnl_pct = round(((current_price - row["Entry_Price"]) / row["Entry_Price"]) * 100, 2)

                trades.at[idx, "Status"]       = "CLOSED"
                trades.at[idx, "Exit_Date"]    = today
                trades.at[idx, "Exit_Time"]    = datetime.now().strftime("%H:%M")
                #trades.at[idx, "Exit_Price"]   = current_price
                trades["Exit_Price"] = trades["Exit_Price"].astype(float)  # run once before loop
                trades.at[idx, "Exit_Price"] = float(current_price)        # explicit cast on assignment
                trades.at[idx, "Hold_Days"]    = hold_days
                trades["PnL"] = trades["PnL"].astype(float) 
                trades.at[idx, "PnL"]          = float(pnl)

                trades["PnL_Pct"] = trades["PnL_Pct"].astype(float) 
                trades.at[idx, "PnL_Pct"]      = float(pnl_pct)
                trades.at[idx, "Exit_Reason"]  = exit_reason

                emoji = "✅" if pnl >= 0 else "❌"
                log.info(f"{emoji} EXIT {symbol} | {exit_reason} | ₹{current_price} | P&L: ₹{pnl} ({pnl_pct}%)")

        return trades
    except Exception as e:
        print(e)

def is_fresh_signal(symbol: str, trades: pd.DataFrame, days: int = 3) -> bool:
    """Check if stock was already traded in last N days."""
    if trades.empty:
        return True
    cutoff = datetime.today() - timedelta(days=days)
    recent = trades[
        (trades["Symbol"] == symbol) &
        (pd.to_datetime(trades["Entry_Date"]) >= cutoff)
    ]
    return recent.empty
