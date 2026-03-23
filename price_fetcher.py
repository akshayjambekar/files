"""
price_fetcher.py
Fetches live prices and next day opening prices for NSE stocks.
"""

import yfinance as yf
import pandas as pd
from datetime import datetime, timedelta
import logging

log = logging.getLogger(__name__)


def get_live_price(symbol: str) -> float | None:
    """Get current live price for NSE symbol."""
    try:
        ticker = yf.Ticker(f"{symbol}.NS")
        data = ticker.history(period="1d", interval="1m")
        if not data.empty:
            price = round(data["Close"].iloc[-1], 2)
            log.info(f"   {symbol} live price: ₹{price}")
            return price
    except Exception as e:
        log.warning(f"   {symbol} live price fetch failed: {e}")
    return None


def get_closing_price(symbol: str) -> float | None:
    """Get today's closing price for NSE symbol."""
    try:
        ticker = yf.Ticker(f"{symbol}.NS")
        data = ticker.history(period="2d", interval="1d")
        if not data.empty:
            price = round(data["Close"].iloc[-1], 2)
            log.info(f"   {symbol} closing price: ₹{price}")
            return price
    except Exception as e:
        log.warning(f"   {symbol} closing price fetch failed: {e}")
    return None


def get_opening_price(symbol: str) -> float | None:
    """Get today's opening price (for next day entry check)."""
    try:
        ticker = yf.Ticker(f"{symbol}.NS")
        data = ticker.history(period="1d", interval="1m")
        if not data.empty:
            # First candle of the day = opening price
            today = datetime.today().date()
            today_data = data[data.index.date == today]
            if not today_data.empty:
                price = round(today_data["Open"].iloc[0], 2)
                log.info(f"   {symbol} opening price: ₹{price}")
                return price
    except Exception as e:
        log.warning(f"   {symbol} opening price fetch failed: {e}")
    return None


def get_multiple_prices(symbols: list, price_type: str = "live") -> dict:
    """
    Fetch prices for multiple symbols.
    price_type: 'live', 'close', 'open'
    Returns dict {symbol: price}
    """
    prices = {}
    for symbol in symbols:
        if price_type == "live":
            price = get_live_price(symbol)
        elif price_type == "close":
            price = get_closing_price(symbol)
        elif price_type == "open":
            price = get_opening_price(symbol)
        else:
            price = get_live_price(symbol)

        if price:
            prices[symbol] = price

    return prices


def get_adx_rsi(symbol: str) -> dict:
    """Fetch ADX and RSI for ranking purposes."""
    try:
        from ta.trend import ADXIndicator
        from ta.momentum import RSIIndicator

        ticker = yf.Ticker(f"{symbol}.NS")
        df = ticker.history(period="60d", interval="1d")

        if df.empty or len(df) < 20:
            return {"adx": 0, "rsi": 0, "vol_ratio": 0}

        # ADX
        adx_ind = ADXIndicator(
            high=df["High"], low=df["Low"],
            close=df["Close"], window=14
        )
        adx = round(adx_ind.adx().iloc[-1], 2)

        # RSI
        rsi_ind = RSIIndicator(close=df["Close"], window=14)
        rsi = round(rsi_ind.rsi().iloc[-1], 2)

        # Volume ratio
        vol_sma = df["Volume"].rolling(20).mean().iloc[-1]
        vol_ratio = round(df["Volume"].iloc[-1] / vol_sma, 2) if vol_sma > 0 else 0

        return {"adx": adx, "rsi": rsi, "vol_ratio": vol_ratio}

    except Exception as e:
        log.warning(f"{symbol} indicator fetch failed: {e}")
        return {"adx": 0, "rsi": 0, "vol_ratio": 0}
