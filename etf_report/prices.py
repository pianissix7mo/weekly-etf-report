"""Exchange-dated, unadjusted daily closing prices for ETF valuation.

Never accept yfinance fast_info.last_price without a dated trading session.
"""
from __future__ import annotations

import re
from functools import lru_cache
from threading import Lock

import exchange_calendars as calendars
import numpy as np

import pandas as pd

from etf_report.backup import FMP


def is_us_quote(symbol):
    return bool(re.fullmatch(r"[A-Z]{1,6}(?:-[A-Z])?", str(symbol).upper()))


# Each exchange calendar includes holidays and special/early closes.
_MARKETS = {
    ".TO": ("XTSE", 5),
    ".TW": ("XTAI", 10),
    ".KS": ("XKRX", 10),
    ".T": ("XTKS", 10),
    ".HK": ("XHKG", 10),
    ".AS": ("XAMS", 10),
    ".DE": ("XETR", 10),
    ".SW": ("XSWX", 10),
    ".PA": ("XPAR", 10),
    ".L": ("XLON", 10),
}

# exchange_calendars (notably KoreanHoliday._computed_holidays) mutates shared
# pandas Series state during calendar construction and is not thread-safe.
_CALENDAR_LOCK = Lock()
_CALENDAR_CACHE = {}


def _calendar(name, year):
    key = (name, year)
    cal = _CALENDAR_CACHE.get(key)
    if cal is not None:
        return cal
    with _CALENDAR_LOCK:
        cal = _CALENDAR_CACHE.get(key)
        if cal is None:
            cal = calendars.get_calendar(name, start=f"{year - 1}-01-01", end=f"{year + 1}-12-31")
            _CALENDAR_CACHE[key] = cal
        return cal


@lru_cache(maxsize=128)
def _recent_sessions(name, day):
    end = pd.Timestamp(day)
    return _calendar(name, end.year).schedule.loc[end - pd.Timedelta(days=21):end, "close"]


def expected_completed_session_date(symbol, now=None):
    """Date of the most recent completed session, including publication buffer."""
    name = str(symbol).upper().strip()
    market = next((spec for suffix, spec in _MARKETS.items() if name.endswith(suffix)), None)
    if market is None:
        if not is_us_quote(name) and name != "^VIX":
            return None
        market = ("XNYS", 5)
    calendar_name, buffer_minutes = market
    moment = pd.Timestamp.now(tz="UTC") if now is None else pd.Timestamp(now)
    calendar = _calendar(calendar_name, moment.year)
    local = moment.tz_localize(calendar.tz) if moment.tzinfo is None else moment.tz_convert(calendar.tz)
    closes = _recent_sessions(calendar_name, local.date())
    completed = closes[closes <= local - pd.Timedelta(minutes=buffer_minutes)]
    return completed.index[-1].strftime("%Y-%m-%d") if not completed.empty else None


def exchange_timezone_name(symbol, now=None):
    """Return the IANA exchange timezone name for symbols with a known calendar."""
    name = str(symbol).upper().strip()
    market = next((spec for suffix, spec in _MARKETS.items() if name.endswith(suffix)), None)
    if market is None:
        if not is_us_quote(name) and name != "^VIX":
            return None
        market = ("XNYS", 5)
    calendar_name, _ = market
    moment = pd.Timestamp.now(tz="UTC") if now is None else pd.Timestamp(now)
    return str(_calendar(calendar_name, moment.year).tz)


def prime_yfinance_tz_cache(symbols):
    """Pre-seed yfinance's local timezone cache so fresh runners avoid extra 1d chart lookups."""
    try:
        import yfinance as yf
        tz_cache = yf.cache.get_tz_cache()
    except Exception:
        return 0
    primed = 0
    for raw in symbols:
        symbol = str(raw or "").strip().upper()
        if not symbol:
            continue
        try:
            if tz_cache.lookup(symbol) is not None:
                continue
            tz_name = exchange_timezone_name(symbol)
            if tz_name:
                tz_cache.store(symbol, tz_name)
                primed += 1
        except Exception:
            continue
    return primed


def us_session_on_or_before(day):
    """Map a calendar date to its latest NYSE session (holidays/weekends roll back)."""
    return _recent_sessions("XNYS", pd.Timestamp(day).date()).index[-1].date()


def expected_us_close_date(now=None):
    """Backwards-compatible US session helper."""
    return expected_completed_session_date("NVDA", now=now)


def parse_dated_close(history, required=None):
    """Select the completed session's unadjusted Close, never a partial candle."""
    if history is None or history.empty:
        return None, None
    if isinstance(history.columns, pd.MultiIndex):
        columns = [c for c in history.columns if str(c[0]).lower() == "close"]
        if not columns:
            return None, None
        close = history[columns[0]]
    else:
        if "Close" not in history.columns:
            return None, None
        close = history["Close"]
    close = pd.to_numeric(close, errors="coerce").dropna()
    close = close[np.isfinite(close) & (close > 0)].sort_index()
    if required is not None:
        completed_rows = [
            idx for idx in close.index
            if pd.Timestamp(idx).strftime("%Y-%m-%d") == required
        ]
        if not completed_rows:
            return None, None
        if len(completed_rows) != 1:
            return None, None
        return float(close.loc[completed_rows[0]]), required
    if close.empty:
        return None, None
    session = pd.Timestamp(close.index[-1]).strftime("%Y-%m-%d")
    return float(close.iloc[-1]), session



def _expected_session_close_timestamp(symbol, required):
    """Return the exchange-local scheduled regular close timestamp for `required`, or None."""
    if not required:
        return None
    name = str(symbol).upper().strip()
    market = next((spec for suffix, spec in _MARKETS.items() if name.endswith(suffix)), None)
    if market is None:
        if not is_us_quote(name) and name != "^VIX":
            return None
        market = ("XNYS", 5)
    calendar_name, _ = market
    try:
        day = pd.Timestamp(required)
        cal = _calendar(calendar_name, day.year)
        if day not in cal.schedule.index:
            return None
        close_ts = cal.schedule.loc[day, "close"]
        return close_ts.tz_localize(cal.tz) if close_ts.tzinfo is None else close_ts.tz_convert(cal.tz)
    except Exception:
        return None


def _extract_history_column(history, col_name):
    target = col_name.lower()
    if isinstance(history.columns, pd.MultiIndex):
        columns = [c for c in history.columns if str(c[0]).lower() == target]
        return history[columns[0]] if columns else None
    for c in history.columns:
        if str(c).lower() == target:
            return history[c]
    return None


def parse_verified_metadata_close(symbol, history, meta, required):
    """Recover a verified post-close price from Yahoo chart metadata ONLY when:
    1) `history` has a candle dated `required` whose Close is NaN/missing (e.g., Yahoo's
       KRX/TSE midnight rollover glitch where OHLCV exists with Close=null), or no candle
       for `required` at all (yfinance drops rows whose OHLC are all null),
    2) `meta.symbol` matches `symbol`,
    3) `meta.regularMarketTime` is on `required` AND at/after the official exchange close,
    4) `meta.regularMarketPrice` is positive and within the candle's [Low, High] range,
       or, without a candle, within the metadata's own mandatory day range.
    """
    if not required or not isinstance(meta, dict) or history is None or history.empty:
        return None, None, None
    meta_symbol = meta.get("symbol")
    if not isinstance(meta_symbol, str) or meta_symbol.strip().upper() != str(symbol).strip().upper():
        return None, None, None
    raw_price = meta.get("regularMarketPrice")
    raw_time = meta.get("regularMarketTime")
    if isinstance(raw_price, bool) or not isinstance(raw_price, (int, float)):
        return None, None, None
    price = float(raw_price)
    if not np.isfinite(price) or price <= 0:
        return None, None, None
    if isinstance(raw_time, bool) or not isinstance(raw_time, (int, float)):
        return None, None, None

    scheduled_close = _expected_session_close_timestamp(symbol, required)
    if scheduled_close is None:
        return None, None, None
    try:
        rmt = pd.Timestamp(raw_time, unit="s", tz="UTC").tz_convert(scheduled_close.tz)
    except Exception:
        return None, None, None
    if rmt.strftime("%Y-%m-%d") != required or rmt < scheduled_close:
        return None, None, None

    matching_idx = [
        idx for idx in history.index
        if pd.Timestamp(idx).strftime("%Y-%m-%d") == required
    ]
    if not matching_idx:
        low, high = meta.get("regularMarketDayLow"), meta.get("regularMarketDayHigh")
        if any(isinstance(x, bool) or not isinstance(x, (int, float)) for x in (low, high)):
            return None, None, None
        if not (0 < low <= high and low * (1 - 1e-6) <= price <= high * (1 + 1e-6)):
            return None, None, None
        return price, required, "Yahoo daily chart metadata (post-close)"
    if len(matching_idx) != 1:
        return None, None, None
    bar_idx = matching_idx[0]

    close_col = _extract_history_column(history, "Close")
    if close_col is not None:
        bar_close = pd.to_numeric(pd.Series([close_col.loc[bar_idx]]), errors="coerce").iloc[0]
        if pd.notna(bar_close) and np.isfinite(bar_close) and bar_close > 0:
            return None, None, None

    low_col = _extract_history_column(history, "Low")
    high_col = _extract_history_column(history, "High")
    if low_col is not None and high_col is not None:
        bar_low = pd.to_numeric(pd.Series([low_col.loc[bar_idx]]), errors="coerce").iloc[0]
        bar_high = pd.to_numeric(pd.Series([high_col.loc[bar_idx]]), errors="coerce").iloc[0]
        if pd.notna(bar_low) and pd.notna(bar_high) and np.isfinite(bar_low) and np.isfinite(bar_high) and bar_low > 0 and bar_high >= bar_low:
            if not (bar_low * (1 - 1e-6) <= price <= bar_high * (1 + 1e-6)):
                return None, None, None

    return price, required, "Yahoo daily chart metadata (post-close)"


def describe_unverified_metadata(history, meta, required):
    """One-line diagnostic for why chart metadata could not supply the close."""
    if not isinstance(meta, dict):
        return "chart metadata: unavailable"
    try:
        stamp = pd.Timestamp(meta.get("regularMarketTime"), unit="s", tz="UTC").isoformat()
    except (TypeError, ValueError, OverflowError):
        stamp = "invalid"
    has_bar = history is not None and any(
        pd.Timestamp(idx).strftime("%Y-%m-%d") == required for idx in history.index)
    return (f"chart metadata rejected: time={stamp}, price={meta.get('regularMarketPrice')}, "
            f"day range={meta.get('regularMarketDayLow')}-{meta.get('regularMarketDayHigh')}, "
            f"candle={'present' if has_bar else 'absent'}")


def resolve_dated_close(symbol, history, required, meta=None):
    """Return a verified close, the observed session and provenance."""
    price, day = parse_dated_close(history, required=required)
    if price is not None and required is not None:
        return price, day, "Yahoo daily chart"
    if required is not None and meta is not None:
        meta_price, meta_day, meta_source = parse_verified_metadata_close(symbol, history, meta, required)
        if meta_price is not None:
            return meta_price, meta_day, meta_source
    _, observed = parse_dated_close(history)
    if required:
        price = FMP.close(symbol, required)
        if price is not None:
            return price, required, "FMP unadjusted end-of-day"
    # Preserve the observed date for the stale-quote gate without using the price.
    return None, observed, None


def fetch_dated_close(ticker, symbol, now=None):
    required = expected_completed_session_date(symbol, now=now)
    meta = None
    try:
        history = ticker.history(
            period="5d", interval="1d", auto_adjust=False, actions=False,
            raise_errors=True,
        )
        if hasattr(ticker, "get_history_metadata"):
            try:
                meta = ticker.get_history_metadata()
            except Exception:
                meta = None
    except Exception as error:
        print(f"Yahoo daily close {symbol}: {type(error).__name__}")
        history = None
    price, date, source = resolve_dated_close(symbol, history, required, meta=meta)
    if source:
        print(f"QUOTE {symbol}: session={date}, source={source}, retrieved={pd.Timestamp.now(tz='UTC').isoformat()}")
    return price, date
