"""Offline regression tests for Invesco DNG API parsing/fallback and pipeline optimizations."""
import json
from types import SimpleNamespace

import pandas as pd
import pytest

import etf_analyst_report_complete as pipeline
from etf_report import prices


def _make_invesco_rows(count=100, *, include_pct=True, pct_all_none=False, include_mv=True):
    rows = []
    # Distribute 99.90% across `count` synthetic equity tickers plus cash/futures/pending dividends.
    tickers = []
    for i in range(count):
        # Generate valid 3-4 letter alphabetic tickers: AAA, AAB, ...
        a = chr(ord("A") + (i // 26) % 26)
        b = chr(ord("A") + i % 26)
        tickers.append(f"X{a}{b}")

    eq_weight = 99.90 / count
    eq_mv = 1_000_000_000.0 / count
    for idx, sym in enumerate(tickers):
        row = {
            "ticker": sym,
            "issuerName": f"Company &amp; Co {idx}",
            "units": 1_000_000 + idx * 1000,
            "securityTypeCode": "COM",
            "currency": "USD",
        }
        if include_pct:
            row["percentageOfTotalNetAssets"] = None if pct_all_none else eq_weight
        if include_mv:
            row["marketValueBase"] = eq_mv
        rows.append(row)

    # Non-equity rows matching live Invesco CUSIP payloads (futures + contra-future cancel out).
    rows.extend([
        {
            "ticker": "ESZ6",
            "issuerName": "CME E-Mini S&amp;P 500 Index Future",
            "units": 88,
            "securityTypeCode": "IFUT",
            **({"percentageOfTotalNetAssets": None if pct_all_none else 0.16} if include_pct else {}),
            **({"marketValueBase": 1_600_000.0} if include_mv else {}),
        },
        {
            "ticker": "ESZ6_",
            "issuerName": "CONTRA FUTURE FUTURE DEC 18 26",
            "units": -88,
            "securityTypeCode": "SYN",
            **({"percentageOfTotalNetAssets": None if pct_all_none else -0.16} if include_pct else {}),
            **({"marketValueBase": -1_600_000.0} if include_mv else {}),
        },
        {
            "ticker": "USD",
            "issuerName": "CASH &amp; EQUIVALENTS",
            "units": 1_000_000.0,
            "securityTypeCode": "CURR",
            **({"percentageOfTotalNetAssets": None if pct_all_none else 0.10} if include_pct else {}),
            **({"marketValueBase": 1_000_000.0} if include_mv else {}),
        },
        {
            "ticker": "USDPDV",
            "issuerName": "USD Pending Dividends",
            "units": 0,
            "securityTypeCode": "CURR",
            **({"percentageOfTotalNetAssets": None} if include_pct else {}),
            **({"marketValueBase": 500_000.0} if include_mv else {}),
        },
    ])
    return rows


def test_invesco_parser_uses_official_weights_unescapes_names_and_maps_units_to_shares():
    rows = _make_invesco_rows(100, include_pct=True, include_mv=True)
    df = pipeline._inv_dataframe_from_rows(rows, "https://dng-api.invesco.com/holdings/fund")

    assert len(df) == 100
    assert df["Weight"].sum() == pytest.approx(99.90, abs=0.01)
    assert not pipeline._inv_is_derived_weight_df(df)
    assert "USDPDV" not in set(df["Ticker"])
    assert "USD" not in set(df["Ticker"])
    assert df["Name"].str.contains("&amp;").sum() == 0
    assert df["Name"].str.contains("Company & Co").all()
    assert df["Shares Held"].sum() > 100_000_000


def test_invesco_parser_never_treats_units_as_weight_when_percentages_and_mv_missing():
    # Reproduces the 2026-12-01 QQQ/SPMO failure where percentageOfTotalNetAssets was omitted
    # and the legacy heuristic fell back to share counts ("units"), yielding >100,000,000%.
    rows = _make_invesco_rows(100, include_pct=False, include_mv=False)
    df = pipeline._inv_dataframe_from_rows(rows, "https://dng-api.invesco.com/holdings/fund")
    assert df.empty


@pytest.mark.parametrize("case", ["omitted", "all_null"])
def test_invesco_parser_derives_weights_from_market_value_when_percentages_missing(case):
    rows = _make_invesco_rows(
        100,
        include_pct=(case == "all_null"),
        pct_all_none=(case == "all_null"),
        include_mv=True,
    )
    df = pipeline._inv_dataframe_from_rows(rows, "https://dng-api.invesco.com/holdings/fund")

    assert len(df) == 100
    assert "USDPDV" not in set(df["Ticker"])
    assert "USD" not in set(df["Ticker"])
    # Equity MV is 1,000,000,000 out of total fund MV 1,001,500,000 (~99.85%).
    assert df["Weight"].sum() == pytest.approx(1_000_000_000.0 / 1_001_500_000.0 * 100.0, abs=0.01)
    assert pipeline._inv_is_derived_weight_df(df)


def test_choose_best_invesco_prefers_official_weights_and_full_holdings():
    full_official = pipeline._inv_dataframe_from_rows(
        _make_invesco_rows(100, include_pct=True, include_mv=True),
        "https://dng-api.invesco.com/holdings/fund?full",
    )
    full_derived = pipeline._inv_dataframe_from_rows(
        _make_invesco_rows(100, include_pct=False, include_mv=True),
        "https://dng-api.invesco.com/holdings/fund?derived",
    )
    top10_initial = pipeline._inv_dataframe_from_rows(
        _make_invesco_rows(10, include_pct=True, include_mv=True),
        "https://dng-api.invesco.com/holdings/fund?loadType=initial",
    )

    chosen = pipeline._choose_best_invesco([top10_initial, full_derived, full_official], "QQQ")
    assert len(chosen) == 100
    assert not pipeline._inv_is_derived_weight_df(chosen)


def test_parse_file_bytes_skips_static_assets_and_parses_json_directly(monkeypatch):
    def fail_csv(*_args, **_kwargs):
        raise AssertionError("read_csv should not run on static assets or JSON payloads")

    monkeypatch.setattr(pipeline.pd, "read_csv", fail_csv)

    assert pipeline._parse_file_bytes(b"console.log('etf');", "application/javascript", "https://invesco.com/app.js") == []
    assert pipeline._parse_file_bytes(b"body{color:red}", "text/css", "https://invesco.com/style.css") == []
    assert pipeline._parse_file_bytes(b"\xff\xd8\xff", "image/jpeg", "https://invesco.com/banner.jpg") == []

    payload = json.dumps({"holdings": _make_invesco_rows(95)}).encode("utf-8")
    parsed = pipeline._parse_file_bytes(payload, "text/plain;charset=UTF-8", "https://dng-api.invesco.com/holdings/fund")
    assert len(parsed) == 1
    assert len(parsed[0]) == 95


def test_invesco_direct_api_prefers_official_secondary_over_derived_primary(monkeypatch):
    cusip_derived = json.dumps({"holdings": _make_invesco_rows(100, include_pct=False, include_mv=True)}).encode("utf-8")
    ticker_official = json.dumps({"holdings": _make_invesco_rows(100, include_pct=True, include_mv=False)}).encode("utf-8")
    calls = []

    def fake_fetch(url, timeout=20):
        calls.append(url)
        if "idType=cusip" in url:
            return 200, "application/json", cusip_derived
        return 200, "application/json", ticker_official

    monkeypatch.setattr(pipeline, "_fetch_invesco_api_bytes", fake_fetch)
    monkeypatch.setattr(pipeline.time, "sleep", lambda *_: None)

    df = pipeline._pull_invesco_direct_api("QQQ", attempts_per_url=2, retry_delay=0)
    assert len(df) == 100
    assert not pipeline._inv_is_derived_weight_df(df)
    assert len(calls) == 2


def test_invesco_direct_api_uses_market_value_fallback_when_all_endpoints_omit_pct(monkeypatch):
    cusip_derived = json.dumps({"holdings": _make_invesco_rows(100, include_pct=False, include_mv=True)}).encode("utf-8")
    ticker_missing = json.dumps({"holdings": _make_invesco_rows(100, include_pct=False, include_mv=False)}).encode("utf-8")

    def fake_fetch(url, timeout=20):
        if "idType=cusip" in url:
            return 200, "application/json", cusip_derived
        return 200, "application/json", ticker_missing

    monkeypatch.setattr(pipeline, "_fetch_invesco_api_bytes", fake_fetch)
    monkeypatch.setattr(pipeline.time, "sleep", lambda *_: None)

    df = pipeline._pull_invesco_direct_api("QQQ", attempts_per_url=1, retry_delay=0)
    assert len(df) == 100
    assert 95.0 <= df["Weight"].sum() <= 105.0
    assert pipeline._inv_is_derived_weight_df(df)


def test_pull_invesco_holdings_falls_back_to_playwright_when_direct_api_fails(monkeypatch):
    monkeypatch.setattr(pipeline, "_pull_invesco_direct_api", lambda etf: (_ for _ in ()).throw(RuntimeError("api down")))
    monkeypatch.setattr(pipeline.time, "sleep", lambda *_: None)

    expected = pd.DataFrame({"Ticker": ["AAPL"], "Name": ["Apple Inc"], "Weight": [100.0]})
    calls = []

    def fake_page(etf, headless=True):
        calls.append((etf, headless))
        return expected

    monkeypatch.setattr(pipeline, "pull_invesco_official_page_holdings", fake_page)
    out = pipeline.pull_invesco_holdings("SPMO", headless=True)
    assert calls == [("SPMO", True)]
    assert out.equals(expected)


def test_exchange_timezone_name_and_tz_cache_priming(monkeypatch):
    assert prices.exchange_timezone_name("AAPL") == "America/New_York"
    assert prices.exchange_timezone_name("^VIX") == "America/New_York"
    assert prices.exchange_timezone_name("TECH.TO") == "America/Toronto"
    assert prices.exchange_timezone_name("005930.KS") == "Asia/Seoul"
    assert prices.exchange_timezone_name("2454.TW") == "Asia/Taipei"
    assert prices.exchange_timezone_name("UNKNOWN_CODE_999") is None

    store = {"MSFT": "America/New_York"}

    class FakeTzCache:
        def lookup(self, key):
            return store.get(key)

        def store(self, key, value):
            store[key] = value

    import yfinance as yf
    monkeypatch.setattr(yf.cache, "get_tz_cache", lambda: FakeTzCache())

    primed = prices.prime_yfinance_tz_cache(["AAPL", "MSFT", "005930.KS", "UNKNOWN_CODE_999"])
    assert primed == 2
    assert store == {
        "MSFT": "America/New_York",
        "AAPL": "America/New_York",
        "005930.KS": "Asia/Seoul",
    }


def test_roundhill_fast_html_path_avoids_slow_subprocess_fallback(monkeypatch):
    # Static requests returns page with empty holdings table; fast Playwright path returns populated table.
    empty_html = "<html><body><table><tr><th>Name</th><th>Ticker</th><th>Weight</th></tr></table></body></html>"
    rows = "".join(
        f"<tr><td>Company {t}</td><td>{t}</td><td>{100.0 / 7:.2f}%</td></tr>"
        for t in ("AAPL", "MSFT", "GOOGL", "AMZN", "META", "NVDA", "TSLA")
    )
    populated_html = f"<html><body><table><tr><th>Name</th><th>Ticker</th><th>Weight</th></tr>{rows}</table></body></html>"

    monkeypatch.setattr(pipeline, "requests_get", lambda _url: SimpleNamespace(text=empty_html))
    monkeypatch.setattr(pipeline, "_fetch_roundhill_fast_html", lambda _url: populated_html)
    monkeypatch.setattr(
        pipeline,
        "fetch_rendered_artifacts",
        lambda *_args, **_kwargs: (_ for _ in ()).throw(AssertionError("slow fallback should not be called")),
    )

    raw = pipeline.pull_roundhill_issuer_page("MAGS")
    norm = pipeline.normalize_holdings(raw, "MAGS")
    assert len(norm) == 7
    assert norm["Weight"].sum() == pytest.approx(100.0, abs=0.1)


def _krx_nan_close_history():
    return pd.DataFrame(
        {
            "Open": [182500.0, 194100.0],
            "High": [191700.0, 198700.0],
            "Low": [181200.0, 189200.0],
            "Close": [191700.0, float("nan")],
            "Adj Close": [191700.0, float("nan")],
        },
        index=pd.DatetimeIndex(
            [pd.Timestamp("2026-11-30", tz="Asia/Seoul"), pd.Timestamp("2026-12-01", tz="Asia/Seoul")]
        ),
    )


def test_verified_metadata_close_recovers_krx_post_close_when_candle_close_is_nan():
    hist = _krx_nan_close_history()
    post_close_epoch = int(pd.Timestamp("2026-12-01 15:30:13", tz="Asia/Seoul").timestamp())
    meta = {
        "symbol": "005930.KS",
        "regularMarketPrice": 193200.0,
        "regularMarketTime": post_close_epoch,
    }
    price, day, source = prices.resolve_dated_close("005930.KS", hist, "2026-12-01", meta=meta)
    assert price == pytest.approx(193200.0)
    assert day == "2026-12-01"
    assert source == "Yahoo daily chart metadata (post-close)"


@pytest.mark.parametrize("bad_case", ["intraday", "wrong_day", "wrong_symbol", "out_of_range"])
def test_verified_metadata_close_rejects_unverified_or_intraday_meta(monkeypatch, bad_case):
    monkeypatch.setattr(prices.FMP, "close", lambda *_: None)
    hist = _krx_nan_close_history()
    meta = {
        "symbol": "005930.KS",
        "regularMarketPrice": 193200.0,
        "regularMarketTime": int(pd.Timestamp("2026-12-01 15:30:13", tz="Asia/Seoul").timestamp()),
    }
    if bad_case == "intraday":
        meta["regularMarketTime"] = int(pd.Timestamp("2026-12-01 14:00:00", tz="Asia/Seoul").timestamp())
    elif bad_case == "wrong_day":
        meta["regularMarketTime"] = int(pd.Timestamp("2026-11-30 15:30:13", tz="Asia/Seoul").timestamp())
    elif bad_case == "wrong_symbol":
        meta["symbol"] = "000660.KS"
    elif bad_case == "out_of_range":
        meta["regularMarketPrice"] = 250000.0

    price, observed, source = prices.resolve_dated_close("005930.KS", hist, "2026-12-01", meta=meta)
    assert price is None
    assert observed == "2026-11-30"
    assert source is None


@pytest.mark.parametrize("prev_adjusted_matches", [True, False])
def test_fetch_daily_prices_recovers_metadata_close_and_guards_adjusted_append(monkeypatch, prev_adjusted_matches):
    hist = _krx_nan_close_history()
    if not prev_adjusted_matches:
        hist.iloc[0, hist.columns.get_loc("Adj Close")] = 180000.0

    meta = {
        "symbol": "005930.KS",
        "regularMarketPrice": 193200.0,
        "regularMarketTime": int(pd.Timestamp("2026-12-01 15:30:13", tz="Asia/Seoul").timestamp()),
    }

    class FakeTicker:
        def history(self, **_kwargs):
            return hist.copy()

        def get_history_metadata(self):
            return meta

    monkeypatch.setattr(pipeline.FMP, "adjusted_history", lambda *_: pd.Series(dtype=float))
    close, day, source, adjusted, _, _ = pipeline.fetch_daily_prices("005930.KS", FakeTicker(), "2026-12-01")
    assert (close, day, source) == (193200.0, "2026-12-01", "Yahoo daily chart metadata (post-close)")
    assert (pd.Timestamp("2026-12-01") in adjusted) is prev_adjusted_matches


def test_dram_relaxed_quality_thresholds_allow_partial_coverage_but_block_stale_and_collapse(monkeypatch):
    from etf_report.errors import ReportIncompleteError

    monkeypatch.setattr(pipeline, "expected_completed_session_date", lambda *_: "2026-12-01")
    partial_df = pd.DataFrame({
        "ETF": ["DRAM", "DRAM"],
        "Yahoo Ticker": ["MU", "005930.KS"],
        "Weight Decimal": [0.38, 0.62],
        "Current Price": [100.0, None],
        "Price Date": ["2026-12-01", "2026-11-30"],
        "Target Low": [90.0, None],
        "Target Mean": [120.0, None],
        "Target High": [150.0, None],
    })
    partial_summary = {"Covered Weight": 0.38, "PE Coverage Weight": 0.38, "Forward PE Coverage Weight": 0.38}

    # DRAM allows 38% coverage (>= 25% relaxed floor), while QQQ remains strict (>= 90%).
    pipeline.validate_yahoo_data_quality(partial_df, partial_summary, "DRAM")
    with pytest.raises(ReportIncompleteError, match="price coverage 38.0% < 90%"):
        pipeline.validate_yahoo_data_quality(partial_df, partial_summary, "QQQ")

    # Complete collapse (< 25%) still fails closed even for DRAM.
    collapsed_df = partial_df.copy()
    collapsed_df["Weight Decimal"] = [0.15, 0.85]
    collapsed_summary = {"Covered Weight": 0.15, "PE Coverage Weight": 0.15, "Forward PE Coverage Weight": 0.15}
    with pytest.raises(ReportIncompleteError, match="price coverage 15.0% < 25%"):
        pipeline.validate_yahoo_data_quality(collapsed_df, collapsed_summary, "DRAM")


def test_exchange_calendar_lookup_is_thread_safe_for_concurrent_krx_workers():
    from concurrent.futures import ThreadPoolExecutor

    prices._CALENDAR_CACHE.pop(("XKRX", 2025), None)
    prices._recent_sessions.cache_clear()

    def lookup(symbol):
        return prices.expected_completed_session_date(symbol, now="2025-12-31 23:00")

    with ThreadPoolExecutor(max_workers=2) as pool:
        results = list(pool.map(lookup, ["000660.KS", "005930.KS"]))
    assert results == ["2025-12-30", "2025-12-30"]


