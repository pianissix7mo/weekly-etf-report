"""Coverage-aware ETF figures, session-keyed history and year-boundary behaviour."""
import datetime as dt

import openpyxl
import pandas as pd
import pytest

import etf_analyst_report_complete as pipeline
from etf_report import prices
from etf_report.errors import HoldingsWeightInvalidError, SourceSchemaChangedError
from etf_report.tickers import map_to_yahoo_symbol

SESSION = "2026-12-22"


def _details(rows, etf="DRAM"):
    """rows: (ticker, weight, price, low, mean, high, median)."""
    df = pd.DataFrame([{
        **pipeline._empty_yahoo_row(t), "ETF": etf, "Name": t, "Weight": w * 100, "Current Price": p,
        "Price Date": SESSION if p else "2026-12-21",
        "Target Low": lo, "Target Mean": me, "Target High": hi, "Target Median": md,
        "Trailing PE": 20.0 if p else None, "Forward PE": 10.0 if p else None,
    } for t, w, p, lo, me, hi, md in rows])
    for column in pipeline.NUMERIC_YAHOO_COLUMNS:
        df[column] = pd.to_numeric(df[column], errors="coerce")
    return pipeline.calculate_returns(df)


@pytest.fixture
def fixed_session(monkeypatch):
    monkeypatch.setattr(pipeline, "expected_completed_session_date", lambda *_a, **_k: SESSION)
    monkeypatch.setattr(pipeline, "expected_us_close_date", lambda *_a: SESSION)
    monkeypatch.setattr(pipeline, "prime_yfinance_tz_cache", lambda *_: 0)
    monkeypatch.setattr(pipeline.yf, "Ticker", lambda *a, **k: object())
    monkeypatch.setattr(pipeline, "fetch_daily_prices", lambda *_: (
        50.0, SESSION, "Yahoo daily chart", pd.Series(dtype=float), None, ""))


def test_returns_average_covered_holdings_instead_of_zero_filling(fixed_session):
    df = _details([("MU", 0.6, 100, 90, 120, 150, None), ("NVDA", 0.2, 100, 90, 140, 150, 130),
                   ("005930.KS", 0.2, None, None, None, None, None)])
    summary = pipeline.summarize_etf(df, "DRAM")
    assert summary["Raw Mean Case Return"] == pytest.approx((0.6 * 0.2 + 0.2 * 0.4) / 0.8)
    # A missing median is excluded from the median's own denominator.
    assert summary["Raw Median Case Return"] == pytest.approx(0.3)
    assert summary["Covered Weight"] == pytest.approx(0.8)
    assert summary["Missing Quote Weight"] == pytest.approx(0.2)


def test_low_coverage_etf_shows_dashes_but_keeps_coverage(fixed_session):
    df = _details([("MU", 0.45, 100, 90, 120, 150, 118), ("005930.KS", 0.55, None, None, None, None, None)])
    row = pipeline.build_excel_summary_rows(pd.DataFrame([pipeline.summarize_etf(df, "DRAM")])).iloc[0]
    for column in ("Average", "Median", "WORST", "BEST", "worst price", "PE Ratio", "Forward PE"):
        assert pd.isna(row[column]), column
    assert row["reliable"] == pytest.approx(0.45)
    assert row["Current pr"] == 50.0


def test_small_missing_quote_block_hides_only_pe(fixed_session):
    df = _details([("MU", 0.94, 100, 90, 120, 150, 118), ("005930.KS", 0.06, None, None, None, None, None)], "CHAT")
    row = pipeline.build_excel_summary_rows(pd.DataFrame([pipeline.summarize_etf(df, "CHAT")])).iloc[0]
    assert row["Average"] == pytest.approx(0.2)
    assert pd.isna(row["Forward PE"])


def test_cash_funds_do_not_raise_partial_data_warnings(fixed_session):
    df = _details([("MU", 0.9, 100, 90, 120, 150, 118), ("AGPXX", 0.05, None, None, None, None, None),
                   ("005930.KS", 0.05, None, None, None, None, None)])
    assert [w["Ticker"] for w in pipeline.collect_missing_quote_warnings([df])] == ["005930.KS"]


@pytest.mark.parametrize(("raw", "expected"), [
    ("100 HK", "0100.HK"), ("700 HK", "0700.HK"), ("HKG:5", "0005.HK"), ("2513 HK", "2513.HK"),
    ("9988 HK", "9988.HK"), ("2330 TT", "2330.TW"), ("SHOP CN", "SHOP.TO"),
])
def test_hong_kong_codes_are_zero_padded(raw, expected):
    assert map_to_yahoo_symbol(raw) == expected


def test_history_is_keyed_by_session_and_old_holiday_rows_roll_back(tmp_path, monkeypatch):
    path = tmp_path / "history.xlsx"
    pd.DataFrame([
        {"Date": dt.date(2026, 11, 25), "ETF": "QQQ", "Forward PE": 16.5},
        {"Date": dt.date(2026, 11, 26), "ETF": "QQQ", "Forward PE": 99.0},  # Thanksgiving duplicate
        {"Date": dt.date(2026, 11, 21), "ETF": "QQQ", "Forward PE": 15.6},  # Saturday, Friday absent
        {"Date": dt.date(2026, 12, 24), "ETF": "QQQ", "Forward PE": 17.0},
    ]).to_excel(path, index=False)
    monkeypatch.setattr(pipeline, "expected_us_close_date", lambda: "2026-12-24")  # Christmas run
    out = pipeline.update_pe_history([{"ETF": "QQQ", "Forward PE": 17.1, "Missing Quote Weight": 0.0}], path)
    assert {str(d): v for d, v in zip(out["Date"], out["Forward PE"])} == {
        "2026-11-20": 15.6, "2026-11-25": 16.5, "2026-12-24": 17.1}


def test_dashboard_ignores_low_coverage_history(tmp_path):
    hist = pd.DataFrame({
        "Date": pd.to_datetime(["2026-12-17", "2026-12-18", "2026-12-21", "2026-12-22"]), "ETF": "DRAM",
        "PE Ratio": [11.0, 3.7, 8.9, 3.6], "Forward PE": [4.3, 3.0, 4.2, 2.9],
        "PE coverage": [0.44, 0.91, 0.38, 0.91], "Forward PE coverage": [0.44, 0.91, 0.38, 0.91],
        "Missing Quote Weight": [None, None, None, 0.05],
    })
    output = tmp_path / "dash.xlsx"
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        sheet = writer.book.add_worksheet("Summary")
        writer.sheets["Summary"] = sheet
        pipeline._write_summary_pe_history_data_and_charts(writer.book, sheet, writer, hist, 2)
    wb = openpyxl.load_workbook(output)
    assert [wb["PE_History_Data"].cell(r, 4).value for r in range(2, 6)] == [None, 3.0, None, None]
    dashboard = wb["Forward PE"]
    assert (dashboard["C11"].value, dashboard["J11"].value) == (3.0, 1)
    assert dashboard["K11"].value == "Last OK 2026-12-18"


@pytest.mark.parametrize("session", ["2026-12-31", "2027-01-04"])
def test_returns_follow_the_session_year_across_new_year(session):
    history = pd.Series([80.0, 100.0, 120.0, 126.0], index=pd.to_datetime(
        ["2024-12-31", "2025-12-31", "2026-12-31", "2027-01-04"]))
    ytd = pipeline.verified_adjusted_return("QQQ", history, session)
    prior = pipeline.verified_adjusted_return("QQQ", history, session, prior_year=True)
    expected = (0.20, 0.25) if session == "2026-12-31" else (0.05, 0.20)
    assert (ytd, prior) == (pytest.approx(expected[0]), pytest.approx(expected[1]))


def _meta(**changes):
    return {"symbol": "005930.KS", "regularMarketPrice": 193200.0,
            "regularMarketDayLow": 189200.0, "regularMarketDayHigh": 198700.0,
            "regularMarketTime": int(pd.Timestamp("2026-12-01 15:30:13", tz="Asia/Seoul").timestamp()), **changes}


@pytest.mark.parametrize(("changes", "accepted"), [
    ({}, True),
    ({"regularMarketDayLow": None}, False),
    ({"regularMarketPrice": 250000.0}, False),
    ({"regularMarketTime": int(pd.Timestamp("2026-12-01 14:00", tz="Asia/Seoul").timestamp())}, False),
    ({"regularMarketTime": int(pd.Timestamp("2026-12-02 08:30", tz="Asia/Seoul").timestamp())}, False),
])
def test_metadata_close_without_a_candle_needs_a_verified_day_range(monkeypatch, changes, accepted):
    monkeypatch.setattr(prices.FMP, "close", lambda *_: None)
    history = pd.DataFrame({"Close": [191700.0]}, index=[pd.Timestamp("2026-11-30", tz="Asia/Seoul")])
    price, day, _ = prices.resolve_dated_close("005930.KS", history, "2026-12-01", meta=_meta(**changes))
    assert (price, day) == ((193200.0, "2026-12-01") if accepted else (None, "2026-11-30"))


@pytest.mark.parametrize(("weights", "error"), [
    ([10.0] * 5, HoldingsWeightInvalidError), ([20.0] * 5, SourceSchemaChangedError)])
def test_truncated_xlk_feed_is_rejected(monkeypatch, weights, error):
    tickers = ["AAPL", "MSFT", "NVDA", "AVGO", "ORCL"]
    monkeypatch.setattr(pipeline, "pull_ssga_xlk", lambda: pd.DataFrame(
        {"Ticker": tickers, "Name": tickers, "Weight": weights}))
    with pytest.raises(error):
        pipeline.pull_issuer_holdings("XLK")


def test_every_etf_has_weight_limits():
    assert set(pipeline.HOLDINGS_WEIGHT_LIMITS) == set(pipeline.ETFS)
