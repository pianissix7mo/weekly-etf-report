
# ============================================================
# ETF HOLDINGS + YAHOO ANALYST TARGET XLSX REPORT
# Clean complete version
# ============================================================

from __future__ import annotations

import html as html_lib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from io import BytesIO, StringIO
from pathlib import Path
from urllib.parse import urljoin, urlparse

import numpy as np
import pandas as pd
import requests
import yfinance as yf
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore")

# ============================================================
# SETTINGS
# ============================================================

from etf_report.backup import FMP
from etf_report.delivery import MANIFEST_NAME, write_delivery_manifest
from etf_report.yahoo import YAHOO_SESSION, YahooRequestError, fetch_quote_summary, yahoo_number
from etf_report.analytics import (
    calculate_returns,
    weighted_forward_pe,
    weighted_harmonic_pe,
)
from etf_report.config import (
    AUTO_INSTALL_PLAYWRIGHT_IF_MISSING,
    ETFS,
    ETF_CONFIG,
    HEADERS,
    HOLDINGS_WEIGHT_LIMITS,
    ID_COLS,
    INCLUDE_CASH_FUTURES_SWAPS,
    INVESCO_HOLDINGS_API_URLS,
    INVESCO_OFFICIAL_PAGE_URLS,
    MAX_MISSING_QUOTE_WEIGHT,
    MIN_REPORTED_COVERAGE,
    NAME_COLS,
    OUTPUT_DIR,
    PLAYWRIGHT_TIMEOUT_SECONDS,
    SHARES_COLS,
    TICKER_COLS,
    YAHOO_MAX_WORKERS,
    YAHOO_RETRY_MISSING_GROWTH,
)
from etf_report.errors import (
    HoldingsWeightInvalidError,
    ReportIncompleteError,
    SourceSchemaChangedError,
)
from etf_report.tickers import is_plausible_yahoo_symbol, looks_like_bad_row, map_name_to_yahoo, map_to_yahoo_symbol
from etf_report.prices import (
    describe_unverified_metadata,
    expected_completed_session_date,
    expected_us_close_date,
    fetch_dated_close,
    is_us_quote,
    parse_dated_close,
    prime_yfinance_tz_cache,
    resolve_dated_close,
    us_session_on_or_before,
)
from etf_report.target_quality import (
    CORE_TARGET_TICKERS,
    complete_target_trio,
    fill_from_quote_summary,
    clean_target_fields,
    positive_float,
)

OUTPUT_DIR.mkdir(exist_ok=True)

# ============================================================
# HELPERS
# ============================================================

def clean_col(c):
    return re.sub(r"\s+", " ", str(c).strip())


def make_unique_columns(cols):
    seen, out = {}, []
    for c in cols:
        if isinstance(c, tuple):
            c = " ".join(str(x) for x in c if str(x) != "nan")
        c = clean_col(c)
        if not c or c.lower() == "nan":
            c = "Column"
        if c in seen:
            seen[c] += 1
            out.append(f"{c}.{seen[c]}")
        else:
            seen[c] = 0
            out.append(c)
    return out


def first_series(df, col):
    x = df[col]
    return x.iloc[:, 0] if isinstance(x, pd.DataFrame) else x


def find_col(df, candidates, contains=None):
    lower_map = {clean_col(c).lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    if contains:
        for c in df.columns:
            lc = clean_col(c).lower()
            if any(x.lower() in lc for x in contains):
                return c
    return None


def parse_num(x):
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    s = str(x).strip()
    if not s:
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = s.replace(",", "").replace("%", "").replace("$", "").replace("−", "-").replace("—", "").replace("(", "").replace(")", "").replace("x", "").strip()
    if s.lower() in ["", "-", "--", "nan", "none", "n/a", "na", "null"]:
        return None
    try:
        v = float(s)
        return -v if neg else v
    except Exception:
        return None


def safe_float_value(x):
    try:
        if isinstance(x, pd.Series):
            x = x.dropna()
            if x.empty:
                return None
            x = x.iloc[0]
        if isinstance(x, (list, tuple)):
            if not x:
                return None
            x = x[0]
        return parse_num(x)
    except Exception:
        return None


def normalize_growth_rate(x):
    if x is None:
        return None
    has_percent_sign = isinstance(x, str) and "%" in x
    v = safe_float_value(x)
    if v is None:
        return None
    return v / 100.0 if has_percent_sign else v


def requests_get(url):
    r = requests.get(url, headers=HEADERS, timeout=45)
    r.raise_for_status()
    return r


def find_weight_col_strict(df):
    bad_terms = ["market value", "notional", "net asset value", "total net assets", "shares", "quantity", "price", "nav", "identifier", "figi", "cusip", "isin", "sedol"]
    preferred = ["% of Net Assets", "% of Net Asset", "% of Net Assets (%)", "ETF Weight", "Holding Percent", "Holding %", "Weight", "Weight (%)", "Weight %", "% Weight", "% of Fund", "% of Assets", "Portfolio Weight", "Fund Weight", "Holding Weight", "Allocation"]
    lower_map = {clean_col(c).lower(): c for c in df.columns}
    for name in preferred:
        if name.lower() in lower_map:
            return lower_map[name.lower()]
    for c in df.columns:
        lc = clean_col(c).lower()
        if any(b in lc for b in bad_terms):
            continue
        if "%" in lc and any(k in lc for k in ["asset", "weight", "fund", "portfolio", "allocation"]):
            return c
    for c in df.columns:
        lc = clean_col(c).lower()
        if any(b in lc for b in bad_terms):
            continue
        if any(k in lc for k in ["weight", "percent", "allocation"]):
            return c
    return None


def find_table_in_excel_raw(raw):
    header_row = None
    for i in range(min(160, len(raw))):
        txt = " ".join(raw.iloc[i].dropna().astype(str).str.lower().tolist())
        score = 0
        if "ticker" in txt or "symbol" in txt:
            score += 1
        if any(x in txt for x in ["name", "security", "holding", "company"]):
            score += 1
        if any(x in txt for x in ["weight", "% of", "net assets", "holding percent", "allocation"]):
            score += 1
        if score >= 2:
            header_row = i
            break
    if header_row is None:
        return None
    df = raw.iloc[header_row + 1:].copy()
    df.columns = [clean_col(c) for c in raw.iloc[header_row].tolist()]
    return df.dropna(how="all")


def read_any_file_to_tables(content_bytes):
    dfs = []
    try:
        xls = pd.ExcelFile(BytesIO(content_bytes))
        for sheet in xls.sheet_names:
            raw = pd.read_excel(BytesIO(content_bytes), sheet_name=sheet, header=None)
            df = find_table_in_excel_raw(raw)
            if df is not None and not df.empty:
                dfs.append(df)
    except Exception:
        pass
    try:
        text = content_bytes.decode("utf-8-sig", errors="ignore")
        for sep in [",", "\t", "|"]:
            for skip in range(0, 35):
                try:
                    df = pd.read_csv(StringIO(text), sep=sep, skiprows=skip, dtype=str, low_memory=False)
                    if df.shape[1] >= 3 and len(df) > 0:
                        dfs.append(df)
                except Exception:
                    pass
    except Exception:
        pass
    try:
        text = content_bytes.decode("utf-8", errors="ignore")
        for df in pd.read_html(StringIO(text)):
            if df.shape[1] >= 3:
                dfs.append(df)
    except Exception:
        pass
    return dfs


def choose_best_holdings_table(dfs):
    best, best_score = None, -1
    for df in dfs:
        if df is None:
            continue
        df = df.copy().dropna(how="all")
        if df.empty or df.shape[1] < 3:
            continue
        df.columns = make_unique_columns(df.columns)
        ticker_col = find_col(df, TICKER_COLS, contains=["ticker", "symbol"])
        name_col = find_col(df, NAME_COLS, contains=["name", "security", "holding", "description", "company"])
        weight_col = find_weight_col_strict(df)
        score = (4 if ticker_col else 0) + (3 if name_col else 0) + (5 if weight_col else 0) + min(len(df), 500) / 100
        if weight_col and any(x in clean_col(weight_col).lower() for x in ["% of net assets", "etf weight", "holding percent", "allocation"]):
            score += 5
        if score > best_score:
            best, best_score = df, score
    if best is None:
        raise SourceSchemaChangedError("Could not identify holdings table.")
    return best

# ============================================================
# TICKER NORMALIZATION
# Pure ticker mapping helpers live in etf_report.tickers.
# ============================================================

def normalize_holdings(raw_df, etf):
    df = raw_df.copy().dropna(how="all")
    df.columns = make_unique_columns(df.columns)
    if df.empty:
        raise SourceSchemaChangedError(f"{etf}: issuer holdings table is empty.")
    ticker_col = find_col(df, TICKER_COLS, contains=["ticker", "symbol"])
    name_col = find_col(df, NAME_COLS, contains=["name", "security", "holding", "description", "company"])
    weight_col = find_weight_col_strict(df)
    shares_col = find_col(df, SHARES_COLS, contains=["shares", "quantity"])
    id_col = find_col(df, ID_COLS, contains=["cusip", "isin", "sedol", "identifier", "figi"])
    if weight_col is None:
        raise SourceSchemaChangedError(f"{etf}: could not find real weight column. Columns={list(df.columns)}")
    out = pd.DataFrame()
    out["Raw Ticker"] = first_series(df, ticker_col).astype(str).str.strip() if ticker_col else ""
    out["Name"] = first_series(df, name_col).astype(str).str.strip() if name_col else ""
    out["Weight"] = first_series(df, weight_col).map(parse_num)
    out["Shares Held"] = first_series(df, shares_col).map(parse_num) if shares_col else None
    out["Identifier"] = first_series(df, id_col).astype(str).str.strip() if id_col else ""
    out["ETF"] = etf
    out = out.dropna(subset=["Weight"])
    if out.empty:
        raise SourceSchemaChangedError(f"{etf}: no usable holdings rows after parsing issuer table.")
    if out["Weight"].abs().max() <= 1.5:
        out["Weight"] *= 100
    out["Yahoo Ticker"] = out.apply(lambda r: map_to_yahoo_symbol(r["Raw Ticker"], r["Name"], r["Identifier"]), axis=1)
    if not INCLUDE_CASH_FUTURES_SWAPS:
        combined = out["Raw Ticker"].fillna("").astype(str) + " " + out["Name"].fillna("").astype(str) + " " + out["Identifier"].fillna("").astype(str)
        out = out[~combined.map(looks_like_bad_row)]
    out = out[out["Yahoo Ticker"].notna()]
    out = out[out["Yahoo Ticker"].astype(str).str.strip() != ""]
    out = out[out["Weight"].abs() > 0.000001]
    if out.empty:
        raise SourceSchemaChangedError(f"{etf}: no equity holdings remained after cleaning.")
    return (out.groupby(["ETF", "Yahoo Ticker"], dropna=False)
        .agg({
            "Raw Ticker": lambda x: "; ".join(sorted(set(map(str, x))))[:300],
            "Name": lambda x: "; ".join(sorted(set(map(str, x)))[:8])[:500],
            "Weight": "sum", "Shares Held": "sum",
            "Identifier": lambda x: "; ".join(sorted(set(map(str, x)))[:8])[:300],
        }).reset_index().sort_values("Weight", ascending=False).reset_index(drop=True))


def sanity_check_weight_total(holdings, etf, low=70, high=130):
    total = holdings["Weight"].sum()
    if total < low or total > high:
        raise HoldingsWeightInvalidError(f"{etf}: parsed weight total looks wrong: {total:.2f}%.")
    return total

# ============================================================
# PLAYWRIGHT / DYNAMIC PAGE HELPERS
# ============================================================

def ensure_playwright_available():
    try:
        import playwright  # noqa
        return
    except Exception:
        pass
    if not AUTO_INSTALL_PLAYWRIGHT_IF_MISSING:
        raise RuntimeError("Playwright is required. Run: pip install playwright && python -m playwright install chromium")
    print("Playwright not found. Installing playwright + chromium browser...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "playwright"])
    subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])


def fetch_rendered_artifacts(url, click_texts=None, download_texts=None, wait_seconds=8):
    ensure_playwright_available()
    click_texts = click_texts or []
    download_texts = download_texts or []
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        script_path, html_path, text_path, meta_path, download_path = td / "render_page.py", td / "page.html", td / "page.txt", td / "meta.json", td / "download.bin"
        script_code = r"""
import json, sys
from pathlib import Path
from playwright.sync_api import sync_playwright
url, html_path, text_path, meta_path, download_path = sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3]), Path(sys.argv[4]), Path(sys.argv[5])
click_texts, download_texts, wait_seconds = json.loads(sys.argv[6]), json.loads(sys.argv[7]), float(sys.argv[8])
meta = {"downloaded": False, "download_name": None, "errors": []}
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    context = browser.new_context(user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124.0.0.0 Safari/537.36", locale="en-US", viewport={"width":1500,"height":1200}, accept_downloads=True)
    page = context.new_page()
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    for txt in ["I agree", "Accept & Continue", "Accept and Continue", "Accept All", "Accept all", "Accept", "Agree", "Close important disclosure", "Close", "No Thanks"]:
        try:
            loc = page.get_by_text(txt, exact=False).first
            if loc.count() > 0:
                loc.click(timeout=2500); page.wait_for_timeout(700)
        except Exception: pass
    for _ in range(5):
        try:
            page.evaluate("window.scrollBy(0, Math.floor(document.body.scrollHeight / 5));"); page.wait_for_timeout(900)
        except Exception: pass
    for txt in click_texts:
        try:
            loc = page.get_by_text(txt, exact=False).first
            if loc.count() > 0:
                loc.click(timeout=3500); page.wait_for_timeout(1200)
        except Exception as e: meta["errors"].append(f"click {txt}: {e}")
    for _ in range(4):
        try:
            page.evaluate("window.scrollBy(0, Math.floor(document.body.scrollHeight / 4));"); page.wait_for_timeout(900)
        except Exception: pass
    for txt in download_texts:
        if meta["downloaded"]: break
        try:
            loc = page.get_by_text(txt, exact=False).first
            if loc.count() > 0:
                with page.expect_download(timeout=6000) as download_info:
                    loc.click(timeout=3500)
                dl = download_info.value; dl.save_as(str(download_path)); meta["downloaded"] = True; meta["download_name"] = dl.suggested_filename
        except Exception as e: meta["errors"].append(f"download {txt}: {e}")
    page.wait_for_timeout(int(wait_seconds * 1000))
    html_path.write_text(page.content(), encoding="utf-8")
    try: text_path.write_text(page.locator("body").inner_text(timeout=5000), encoding="utf-8")
    except Exception as e: meta["errors"].append(f"write text: {e}")
    browser.close()
meta_path.write_text(json.dumps(meta), encoding="utf-8")
"""
        script_path.write_text(script_code, encoding="utf-8")
        cmd = [sys.executable, str(script_path), url, str(html_path), str(text_path), str(meta_path), str(download_path), json.dumps(click_texts), json.dumps(download_texts), str(wait_seconds)]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=PLAYWRIGHT_TIMEOUT_SECONDS)
        if proc.returncode != 0:
            raise RuntimeError(f"Playwright render failed.\nSTDOUT:\n{proc.stdout[:2000]}\nSTDERR:\n{proc.stderr[:4000]}")
        meta = json.loads(meta_path.read_text(encoding="utf-8")) if meta_path.exists() else {}
        return {
            "html": html_path.read_text(encoding="utf-8") if html_path.exists() else "",
            "text": text_path.read_text(encoding="utf-8") if text_path.exists() else "",
            "download_bytes": download_path.read_bytes() if download_path.exists() and download_path.stat().st_size > 0 else None,
            "download_name": meta.get("download_name"),
            "errors": meta.get("errors", []),
        }


def try_tables_from_html_for_candidate(html, etf, validator):
    errors = []
    try:
        tables = pd.read_html(StringIO(html))
    except Exception as e:
        raise ValueError(f"No HTML tables found for {etf}: {e}")
    for df in tables:
        try:
            df = df.copy(); df.columns = make_unique_columns(df.columns)
            return validator(df, f"{etf} rendered HTML table")
        except Exception as e:
            errors.append(repr(e))
    raise ValueError(f"No valid {etf} holdings table from rendered HTML. " + " | ".join(errors[:8]))

# ============================================================
# INVESCO OFFICIAL HOLDINGS API & PAGE FALLBACK FOR QQQ/SPMO
# ============================================================

_INV_NON_WEIGHT_TERMS = (
    "market value", "marketvalue", "notional", "shares", "share/",
    "units", "quantity", "price", "nav", "coupon", "cusip", "isin",
    "sedol", "maturity", "expiry", "date", "rating", "code",
)
_INV_SKIP_ASSET_EXTS = (
    ".js", ".css", ".png", ".jpg", ".jpeg", ".gif", ".svg",
    ".woff", ".woff2", ".ico", ".map", ".webp", ".mp4", ".webm",
)
_INV_NON_EQUITY_SECURITY_CODES = {"CURR", "CURRCOL", "SYN", "UCURR"}
_INV_DERIVED_WEIGHT_MARKER = "[derived from "


def _inv_min_rows(etf):
    return 90 if str(etf).upper() == "QQQ" else 80


def _inv_normalize_ticker(x):
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception: pass
    s = str(x).strip().upper().replace(" EQUITY", "").replace(" COMMON STOCK", "").replace("/", ".")
    s = re.sub(r"\s+", "", s)
    if s in {"COMPANY", "ALLOCATION", "HIGH", "LOW", "HOLDINGS", "TOTAL", "WEIGHT", "DATE", "ASOF", "VIEW", "ALL", "REFRESH", "UNABLE", "LOAD", "DATA", "CASH", "USD", "NAV", "INDEX", "FUND"}:
        return None
    return s.replace("-", ".") if re.fullmatch(r"[A-Z]{1,6}(?:[.\-][A-Z])?", s) else None


def _inv_looks_like_company_name(x):
    if x is None:
        return False
    try:
        if pd.isna(x): return False
    except Exception: pass
    s = html_lib.unescape(str(x)).strip()
    if len(s) < 2 or _inv_normalize_ticker(s):
        return False
    low = s.lower()
    return not any(b in low for b in ["allocation", "holdings", "unable to load", "refresh", "view all", "as of", "company", "high", "low", "sort", "fund holdings", "market value", "shares", "ticker", "weight", "download"])


def _inv_dataframe_from_rows(rows, source):
    if not rows:
        return pd.DataFrame()
    raw = pd.DataFrame(rows)
    if raw.empty:
        return pd.DataFrame()
    raw.columns = make_unique_columns(raw.columns)
    ticker_col = name_col = weight_col = shares_col = market_value_col = sec_type_col = None
    for c in raw.columns:
        lc = str(c).lower().strip()
        if ticker_col is None and any(x == lc or x in lc for x in ["ticker", "symbol", "trading symbol", "local ticker", "security ticker"]):
            if not any(b in lc for b in ["cusip", "isin", "sedol", "currency"]):
                ticker_col = c
        if name_col is None and any(x == lc or x in lc for x in ["issuername", "company name", "company", "holding name", "holding", "security name", "description", "issuer", "name", "security"]):
            if not any(b in lc for b in ["currency", "securitytype", "sector", "code"]):
                name_col = c
        if weight_col is None and any(x == lc or x in lc for x in ["percentageoftotalnetassets", "weight", "allocation", "alloc", "percentage", "percent", "%", "% of fund", "% of assets", "% of net assets", "% tna", "portfolio weight"]):
            if not any(b in lc for b in _INV_NON_WEIGHT_TERMS):
                weight_col = c
        if shares_col is None and any(x == lc or x in lc for x in ["shares", "share/ par", "quantity", "units"]):
            shares_col = c
        if market_value_col is None and any(x == lc or x in lc for x in ["marketvaluebase", "market value", "marketvalue"]):
            market_value_col = c
        if sec_type_col is None and lc == "securitytypecode":
            sec_type_col = c

    if ticker_col is None:
        for c in raw.columns:
            sample = raw[c].dropna().astype(str).head(30).map(_inv_normalize_ticker)
            if len(sample) and sample.notna().mean() > 0.5:
                ticker_col = c
                break
    if ticker_col is None:
        return pd.DataFrame()

    weight_series = None
    weight_derived_from_mv = False
    resolved_source = source

    # 1) Primary: explicit official percentage weight column with actual numeric values.
    if weight_col is not None:
        parsed_w = raw[weight_col].map(parse_num)
        if parsed_w.notna().sum() > 0:
            weight_series = parsed_w

    # 2) Fallback: derive percentage weight from marketValueBase / total fund market value
    #    when Invesco's API transiently omits percentageOfTotalNetAssets during overnight refresh.
    if weight_series is None and market_value_col is not None:
        mv = raw[market_value_col].map(parse_num)
        mv_non_null = mv.dropna()
        mv_total = float(mv_non_null.sum()) if not mv_non_null.empty else 0.0
        if mv_total > 0 and int((mv_non_null > 0).sum()) >= 5:
            weight_series = (mv / mv_total) * 100.0
            weight_derived_from_mv = True
            resolved_source = f"{source} {_INV_DERIVED_WEIGHT_MARKER}{market_value_col}]"

    # 3) HTML table fallback ONLY when cells explicitly contain "%" signs.
    #    Never fall back to unlabeled raw numeric columns such as share counts ("units").
    if weight_series is None:
        best_col, best_pct_frac = None, 0.0
        for c in raw.columns:
            if c in (ticker_col, name_col):
                continue
            lc = str(c).lower().strip()
            if any(b in lc for b in _INV_NON_WEIGHT_TERMS):
                continue
            vals = raw[c].dropna().astype(str).head(50)
            if len(vals) == 0:
                continue
            pct_frac = float(vals.str.contains("%", regex=False).mean())
            num_frac = float(vals.map(parse_num).notna().mean())
            if pct_frac >= 0.5 and num_frac >= 0.5 and pct_frac > best_pct_frac:
                best_col, best_pct_frac = c, pct_frac
        if best_col is not None:
            weight_series = raw[best_col].map(parse_num)

    if weight_series is None:
        return pd.DataFrame()

    if name_col is None:
        name_col = ticker_col

    out = pd.DataFrame({
        "Ticker": raw[ticker_col].map(_inv_normalize_ticker),
        "Name": raw[name_col].astype(str).map(lambda s: html_lib.unescape(s).strip()),
        "Weight": weight_series,
        "Shares Held": raw[shares_col].map(parse_num) if shares_col else None,
        "Source": resolved_source,
    })
    if sec_type_col is not None:
        sec_codes = raw[sec_type_col].fillna("").astype(str).str.strip().str.upper()
        out = out[~sec_codes.isin(_INV_NON_EQUITY_SECURITY_CODES)]

    out = out.dropna(subset=["Ticker", "Weight"])
    if out.empty:
        return pd.DataFrame()
    if not weight_derived_from_mv and out["Weight"].abs().max() <= 1.5 and out["Weight"].sum() <= 2.0:
        out["Weight"] *= 100
    combined = out["Ticker"].astype(str) + " " + out["Name"].astype(str)
    out = out[~combined.str.lower().str.contains(
        "cash|treasury|collateral|receivable|payable|pending dividend|total|disclaimer|unable to load|refresh|swap collateral|repo",
        regex=True, na=False,
    )]
    if out.empty:
        return pd.DataFrame()
    return (out.groupby("Ticker", as_index=False)
        .agg({
            "Name": lambda x: next((v for v in x if _inv_looks_like_company_name(v)), str(x.iloc[0])),
            "Weight": "sum",
            "Shares Held": "sum",
            "Source": lambda x: "; ".join(sorted(set(map(str, x)))[:3]),
        })
        .sort_values("Weight", ascending=False).reset_index(drop=True))


def _walk_json_lists(obj):
    if isinstance(obj, list):
        if obj and all(isinstance(x, dict) for x in obj):
            yield obj
        for x in obj:
            yield from _walk_json_lists(x)
    elif isinstance(obj, dict):
        for v in obj.values():
            yield from _walk_json_lists(v)


def _parse_json_bytes(content_bytes, source):
    out = []
    try:
        obj = json.loads(content_bytes.decode("utf-8-sig", errors="ignore"))
    except Exception:
        return out
    for rows in _walk_json_lists(obj):
        try:
            df = _inv_dataframe_from_rows(rows, source)
            if not df.empty:
                out.append(df)
        except Exception:
            pass
    return out


def _inv_is_non_data_asset(url, content_type=""):
    ct = str(content_type or "").lower()
    if any(t in ct for t in ("javascript", "ecmascript", "text/css", "image/", "font/", "video/", "audio/")):
        return True
    path = urlparse(str(url or "")).path.lower()
    return path.endswith(_INV_SKIP_ASSET_EXTS)


def _parse_file_bytes(content_bytes, content_type, source):
    if not content_bytes or _inv_is_non_data_asset(source, content_type):
        return []
    ct = str(content_type or "").lower()
    head = content_bytes.lstrip()[:32]

    # Fast path for JSON payloads: avoid running 30x CSV + HTML parsers on JSON.
    if "json" in ct or head.startswith((b"{", b"[")):
        return _parse_json_bytes(content_bytes, source)

    out = []
    text = content_bytes.decode("utf-8-sig", errors="ignore")
    low_head = text[:512].lower()
    if "html" in ct or "<html" in low_head or "<table" in text.lower():
        try:
            for i, table in enumerate(pd.read_html(StringIO(text))):
                df = _inv_dataframe_from_rows(table.to_dict("records"), f"{source}:html_table_{i}")
                if not df.empty:
                    out.append(df)
        except Exception:
            pass
        return out

    # CSV / delimited text fallback.
    try:
        for sep in [",", "\t", "|"]:
            for skip in range(0, 10):
                try:
                    raw = pd.read_csv(StringIO(text), sep=sep, skiprows=skip, dtype=str, low_memory=False)
                    if raw.shape[1] >= 2:
                        df = _inv_dataframe_from_rows(raw.to_dict("records"), f"{source}:csv")
                        if not df.empty:
                            out.append(df)
                except Exception:
                    pass
    except Exception:
        pass
    return out


def _inv_is_derived_weight_df(df):
    if df is None or df.empty or "Source" not in df.columns:
        return False
    return df["Source"].astype(str).str.contains(_INV_DERIVED_WEIGHT_MARKER, regex=False).any()


def _choose_best_invesco(candidates, etf):
    min_rows = _inv_min_rows(etf)
    scored = []
    for df in candidates:
        if df is None or df.empty:
            continue
        df = df.copy().dropna(subset=["Ticker", "Weight"])
        if df.empty:
            continue
        total, n = df["Weight"].sum(), len(df)
        source_text = " ".join(df.get("Source", pd.Series(dtype=str)).astype(str).head(3).tolist()).lower()
        is_derived = _INV_DERIVED_WEIGHT_MARKER in source_text
        score = (
            n
            + (200 if 90 <= total <= 110 else (120 if 85 <= total <= 110 else 0))
            + (100 if n >= min_rows else 0)
            + (80 if "dng-api.invesco.com" in source_text or "holdings/fund" in source_text else 0)
            + (0 if is_derived else 50)
            - (100 if n <= 15 else 0)
        )
        scored.append((score, df))
    if not scored:
        return pd.DataFrame()
    return sorted(scored, key=lambda x: x[0], reverse=True)[0][1].copy()


def _finalize_invesco_dataframe(best, etf, page_url):
    best = best.copy()
    best["Pulled At"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    best["Page URL"] = page_url
    keep = [c for c in ["Ticker", "Name", "Weight", "Shares Held", "Source", "Pulled At", "Page URL"] if c in best.columns]
    return best[keep].sort_values("Weight", ascending=False).reset_index(drop=True)


def _fetch_invesco_api_bytes(url, timeout=20):
    """Fetch Invesco's JSON holdings API using Chrome TLS impersonation (plain requests gets HTTP 406)."""
    from curl_cffi import requests as cffi_requests

    headers = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-US,en;q=0.9",
        "Origin": "https://www.invesco.com",
        "Referer": "https://www.invesco.com/",
    }
    with cffi_requests.Session(impersonate="chrome") as session:
        response = session.get(url, headers=headers, timeout=timeout)
        return response.status_code, response.headers.get("content-type", ""), response.content


def _pull_invesco_direct_api(etf, attempts_per_url=3, retry_delay=2.0):
    etf = etf.upper()
    api_urls = list(ETF_CONFIG.get(etf, {}).get("api_urls") or INVESCO_HOLDINGS_API_URLS.get(etf, ()))
    if not api_urls:
        raise RuntimeError(f"No direct Invesco holdings API URL configured for {etf}")
    min_rows = _inv_min_rows(etf)
    page_url = INVESCO_OFFICIAL_PAGE_URLS[etf]
    derived_fallback = None
    errors = []

    for url in api_urls:
        for attempt in range(1, attempts_per_url + 1):
            try:
                status, content_type, body = _fetch_invesco_api_bytes(url)
                if status != 200 or not body:
                    errors.append(f"{url} (attempt {attempt}): HTTP {status}, bytes={len(body or b'')}")
                else:
                    candidates = _parse_json_bytes(body, url)
                    best = _choose_best_invesco(candidates, etf)
                    if not best.empty:
                        n, total = len(best), float(best["Weight"].sum())
                        if n >= min_rows and 85 <= total <= 110:
                            if not _inv_is_derived_weight_df(best):
                                print(f"{etf}: direct Invesco API holdings rows = {n}")
                                print(f"{etf}: direct Invesco API total weight = {total:.2f}%")
                                return _finalize_invesco_dataframe(best, etf, page_url)
                            # Keep marketValueBase-derived weights as backup, but check whether
                            # a retry or alternate endpoint has official percentageOfTotalNetAssets.
                            derived_fallback = best
                            errors.append(f"{url} (attempt {attempt}): percentageOfTotalNetAssets unavailable; derived fallback ready ({n} rows, {total:.2f}%)")
                            break
                        errors.append(f"{url} (attempt {attempt}): sanity failed rows={n}, total={total:.2f}%")
                    else:
                        errors.append(f"{url} (attempt {attempt}): JSON parsed 0 usable holdings rows")
            except Exception as exc:
                errors.append(f"{url} (attempt {attempt}): {type(exc).__name__}: {exc}")
            if attempt < attempts_per_url:
                time.sleep(retry_delay * attempt)

    if derived_fallback is not None:
        n, total = len(derived_fallback), float(derived_fallback["Weight"].sum())
        print(
            f"WARNING {etf}: Invesco percentageOfTotalNetAssets missing; "
            f"using marketValueBase-derived weights ({n} rows, total={total:.2f}%)"
        )
        return _finalize_invesco_dataframe(derived_fallback, etf, page_url)

    raise RuntimeError(f"{etf} direct Invesco API failed:\n - " + "\n - ".join(errors))


def _save_invesco_debug_artifacts(debug_dir, html, text, network_urls, captured, screenshot_bytes=None):
    try:
        responses_dir = debug_dir / "responses"
        debug_dir.mkdir(exist_ok=True, parents=True)
        responses_dir.mkdir(exist_ok=True, parents=True)
        (debug_dir / "rendered_page.html").write_text(html or "", encoding="utf-8")
        (debug_dir / "rendered_text.txt").write_text(text or "", encoding="utf-8")
        (debug_dir / "network_urls.txt").write_text("\n".join(network_urls), encoding="utf-8")
        if screenshot_bytes:
            (debug_dir / "screenshot.png").write_bytes(screenshot_bytes)
        for i, item in enumerate(captured):
            try:
                suffix = Path(urlparse(item["url"]).path).suffix or ".bin"
                if len(suffix) > 8:
                    suffix = ".bin"
                (responses_dir / f"response_{i:03d}{suffix}").write_bytes(item["body"])
            except Exception:
                pass
    except Exception:
        pass


def pull_invesco_official_page_holdings(etf, headless=True):
    etf = etf.upper()
    ensure_playwright_available()
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

    page_url = INVESCO_OFFICIAL_PAGE_URLS[etf]
    debug_dir = OUTPUT_DIR / f"{etf}_invesco_page_debug"
    min_rows = _inv_min_rows(etf)
    captured, network_urls, candidates = [], [], []
    state = {"got_full_official": False, "got_full_any": False}
    print(f"Opening official Invesco page for {etf}: {page_url}")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        context = browser.new_context(viewport={"width": 1440, "height": 1200}, user_agent=HEADERS["User-Agent"], locale="en-US")
        page = context.new_page()
        page.route(
            "**/*",
            lambda route: route.abort() if route.request.resource_type in {"image", "media", "font"} else route.continue_(),
        )

        def on_response(response):
            url = response.url
            network_urls.append(url)
            if response.status != 200:
                return
            ct = response.headers.get("content-type", "")
            if _inv_is_non_data_asset(url, ct):
                return
            low = url.lower()
            if not any(k in low for k in ["holding", "holdings", "allocation", "fund", "etf", etf.lower(), "product", "portfolio", "component", "security", "shareclasses"]):
                return
            try:
                body = response.body()
                if not body or len(body) <= 20:
                    return
                captured.append({"url": url, "content_type": ct, "body": body})
                if "dng-api.invesco.com" in low or "holdings/fund" in low:
                    parsed = _parse_file_bytes(body, ct, url)
                    candidates.extend(parsed)
                    for df in parsed:
                        if len(df) >= min_rows and 85 <= float(df["Weight"].sum()) <= 110:
                            state["got_full_any"] = True
                            if not _inv_is_derived_weight_df(df):
                                state["got_full_official"] = True
            except Exception:
                pass

        page.on("response", on_response)
        page.goto(page_url, wait_until="domcontentloaded", timeout=90000)
        time.sleep(3)

        if not state["got_full_official"]:
            for txt in ["Accept All", "Accept all", "I Accept", "Accept", "Agree", "Continue", "Allow all", "Reject All", "Reject all"]:
                try:
                    loc = page.get_by_text(txt, exact=False).first
                    if loc.is_visible(timeout=500):
                        loc.click(timeout=1500)
                        time.sleep(0.8)
                        break
                except Exception:
                    pass

        for _ in range(10):
            if state["got_full_official"]:
                break
            try:
                page.evaluate("window.scrollBy(0, 800)")
            except Exception:
                pass
            time.sleep(0.3)

        if not state["got_full_official"]:
            for txt in ["View all Holdings", "View all holdings", "See all holdings", "See all Holdings", "All QQQ holdings", "All holdings", "Holdings"]:
                if state["got_full_official"]:
                    break
                try:
                    loc = page.get_by_text(txt, exact=False).first
                    if loc.count() > 0:
                        loc.scroll_into_view_if_needed(timeout=3000)
                        loc.click(timeout=3000)
                        time.sleep(1.5)
                except Exception:
                    pass

        if not state["got_full_official"]:
            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except PlaywrightTimeoutError:
                pass

        html = page.content()
        text = ""
        screenshot_bytes = None
        if not state["got_full_any"]:
            try:
                text = page.locator("body").inner_text(timeout=10000)
            except Exception:
                text = ""
            try:
                screenshot_bytes = page.screenshot(full_page=True)
            except Exception:
                screenshot_bytes = None
        browser.close()

    if not state["got_full_official"]:
        for item in captured:
            low = item["url"].lower()
            if "dng-api.invesco.com" in low or "holdings/fund" in low:
                continue
            candidates.extend(_parse_file_bytes(item["body"], item["content_type"], item["url"]))
        try:
            for i, table in enumerate(pd.read_html(StringIO(html))):
                df = _inv_dataframe_from_rows(table.to_dict("records"), f"rendered_html:{i}")
                if not df.empty:
                    candidates.append(df)
        except Exception:
            pass

    best = _choose_best_invesco(candidates, etf)
    if best.empty:
        _save_invesco_debug_artifacts(debug_dir, html, text, network_urls, captured, screenshot_bytes)
        raise RuntimeError(f"Could not parse {etf} holdings from Invesco official page. Debug files saved in: {debug_dir.resolve()}")
    total, n = float(best["Weight"].sum()), len(best)
    print(f"{etf}: browser-captured Invesco holdings rows = {n}")
    print(f"{etf}: browser-captured total weight = {total:.2f}%")
    if n < min_rows or not (85 <= total <= 110):
        _save_invesco_debug_artifacts(debug_dir, html, text, network_urls, captured, screenshot_bytes)
        raise ValueError(f"{etf} Invesco parse sanity check failed. Rows={n}, total={total:.2f}%. Debug: {debug_dir.resolve()}")
    if _inv_is_derived_weight_df(best):
        print(f"WARNING {etf}: browser fallback used marketValueBase-derived weights ({n} rows, total={total:.2f}%)")
    return _finalize_invesco_dataframe(best, etf, page_url)


def pull_invesco_holdings(etf, headless=True):
    """Fetch Invesco holdings via direct DNG API first, falling back to Playwright page capture."""
    etf = etf.upper()
    try:
        return _pull_invesco_direct_api(etf)
    except Exception as api_exc:
        print(f"{etf}: direct Invesco API unavailable ({api_exc}); falling back to official page capture...")
    last_exc = None
    for attempt in range(1, 3):
        try:
            return pull_invesco_official_page_holdings(etf, headless=headless)
        except Exception as exc:
            last_exc = exc
            if attempt < 2:
                print(f"{etf}: browser capture attempt {attempt} failed ({exc}); retrying once...")
                time.sleep(3)
    raise last_exc


def pull_qqq_invesco_browser(): return pull_invesco_holdings("QQQ", headless=True)
def pull_spmo_invesco_browser(): return pull_invesco_holdings("SPMO", headless=True)

# ============================================================
# ETF PULLERS
# ============================================================

def extract_pdf_text_from_bytes(pdf_bytes):
    try:
        from pypdf import PdfReader
    except Exception:
        from PyPDF2 import PdfReader
    reader = PdfReader(BytesIO(pdf_bytes))
    return "\n".join((page.extract_text() or "") for page in reader.pages)


def standardize_mags_candidate(raw, source_name):
    test = normalize_holdings(raw, "MAGS")
    required = {"AAPL", "MSFT", "GOOGL", "AMZN", "META", "NVDA", "TSLA"}
    missing = required - set(test["Yahoo Ticker"].astype(str))
    if missing: raise ValueError(f"MAGS {source_name}: missing required tickers: {sorted(missing)}")
    total = test["Weight"].sum()
    if total < 95 or total > 105: raise ValueError(f"MAGS {source_name}: bad total {total:.2f}%")
    return raw


def parse_mags_top_holdings_from_text(text, source_name="Roundhill text"):
    if not text: raise ValueError("No text to parse for MAGS")
    clean = re.sub(r"\s+", " ", text); lower = clean.lower()
    starts = [m.start() for m in re.finditer(r"top holdings", lower)] or [0]
    ticker_to_name = {"AAPL":"Apple Inc", "MSFT":"Microsoft Corp", "GOOGL":"Alphabet Inc", "AMZN":"Amazon.com Inc", "META":"Meta Platforms Inc", "NVDA":"NVIDIA Corp", "TSLA":"Tesla Inc"}
    name_patterns = [("GOOGL", ["Alphabet Inc", "Alphabet"]), ("AMZN", ["Amazon.com Inc", "Amazon"]), ("AAPL", ["Apple Inc", "Apple"]), ("META", ["Meta Platforms Inc", "Meta"]), ("MSFT", ["Microsoft Corp", "Microsoft"]), ("NVDA", ["NVIDIA Corp", "NVIDIA", "NVidia"]), ("TSLA", ["Tesla Inc", "Tesla"])]
    best_rows = []
    for s in starts:
        ends = [lower.find(m, s+20) for m in ["performance", "distributions", "premium/discount", "fund exposures", "sector breakdown", "faq"]]
        ends = [e for e in ends if e > s]
        seg = clean[s:(min(ends) if ends else min(len(clean), s+2500))]
        rows, used = [], set()
        for ticker, name in ticker_to_name.items():
            m = re.search(rf"([A-Za-z0-9 .,&'\-/]{{2,80}}?)\s+{re.escape(ticker)}\s+(-?\d{{1,3}}(?:\.\d+)?)\s*%", seg, flags=re.I)
            if m: rows.append({"Ticker":ticker,"Name":name,"Weight":float(m.group(2))}); used.add(ticker)
        for ticker, names in name_patterns:
            if ticker in used: continue
            for name in names:
                m = re.search(rf"{re.escape(name)}\s+(?:{ticker}\s+)?(-?\d{{1,3}}(?:\.\d+)?)\s*%", seg, flags=re.I)
                if m: rows.append({"Ticker":ticker,"Name":name,"Weight":float(m.group(1))}); used.add(ticker); break
        if len(rows) > len(best_rows): best_rows = rows
    if len(best_rows) < 7: raise ValueError(f"MAGS parser found only {len(best_rows)} of 7 holdings")
    return standardize_mags_candidate(pd.DataFrame(best_rows).drop_duplicates(subset=["Ticker"]), source_name)


def pull_mags_roundhill_issuer_page():
    return pull_roundhill_issuer_page("MAGS")


def pull_chat_roundhill_issuer_page():
    return pull_roundhill_issuer_page("CHAT")


def pull_dram_roundhill_issuer_page():
    return pull_roundhill_issuer_page("DRAM")


def standardize_dram_exposure_candidate(raw, source_name):
    """Use Roundhill's company-level DRAM exposure rows, not raw stock/swap legs.

    The DRAM page nests stock and total-return-swap legs beneath a company-level
    exposure row. Counting both levels double-counts the same economic exposure.
    Parent/company rows are the issuer's published combined exposure weights.
    """
    df = raw.copy().dropna(how="all")
    df.columns = make_unique_columns(df.columns)

    name_col = find_col(df, NAME_COLS, contains=["name", "company", "holding", "security"])
    weight_col = find_weight_col_strict(df)
    ticker_col = find_col(df, TICKER_COLS, contains=["ticker", "symbol"])

    if name_col is None or weight_col is None:
        raise SourceSchemaChangedError(
            f"DRAM {source_name}: missing company-level Name/Weight columns. Columns={list(df.columns)}"
        )

    names = df[name_col].fillna("").astype(str).str.strip()
    # On Roundhill's hierarchical table, child stock/swap legs have blank Name.
    company_rows = df[names.ne("")].copy()
    if company_rows.empty:
        raise SourceSchemaChangedError(f"DRAM {source_name}: no company-level exposure rows")

    # Exclude non-investment headings/totals if the page ever injects them.
    company_names = company_rows[name_col].fillna("").astype(str)
    company_rows = company_rows[
        ~company_names.str.lower().str.contains(
            r"^(?:total|cash|cash equivalents?|collateral|receivable|payable)$",
            regex=True,
            na=False,
        )
    ].copy()

    test = normalize_holdings(company_rows, "DRAM")
    total = test["Weight"].sum()

    if len(test) < int(ETF_CONFIG["DRAM"].get("min_rows", 8)):
        raise ValueError(f"DRAM {source_name}: only {len(test)} company exposure rows")
    if total < 90 or total > 110:
        raise ValueError(f"DRAM {source_name}: bad company exposure total {total:.2f}%")

    return company_rows


def standardize_roundhill_candidate(raw, etf, source_name, min_rows=None):
    """
    Generic Roundhill holdings validator for MAGS/CHAT.

    It accepts the real holdings table/CSV from Roundhill and validates it after
    passing through normalize_holdings(), so we do not rely on hard-coded equal
    weights or fixed top-holding lists.
    """
    if etf == "DRAM":
        return standardize_dram_exposure_candidate(raw, source_name)

    test = normalize_holdings(raw, etf)

    if min_rows is None:
        min_rows = int(ETF_CONFIG.get(etf, {}).get("min_rows", 7 if etf == "MAGS" else 20))

    if len(test) < min_rows:
        raise ValueError(f"{etf} {source_name}: only {len(test)} rows")

    total = test["Weight"].sum()
    cfg = ETF_CONFIG.get(etf, {})
    min_total = float(cfg.get("min_total_weight", 85))
    max_total = float(cfg.get("max_total_weight", 115))
    if total < min_total or total > max_total:
        raise ValueError(
            f"{etf} {source_name}: bad total {total:.2f}% "
            f"(expected {min_total:.0f}-{max_total:.0f}%)"
        )

    return raw


def _fetch_roundhill_fast_html(url):
    """Lightweight Playwright render for Roundhill pages (blocks media/fonts and avoids multi-second blind download waits)."""
    ensure_playwright_available()
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent=HEADERS["User-Agent"],
            locale="en-US",
            viewport={"width": 1500, "height": 1200},
        )
        page = context.new_page()
        page.route(
            "**/*",
            lambda route: route.abort() if route.request.resource_type in {"image", "media", "font"} else route.continue_(),
        )
        page.goto(url, wait_until="domcontentloaded", timeout=45000)
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except PlaywrightTimeoutError:
            pass
        for txt in ["View All +", "View All"]:
            try:
                loc = page.get_by_text(txt, exact=False).first
                if loc.is_visible(timeout=500):
                    loc.click(timeout=2000)
                    page.wait_for_timeout(800)
                    break
            except Exception:
                pass
        html = page.content()
        browser.close()
        return html


def pull_roundhill_issuer_page(etf):
    """
    Pull Roundhill ETF holdings, currently used for MAGS, CHAT, and DRAM.

    Order of attempts:
      1. Static HTML tables from the issuer page.
      2. Fast Playwright render (HTML tables without slow blind download waits).
      3. Full rendered browser download/HTML fallback.
      4. Factsheet text fallback. For MAGS, keep the old 7-stock parser because
         the fund is intentionally only Magnificent Seven names.
    """
    etf = etf.upper()
    url = ETF_CONFIG[etf]["url"]
    errors = []

    # Fast path 1: static tables, if Roundhill exposes them directly.
    try:
        r = requests_get(url)
        for i, table in enumerate(pd.read_html(StringIO(r.text))):
            try:
                raw = standardize_roundhill_candidate(table, etf, f"Roundhill static HTML table {i}")
                print(f"{etf} holdings source used: Roundhill static HTML table {i}")
                return raw
            except Exception as e:
                errors.append(f"static table {i}: {repr(e)}")
    except Exception as e:
        errors.append(f"static request/tables: {repr(e)}")

    # Fast path 2: lightweight Playwright HTML table render (~4s vs ~40s full fallback).
    try:
        fast_html = _fetch_roundhill_fast_html(url)
        for i, table in enumerate(pd.read_html(StringIO(fast_html))):
            try:
                raw = standardize_roundhill_candidate(table, etf, f"Roundhill fast rendered HTML table {i}")
                print(f"{etf} holdings source used: Roundhill fast rendered HTML table {i}")
                return raw
            except Exception as e:
                errors.append(f"fast rendered HTML table {i}: {repr(e)}")
    except Exception as e:
        errors.append(f"fast rendered page: {repr(e)}")

    # Full fallback: render page, then click/download CSV or parse HTML tables.
    try:
        art = fetch_rendered_artifacts(
            url,
            click_texts=["Top Holdings", "View All", "View All +", "Holdings"],
            download_texts=["Download CSV", "CSV", "Export"],
            wait_seconds=7,
        )

        if art.get("download_bytes"):
            for i, df in enumerate(read_any_file_to_tables(art["download_bytes"])):
                try:
                    raw = standardize_roundhill_candidate(df, etf, f"Roundhill rendered CSV/download table {i}")
                    print(f"{etf} holdings source used: Roundhill rendered CSV/download")
                    return raw
                except Exception as e:
                    errors.append(f"rendered download table {i}: {repr(e)}")

        try:
            for i, table in enumerate(pd.read_html(StringIO(art.get("html", "")))):
                try:
                    raw = standardize_roundhill_candidate(table, etf, f"Roundhill rendered HTML table {i}")
                    print(f"{etf} holdings source used: Roundhill rendered HTML table {i}")
                    return raw
                except Exception as e:
                    errors.append(f"rendered HTML table {i}: {repr(e)}")
        except Exception as e:
            errors.append(f"rendered HTML tables: {repr(e)}")

        # MAGS-specific fallback from the earlier working parser.
        if etf == "MAGS":
            try:
                raw = parse_mags_top_holdings_from_text(art.get("text", ""), "Roundhill rendered page text")
                print("MAGS holdings source used: Roundhill rendered page text")
                return raw
            except Exception as e:
                errors.append(f"MAGS rendered text fallback: {repr(e)}")

    except Exception as e:
        errors.append(f"rendered page/download: {repr(e)}")

    # Factsheet fallback.
    factsheet_url = ETF_CONFIG.get(etf, {}).get("factsheet_url")
    if factsheet_url:
        try:
            pdf_text = extract_pdf_text_from_bytes(requests_get(factsheet_url).content)
            if etf == "MAGS":
                raw = parse_mags_top_holdings_from_text(pdf_text, "Roundhill factsheet")
                print("MAGS holdings source used: Roundhill factsheet")
                return raw
        except Exception as e:
            errors.append(f"factsheet fallback: {repr(e)}")

    raise ValueError(f"{etf} Roundhill holdings could not be parsed. Attempts:\n - " + "\n - ".join(errors))


def standardize_smh_candidate(raw, source_name):
    test = normalize_holdings(raw, "SMH")
    if len(test) < 20: raise ValueError(f"SMH {source_name}: only {len(test)} rows")
    total = test["Weight"].sum()
    if total < 90 or total > 105: raise ValueError(f"SMH {source_name}: bad total {total:.2f}%")
    return raw


def parse_smh_from_download_bytes(content_bytes, source_name):
    errors = []
    for df in read_any_file_to_tables(content_bytes):
        try:
            df = df.copy(); df.columns = make_unique_columns(df.columns)
            return standardize_smh_candidate(df, source_name)
        except Exception as e: errors.append(repr(e))
    raise ValueError("Could not parse SMH download. " + " | ".join(errors[:8]))


def parse_smh_holdings_from_text(text, source_name="VanEck text"):
    if not text: raise ValueError("No text for SMH")
    lines = [re.sub(r"\s+", " ", x).strip() for x in text.splitlines() if x.strip()]
    joined = "\n".join(lines)
    rows = []
    for m in re.finditer(r"\b(?P<ticker>[A-Z0-9.\-]{1,10}(?:\s+[A-Z]{2})?)\s+(?P<name>[A-Z][A-Za-z0-9 &.,'\-/]{2,90}?)\s+(?P<weight>\d{1,2}(?:\.\d+)?)\s*%", joined):
        ticker, name, weight = m.group("ticker").strip(), m.group("name").strip(), float(m.group("weight"))
        if not looks_like_bad_row(f"{ticker} {name}") and weight > 0: rows.append({"Ticker":ticker,"Name":name,"Weight":weight})
    if not rows: raise ValueError("SMH text parser found no rows")
    return standardize_smh_candidate(pd.DataFrame(rows).drop_duplicates(subset=["Ticker", "Name", "Weight"]), source_name)


def pull_vaneck_smh_page():
    """Pull SMH holdings. Prefer the VanEck US direct XLSX endpoint because it is more stable than the page table."""
    urls = [ETF_CONFIG["SMH"]["url"]] + ETF_CONFIG["SMH"].get("backup_urls", [])
    errors = []

    for url in urls:
        try:
            r = requests_get(url)
            content_type = r.headers.get("content-type", "").lower()
            path = urlparse(url).path.lower()
            looks_like_download = (
                "spreadsheet" in content_type
                or "excel" in content_type
                or "application/octet-stream" in content_type
                or path.endswith((".xlsx", ".xls", ".csv"))
                or "/download/" in path
            )

            if looks_like_download and len(r.content) > 200:
                try:
                    return parse_smh_from_download_bytes(r.content, f"VanEck direct download: {url}")
                except Exception as e:
                    errors.append(f"direct download {url}: {repr(e)}")

            try:
                return try_tables_from_html_for_candidate(r.text, "SMH", standardize_smh_candidate)
            except Exception as e:
                errors.append(f"requests table {url}: {repr(e)}")

            soup = BeautifulSoup(r.text, "html.parser")
            for a in soup.find_all("a", href=True):
                combo = f"{a.get('href', '')} {a.get_text(' ', strip=True)}".lower()
                if any(x in combo for x in ["holdings", "download", "csv", "xlsx"]):
                    try:
                        rr = requests_get(urljoin(url, a.get("href", "")))
                        if len(rr.content) > 200:
                            return parse_smh_from_download_bytes(rr.content, "VanEck linked download")
                    except Exception as e:
                        errors.append(f"linked download: {repr(e)}")

            art = fetch_rendered_artifacts(
                url,
                click_texts=["Holdings", "View all", "View All", "Portfolio"],
                download_texts=["Download CSV", "Download XLSX", "Export", "Export data", "Download"],
                wait_seconds=6,
            )
            if art.get("download_bytes"):
                return parse_smh_from_download_bytes(art["download_bytes"], "VanEck rendered download")
            try:
                return try_tables_from_html_for_candidate(art.get("html", ""), "SMH", standardize_smh_candidate)
            except Exception as e:
                errors.append(f"rendered table: {repr(e)}")
            return parse_smh_holdings_from_text(art.get("text", ""), "VanEck rendered text")

        except Exception as e:
            errors.append(f"{url}: {repr(e)}")

    raise ValueError("SMH VanEck holdings could not be parsed. Attempts:\n - " + "\n - ".join(errors))

def pull_evolve_tech_csv():
    last_error = None
    for url in ETF_CONFIG["TECH.TO"]["csv_urls"]:
        try:
            r = requests.get(url, headers=HEADERS, timeout=45)
            if r.status_code == 200 and len(r.content) > 50:
                dfs = read_any_file_to_tables(r.content)
                if dfs: return choose_best_holdings_table(dfs)
            last_error = f"{r.status_code} for {url}"
        except Exception as e: last_error = str(e)
    raise ValueError(f"TECH.TO Evolve CSV failed. Last error: {last_error}")


def pull_globalx_chps_page():
    r = requests_get(ETF_CONFIG["CHPS.TO"]["url"])
    try:
        tables = pd.read_html(StringIO(r.text))
        if tables:
            raw = choose_best_holdings_table(tables)
            if len(normalize_holdings(raw, "CHPS.TO")) >= 10: return raw
    except Exception: pass
    soup = BeautifulSoup(r.text, "html.parser")
    lines = [x.strip() for x in soup.get_text("\n", strip=True).splitlines() if x.strip()]
    start = next((i for i, line in enumerate(lines) if line.lower() == "top holdings"), None)
    if start is None: raise ValueError("Could not find CHPS.TO holdings")
    rows, i = [], start
    while i < len(lines) and lines[i].lower() != "security name": i += 1
    i += 2
    while i + 1 < len(lines):
        name, weight = lines[i], parse_num(lines[i+1])
        if "holdings are subject" in name.lower(): break
        if weight is not None: rows.append({"Ticker": map_name_to_yahoo(name), "Name": name, "Weight": weight}); i += 2
        else: i += 1
    if not rows: raise ValueError("Could not parse CHPS.TO holdings")
    return pd.DataFrame(rows)


def pull_blackrock_ishares(etf):
    """Pull holdings for an iShares/BlackRock ETF using the official CSV endpoint.

    The direct CSV path is preferred. A rendered product-page fallback is retained
    because BlackRock occasionally changes the download route or response format.
    """
    etf = etf.upper()
    cfg = ETF_CONFIG[etf]
    product_id = cfg["product_id"]
    file_name = cfg["file_name"]
    product_page = cfg["page_url"]
    min_rows = int(cfg.get("min_rows", 20))

    headers = dict(HEADERS)
    headers.update({
        "Accept": "text/csv,application/csv,application/vnd.ms-excel,application/octet-stream,*/*",
        "Referer": product_page,
    })

    urls = [
        cfg.get("holdings_url"),
        f"https://www.ishares.com/us/products/{product_id}/fund/1467271812596.ajax?dataType=fund&fileName={file_name}&fileType=csv",
        f"{product_page}/fund/1467271812596.ajax?dataType=fund&fileName={file_name}&fileType=csv",
        f"{product_page}/1467271812596.ajax?dataType=fund&fileName={file_name}&fileType=csv",
        f"https://www.ishares.com/us/products/{product_id}/1467271812596.ajax?dataType=fund&fileName={file_name}&fileType=csv",
    ]
    urls = [url for url in urls if url]

    errors = []

    for url in urls:
        try:
            r = requests.get(url, headers=headers, timeout=60)

            if r.status_code != 200 or len(r.content) < 200:
                errors.append(f"{url}: status={r.status_code}, bytes={len(r.content)}")
                continue

            dfs = read_any_file_to_tables(r.content)
            if not dfs:
                preview = r.text[:300].replace("\n", " ")
                errors.append(f"{url}: no parseable tables. Preview={preview!r}")
                continue

            table = choose_best_holdings_table(dfs)
            test = normalize_holdings(table, etf)
            n = len(test)
            total = test["Weight"].sum()

            if n < min_rows or not (85 <= total <= 110):
                errors.append(
                    f"{url}: parsed table failed sanity check. "
                    f"rows={n}, total_weight={total:.2f}%"
                )
                continue

            print(f"{etf} holdings source used: {url}")
            print(f"{etf} validation rows={n}, total_weight={total:.2f}%")
            return table

        except Exception as e:
            errors.append(f"{url}: {repr(e)}")

    try:
        art = fetch_rendered_artifacts(
            product_page,
            click_texts=["Holdings", "All", "Detailed Holdings and Analytics"],
            download_texts=["Detailed Holdings and Analytics", "Data Download", "Download Holdings CSV", "Download"],
            wait_seconds=8,
        )

        if art.get("download_bytes"):
            dfs = read_any_file_to_tables(art["download_bytes"])
            table = choose_best_holdings_table(dfs)
            test = normalize_holdings(table, etf)
            n = len(test)
            total = test["Weight"].sum()
            if n >= min_rows and 85 <= total <= 110:
                print(f"{etf} holdings source used: rendered iShares download")
                print(f"{etf} validation rows={n}, total_weight={total:.2f}%")
                return table
            errors.append(f"rendered download sanity failed: rows={n}, total_weight={total:.2f}%")

        try:
            table = try_tables_from_html_for_candidate(
                art.get("html", ""),
                etf,
                lambda raw, source_name: raw,
            )
            test = normalize_holdings(table, etf)
            n = len(test)
            total = test["Weight"].sum()
            if n >= min_rows and 85 <= total <= 110:
                print(f"{etf} holdings source used: rendered iShares HTML")
                print(f"{etf} validation rows={n}, total_weight={total:.2f}%")
                return table
            errors.append(f"rendered HTML sanity failed: rows={n}, total_weight={total:.2f}%")
        except Exception as e:
            errors.append(f"rendered HTML parse failed: {repr(e)}")

    except Exception as e:
        errors.append(f"rendered page fallback failed: {repr(e)}")

    raise ValueError(f"{etf} BlackRock holdings could not be parsed. Attempts:\n - " + "\n - ".join(errors))


def pull_blackrock_soxx():
    return pull_blackrock_ishares("SOXX")


def pull_blackrock_oef():
    return pull_blackrock_ishares("OEF")


def pull_ssga_xlk():
    return choose_best_holdings_table(read_any_file_to_tables(requests_get(ETF_CONFIG["XLK"]["url"]).content))


def pull_issuer_holdings(etf):
    etf = etf.upper()
    if etf == "TECH": etf = "TECH.TO"
    if etf == "CHPS": etf = "CHPS.TO"
    print(f"\nPulling {etf} issuer holdings...")
    print(f"Issuer: {ETF_CONFIG[etf]['issuer']}")
    if etf == "SPMO": raw = pull_spmo_invesco_browser()
    elif etf == "QQQ": raw = pull_qqq_invesco_browser()
    elif etf == "MAGS": raw = pull_mags_roundhill_issuer_page()
    elif etf == "CHAT": raw = pull_chat_roundhill_issuer_page()
    elif etf == "DRAM": raw = pull_dram_roundhill_issuer_page()
    elif etf == "TECH.TO": raw = pull_evolve_tech_csv()
    elif etf == "CHPS.TO": raw = pull_globalx_chps_page()
    elif etf == "SOXX": raw = pull_blackrock_soxx()
    elif etf == "OEF": raw = pull_blackrock_oef()
    elif etf == "SMH": raw = pull_vaneck_smh_page()
    elif etf == "XLK": raw = pull_ssga_xlk()
    else: raise ValueError(f"No ETF config found for {etf}")
    holdings = normalize_holdings(raw, etf)
    low, high = HOLDINGS_WEIGHT_LIMITS[etf]
    sanity_check_weight_total(holdings, etf, low=low, high=high)
    min_rows = int(ETF_CONFIG[etf].get("min_rows", 1))
    if len(holdings) < min_rows:
        raise SourceSchemaChangedError(
            f"{etf}: only {len(holdings)} holdings parsed; expected at least {min_rows}."
        )
    holdings["Source Note"] = f"Issuer-first: {ETF_CONFIG[etf]['issuer']}"
    print(f"{etf}: normalized holdings = {len(holdings)}")
    print(f"{etf}: total normalized weight = {holdings['Weight'].sum():.2f}%")
    return holdings

# ============================================================

# YAHOO DATA
# ============================================================

NUMERIC_YAHOO_COLUMNS = [
    "Current Price", "Target Low", "Target Mean", "Target High", "Target Median", "Analyst Count",
    "Trailing PE", "Forward PE", "YTD Return",
    "EPS Last Year", "EPS This Year Est Avg", "EPS Next Year Est Avg",
    "Growth Last Year", "Growth This Year Est", "Growth Next Year Est",
]

# Small runtime optimization:
# Many ETFs share the same holdings, so cache Yahoo responses in one run.
# This avoids asking Yahoo for AAPL/MSFT/NVDA/etc. again for every ETF tab.
YAHOO_TARGET_CACHE = {}
# Terminal attempts retain usable fields and diagnostics separately from the
# validated cache. Transport retries and provider fallback happen before this.
YAHOO_FAILURES = {}
YAHOO_FETCH_TIMINGS = {}
PIPELINE_TIMINGS = {}


def get_ytd_return_from_yahoo(symbol, verified_price=None, verified_quote_date=None):
    """Calendar YTD return from last year-end adjusted close to a dated close.

    The Yahoo adjusted history endpoint can stop at yesterday while the
    independently verified daily closing price is already available today.
    """
    try:
        today = pd.Timestamp.now(tz="America/Toronto").tz_localize(None)
    except Exception:
        today = pd.Timestamp.today()

    # The quote's own year: on Jan 1 the latest close still belongs to last year.
    year = pd.Timestamp(verified_quote_date).year if verified_quote_date else today.year
    year_start = pd.Timestamp(year=year, month=1, day=1)
    history_start = year_start - pd.Timedelta(days=35)
    history_end = today + pd.Timedelta(days=1)

    try:
        close = _download_adjusted_close(symbol, history_start, history_end)
        baseline = close[close.index < year_start]
        current_year = close[close.index >= year_start]
        if verified_quote_date is not None:
            # International markets can already have a still-open daily
            # candle dated tomorrow relative to New York. Never use that
            # partial candle to compute the report's official close YTD.
            try:
                verified_day = pd.Timestamp(verified_quote_date)
                current_year = current_year[
                    pd.to_datetime(current_year.index) <= verified_day
                ]
            except (ValueError, TypeError):
                pass
        if baseline.empty or current_year.empty:
            return None
        first_close = safe_float_value(baseline.iloc[-1])
        last_close = safe_float_value(current_year.iloc[-1])
        last_history_date = pd.Timestamp(current_year.index[-1]).strftime("%Y-%m-%d")
        confirmed_price = safe_float_value(verified_price)
        if (
            confirmed_price is not None and confirmed_price > 0
            and verified_quote_date is not None
            and str(verified_quote_date) >= last_history_date
        ):
            # At the current endpoint of an adjusted series, unadjusted close
            # is on the same split basis; adjusted year-end baseline captures
            # intervening dividends for total return.
            last_close = confirmed_price
        if first_close in [None, 0] or last_close is None:
            return None
        return float(last_close / first_close - 1)
    except Exception:
        return None


def _clean_close_series(hist, allow_close=True):
    """Return a clean adjusted close series from yfinance output."""
    try:
        if hist is None or hist.empty:
            return pd.Series(dtype=float)

        if isinstance(hist.columns, pd.MultiIndex):
            adj_cols = [c for c in hist.columns if str(c[0]).lower() == "adj close"]
            close_cols = [c for c in hist.columns if str(c[0]).lower() == "close"]
            chosen = adj_cols[0] if adj_cols else (close_cols[0] if allow_close and close_cols else None)
            if chosen is None:
                return pd.Series(dtype=float)
            close = hist[chosen]
        else:
            if "Adj Close" in hist.columns:
                close = hist["Adj Close"]
            elif allow_close and "Close" in hist.columns:
                close = hist["Close"]
            else:
                return pd.Series(dtype=float)

        close = pd.to_numeric(close, errors="coerce")
        close = close[np.isfinite(close) & (close > 0)]
        if close.empty:
            return pd.Series(dtype=float)

        idx = pd.to_datetime(close.index, errors="coerce")
        try:
            idx = idx.tz_localize(None)
        except Exception:
            try:
                idx = idx.tz_convert(None)
            except Exception:
                pass

        close.index = idx
        close = close[~close.index.isna() & ~close.index.duplicated(keep=False)].sort_index()
        return close
    except Exception:
        return pd.Series(dtype=float)


def _download_adjusted_close(symbol, start, end):
    """Load adjusted history for standalone callers."""
    try:
        history = yf.Ticker(symbol, session=YAHOO_SESSION).history(
            start=pd.Timestamp(start).strftime("%Y-%m-%d"),
            end=pd.Timestamp(end).strftime("%Y-%m-%d"),
            auto_adjust=False, actions=False, raise_errors=True,
        )
        return _clean_close_series(history, allow_close=False)
    except Exception:
        return pd.Series(dtype=float)


def get_last_calendar_year_stock_return_from_yahoo(symbol):
    """
    Growth Last Year = previous full calendar-year adjusted stock return.
    Example: if run in 2026, this calculates 2025 return.
    Falls back to trailing 1-year adjusted return if needed.
    """
    try:
        today = pd.Timestamp.now(tz="America/Toronto").tz_localize(None)
    except Exception:
        today = pd.Timestamp.today()

    last_year = today.year - 1
    start = pd.Timestamp(year=last_year, month=1, day=1)
    end = pd.Timestamp(year=today.year, month=1, day=1)
    history_start = start - pd.Timedelta(days=35)

    try:
        close = _download_adjusted_close(symbol, history_start, end)
        baseline = close[close.index < start]
        last_year_close = close[(close.index >= start) & (close.index < end)]
        if not baseline.empty and not last_year_close.empty:
            first_price = safe_float_value(baseline.iloc[-1])
            last_price = safe_float_value(last_year_close.iloc[-1])
            if first_price not in [None, 0] and last_price is not None:
                return float(last_price / first_price - 1)
    except Exception:
        pass

    try:
        end2 = today + pd.Timedelta(days=1)
        start2 = today - pd.DateOffset(years=1)
        close = _download_adjusted_close(symbol, start2, end2)
        if len(close) >= 2:
            first_price = safe_float_value(close.iloc[0])
            last_price = safe_float_value(close.iloc[-1])
            if first_price not in [None, 0] and last_price is not None:
                return float(last_price / first_price - 1)
    except Exception:
        pass

    return None


def annual_eps_from_income_statement(ticker):
    try:
        statement = ticker.get_income_stmt(freq="yearly", pretty=True)
    except Exception:
        return None
    if not isinstance(statement, pd.DataFrame) or statement.empty:
        return None
    for field in ("Diluted EPS", "Basic EPS", "Normalized Diluted EPS"):
        if field in statement.index:
            values = pd.to_numeric(statement.loc[field], errors="coerce").dropna()
            if not values.empty:
                return safe_float_value(values.sort_index(ascending=False).iloc[0])
    return None


def earnings_trend(result):
    module = result.get("earningsTrend")
    trends = module.get("trend", []) if isinstance(module, dict) else []
    by_period = {row.get("period"): row for row in trends if isinstance(row, dict)} if isinstance(trends, list) else {}
    fields = {}
    for period, label in (("0y", "This Year"), ("+1y", "Next Year")):
        row = by_period.get(period, {})
        estimate = row.get("earningsEstimate")
        eps = yahoo_number(estimate.get("avg")) if isinstance(estimate, dict) else None
        fields[f"EPS {label} Est Avg"] = safe_float_value(eps)
        fields[f"Growth {label} Est"] = normalize_growth_rate(yahoo_number(row.get("growth")))
    return fields


def _empty_yahoo_row(symbol, error=None):
    return {
        "Yahoo Ticker": symbol,
        "Current Price": None,
        "Price Date": None,
        "Price Source": None,
        "Price Retrieved UTC": None,
        "History Source": None,
        "History End Session": None,
        "History Retrieved UTC": None,
        "Target Retrieved UTC": None,
        "Trailing PE Source": None,
        "Forward PE Source": None,
        "PE Retrieved UTC": None,
        "Target Low": None,
        "Target Mean": None,
        "Target High": None,
        "Target Median": None,
        "Analyst Count": None,
        "Target Source": None,
        "Trailing PE": None,
        "Forward PE": None,
        "YTD Return": None,
        "EPS Last Year": None,
        "EPS This Year Est Avg": None,
        "EPS Next Year Est Avg": None,
        "Growth Last Year": None,
        "Growth This Year Est": None,
        "Growth Next Year Est": None,
        "Data Diagnostic": None,
        "Yahoo Error": error,
    }


def _safe_history_metadata(ticker):
    getter = getattr(ticker, "get_history_metadata", None)
    if not callable(getter):
        return None
    try:
        meta = getter()
        return meta if isinstance(meta, dict) else None
    except Exception:
        return None


def _clean_unadjusted_close_series(hist):
    """Return a timezone-naive Series of positive unadjusted Close prices from yfinance history."""
    if hist is None or hist.empty:
        return pd.Series(dtype=float)
    if isinstance(hist.columns, pd.MultiIndex):
        cols = [c for c in hist.columns if str(c[0]).lower() == "close"]
        if not cols:
            return pd.Series(dtype=float)
        close = hist[cols[0]]
    elif "Close" in hist.columns:
        close = hist["Close"]
    else:
        return pd.Series(dtype=float)
    close = pd.to_numeric(close, errors="coerce")
    close = close[np.isfinite(close) & (close > 0)]
    if close.empty:
        return pd.Series(dtype=float)
    idx = pd.to_datetime(close.index, errors="coerce")
    try:
        idx = idx.tz_localize(None)
    except Exception:
        try:
            idx = idx.tz_convert(None)
        except Exception:
            pass
    close.index = idx
    return close[~close.index.isna() & ~close.index.duplicated(keep=False)].sort_index()


def fetch_daily_prices(symbol, ticker, required):
    """Reuse one chart payload for the close, YTD and prior calendar year."""
    if required is None:
        return None, None, None, pd.Series(dtype=float), None, "unknown exchange calendar"
    day = pd.Timestamp(required)
    year_start = pd.Timestamp(year=day.year, month=1, day=1)
    start = (year_start - pd.DateOffset(years=1) - pd.Timedelta(days=21)).strftime("%Y-%m-%d")
    end = (day + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    history = None
    history_meta = None
    issues = []
    try:
        history = ticker.history(start=start, end=end, auto_adjust=False, actions=False, raise_errors=True)
        history_meta = _safe_history_metadata(ticker)
        if history is None or history.empty:
            issues.append("Yahoo history: empty response")
    except Exception as error:
        issues.append(f"Yahoo history: {type(error).__name__}")

    close_history = history
    close_meta = history_meta
    short_history = None
    _, last_observed = parse_dated_close(history)
    if last_observed and parse_dated_close(history, required)[0] is None:
        # A successful long date-range chart can lag the short recent window.
        # Query the latter once for this symbol, only when a candle is missing.
        try:
            short = ticker.history(
                period="5d", interval="1d", auto_adjust=False, actions=False,
                raise_errors=True,
            )
            short_meta = _safe_history_metadata(ticker)
            if parse_dated_close(short, required)[0] is not None:
                short_history = close_history = short
                close_meta = short_meta or history_meta
            else:
                if short_meta is not None:
                    close_meta = short_meta
                _, short_observed = parse_dated_close(short)
                issues.append(f"Yahoo short window: observed={short_observed}, required={required}")
        except Exception as error:
            issues.append(f"Yahoo short window: {type(error).__name__}")

    close, observed, price_source = resolve_dated_close(symbol, close_history, required, meta=close_meta)
    if short_history is not None:
        price_source = "Yahoo short-window daily chart"
    if close is None:
        issues.append(f"close missing or date mismatch: observed={observed}, required={required}")
        issues.append(describe_unverified_metadata(close_history, close_meta, required))

    adjusted = _clean_close_series(history, allow_close=False).loc[:day]
    if short_history is not None and day not in adjusted:
        recent_adjusted = _clean_close_series(short_history, allow_close=False).loc[:day]
        overlap = adjusted.index.intersection(recent_adjusted.index)
        if day in recent_adjusted and len(overlap) >= 2 and np.allclose(
                adjusted.loc[overlap], recent_adjusted.loc[overlap], rtol=1e-6, atol=0):
            # Both windows must agree on the adjusted basis before appending.
            adjusted = pd.concat([adjusted, recent_adjusted.loc[[day]]]).sort_index()
    if day not in adjusted and close is not None and price_source == "Yahoo daily chart metadata (post-close)":
        # Append verified post-close unadjusted price only when the immediately preceding
        # session's unadjusted Close and Adj Close match (no intervening split/dividend basis shift).
        unadj = _clean_unadjusted_close_series(history).loc[:day]
        if not adjusted.empty and not unadj.empty:
            prev_day = adjusted.index[-1]
            if prev_day < day and prev_day in unadj and np.isclose(
                    adjusted.loc[prev_day], unadj.loc[prev_day], rtol=1e-6, atol=0):
                adjusted = pd.concat([adjusted, pd.Series([close], index=[day])]).sort_index()
    source = "Yahoo dividend/split-adjusted chart"
    baselines = [
        pd.Timestamp(boundary) for year in (day.year - 1, day.year - 2)
        if (boundary := expected_completed_session_date(symbol, now=f"{year}-12-31 23:00"))
    ]
    if day not in adjusted or any(d not in adjusted for d in baselines):
        backup = FMP.adjusted_history(symbol, start, required)
        # Keep a single provider's adjustment basis across both return windows.
        sessions = [day, *baselines]
        if sum(d in backup for d in sessions) > sum(d in adjusted for d in sessions):
            adjusted = backup
            source = "FMP dividend/split-adjusted end-of-day"
    if day not in adjusted:
        issues.append("adjusted history missing latest completed session")
    return close, observed, price_source, adjusted, source if not adjusted.empty else None, " | ".join(issues)


def verified_adjusted_return(symbol, history, end, prior_year=False):
    """Compute only from observed, same-provider completed-session candles."""
    if not end or history.empty:
        return None
    # Follow the session's year, not the wall clock, so runs between Jan 1 and
    # the first session of the year still report the completed year.
    year = pd.Timestamp(end).year - int(prior_year)
    start = expected_completed_session_date(symbol, now=f"{year-1}-12-31 23:00")
    if prior_year:
        end = expected_completed_session_date(symbol, now=f"{year}-12-31 23:00")
    first, last = pd.Timestamp(start), pd.Timestamp(end)
    if first in history and last in history and last > first:
        return float(history[last] / history[first] - 1)
    return None


def pull_yahoo_targets(symbol):
    out = _empty_yahoo_row(symbol)
    YAHOO_SESSION.begin_symbol()
    errors = []
    t = yf.Ticker(symbol, session=YAHOO_SESSION)
    required = expected_completed_session_date(symbol)
    price, day, source, history, history_source, issue = fetch_daily_prices(symbol, t, required)
    out.update({"Current Price": price, "Price Date": day, "Price Source": source,
                "History Source": history_source})
    if issue:
        errors.append(issue)
    if price is not None:
        out["Price Retrieved UTC"] = pd.Timestamp.now(tz="UTC").isoformat()
    if not history.empty:
        out["History End Session"] = history.index[-1].strftime("%Y-%m-%d")
        out["History Retrieved UTC"] = pd.Timestamp.now(tz="UTC").isoformat()

    try:
        fundamental = fetch_quote_summary(symbol)
    except YahooRequestError as error:
        fundamental = {}
        errors.append(str(error))
    except Exception as error:
        fundamental = {}
        errors.append(f"Yahoo quote summary: {type(error).__name__}")
    info = {}
    for module in ("defaultKeyStatistics", "summaryDetail", "financialData"):
        values = fundamental.get(module)
        if isinstance(values, dict):
            for key, value in values.items():
                normalized = yahoo_number(value)
                if normalized is not None:
                    info[key] = normalized
    clean_target_fields(fill_from_quote_summary(out, info))
    if not complete_target_trio(out):
        backup = FMP.targets(symbol)
        if backup:
            out.update(backup)
        else:
            errors.append("analyst targets: low/mean/high missing or invalid")
    if complete_target_trio(out):
        out["Target Retrieved UTC"] = pd.Timestamp.now(tz="UTC").isoformat()
    else:
        # No usable three-point consensus. Keep diagnostics, not a partial band.
        for field in ("Target Low", "Target Mean", "Target High", "Target Median", "Target Source", "Analyst Count"):
            out[field] = None

    # Preserve the original Yahoo PE rebasing. Where Yahoo has no reported
    # multiple, use the named FMP field or verified next-four-quarter EPS.
    reference_price = positive_float(info.get("currentPrice")) or positive_float(info.get("regularMarketPrice"))
    for field, keys, fallback, fallback_source in (
        ("Trailing PE", ("trailingPE", "trailingPe"), lambda: FMP.trailing_pe(symbol), "FMP trailing P/E (TTM)"),
        ("Forward PE", ("forwardPE", "forwardPe"), lambda: FMP.forward_pe(symbol, price, day),
         "FMP verified close / next four fiscal-quarter consensus EPS"),
    ):
        ratio = positive_float(info.get(keys[0])) or positive_float(info.get(keys[1]))
        if ratio is not None:
            out[field] = ratio * (price / reference_price if price and reference_price else 1)
            out[f"{field} Source"] = "Yahoo quote summary"
        else:
            out[field] = fallback()
            if out[field] is not None:
                out[f"{field} Source"] = fallback_source
            else:
                errors.append(f"{field}: missing or invalid")
    if price is None:
        # An undated quote-summary PE cannot represent today's valuation.
        # Preserve target provenance for auditing, but exclude stale valuation.
        out["Trailing PE"] = None
        out["Forward PE"] = None
        out["Trailing PE Source"] = None
        out["Forward PE Source"] = None
        out["PE Retrieved UTC"] = None
    elif out["Trailing PE"] is not None or out["Forward PE"] is not None:
        out["PE Retrieved UTC"] = pd.Timestamp.now(tz="UTC").isoformat()

    if price is not None and day and pd.Timestamp(day) in history:
        out["YTD Return"] = verified_adjusted_return(symbol, history, day)
    out.update(earnings_trend(fundamental))
    out["EPS Last Year"] = annual_eps_from_income_statement(t)
    out["Growth Last Year"] = verified_adjusted_return(symbol, history, required, prior_year=True)
    if out["Yahoo Error"]:
        errors.append(out["Yahoo Error"])
    diagnostic = " | ".join(dict.fromkeys(errors + YAHOO_SESSION.symbol_errors())) or None
    out["Data Diagnostic"] = diagnostic
    if not (price is not None and complete_target_trio(out) and out["Trailing PE"] and out["Forward PE"]):
        out["Yahoo Error"] = diagnostic or "incomplete market data"
    else:
        out["Yahoo Error"] = None
    print(f"DATA {symbol}: close={out['Price Source']} ({day}); targets={out['Target Source']}; "
          f"trailing={out['Trailing PE Source']}; forward={out['Forward PE Source']}; "
          f"history={out['History Source']}; {diagnostic or 'OK'}")
    return out


def _pull_yahoo_targets_timed(symbol):
    started = time.perf_counter()
    try:
        row = pull_yahoo_targets(symbol)
    except Exception as e:
        row = _empty_yahoo_row(symbol, f"unexpected Yahoo worker error: {e}")
    elapsed = time.perf_counter() - started
    YAHOO_FETCH_TIMINGS[symbol] = elapsed
    return symbol, row, elapsed


def _yahoo_row_cacheable(row):
    """Keep only validated, independently sourced enrichment in this cache."""
    if not isinstance(row, dict) or row.get("Yahoo Error"):
        return False
    symbol = str(row.get("Yahoo Ticker") or "")
    expected = expected_completed_session_date(symbol)
    return (
        positive_float(row.get("Current Price")) is not None
        and expected is not None and row.get("Price Date") == expected
        and complete_target_trio(row)
    )


def add_yahoo_targets(holdings):
    batch_started = time.perf_counter()
    symbols = sorted(holdings["Yahoo Ticker"].dropna().astype(str).unique())
    result_by_symbol = {}
    cached_count = 0
    skipped_count = 0
    failed_count = 0
    to_fetch = []

    for symbol in symbols:
        if symbol in YAHOO_TARGET_CACHE:
            cached = YAHOO_TARGET_CACHE[symbol]
            if _yahoo_row_cacheable(cached):
                cached_count += 1
                result_by_symbol[symbol] = cached.copy()
                continue
            YAHOO_TARGET_CACHE.pop(symbol, None)
            print(f"Yahoo cache bypassed transient failure: {symbol}")

        if symbol in YAHOO_FAILURES:
            failed_count += 1
            row = YAHOO_FAILURES[symbol].copy()
            if row.get("Price Date") != expected_completed_session_date(symbol):
                row["Current Price"] = None
                row["YTD Return"] = None
            result_by_symbol[symbol] = row
            continue

        if not is_plausible_yahoo_symbol(symbol):
            skipped_count += 1
            row = _empty_yahoo_row(symbol, "preflight skipped: implausible Yahoo equity symbol")
            result_by_symbol[symbol] = row
            print(f"Yahoo preflight skipped: {symbol}")
            continue

        to_fetch.append(symbol)

    if to_fetch:
        prime_yfinance_tz_cache(to_fetch)
        workers = max(1, min(int(YAHOO_MAX_WORKERS), len(to_fetch)))
        print(
            f"Yahoo batch: fetching {len(to_fetch)} new symbol(s) with {workers} worker(s); "
            f"{cached_count} cached, {skipped_count} preflight-skipped"
        )
        with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="yahoo") as executor:
            futures = {executor.submit(_pull_yahoo_targets_timed, symbol): symbol for symbol in to_fetch}
            for completed, future in enumerate(as_completed(futures), 1):
                symbol = futures[future]
                try:
                    _, row, elapsed = future.result()
                except Exception as e:
                    elapsed = 0.0
                    row = _empty_yahoo_row(symbol, f"unexpected Yahoo future error: {e}")
                if _yahoo_row_cacheable(row):
                    YAHOO_TARGET_CACHE[symbol] = row.copy()
                else:
                    YAHOO_FAILURES[symbol] = row.copy()
                    print(f"Enrichment outside valid cache: {symbol}")
                result_by_symbol[symbol] = row
                print(f"Yahoo completed {completed}/{len(to_fetch)}: {symbol} ({elapsed:.2f}s)")

    rows = [result_by_symbol[symbol] for symbol in symbols]
    targets = pd.DataFrame(rows)
    merged = holdings.merge(targets, on="Yahoo Ticker", how="left")

    for col in NUMERIC_YAHOO_COLUMNS:
        if col in merged.columns:
            merged[col] = pd.to_numeric(merged[col], errors="coerce")

    # Keep the legacy, disabled-by-default compatibility knob for older callers.
    if YAHOO_RETRY_MISSING_GROWTH and "Growth Last Year" in merged.columns:
        missing = merged["Growth Last Year"].isna()
        if missing.any():
            for sym in merged.loc[missing, "Yahoo Ticker"].dropna().astype(str).unique():
                if not is_plausible_yahoo_symbol(sym):
                    continue
                val = get_last_calendar_year_stock_return_from_yahoo(sym)
                if val is not None:
                    merged.loc[merged["Yahoo Ticker"].astype(str) == sym, "Growth Last Year"] = val

    elapsed = time.perf_counter() - batch_started
    fetched_timings = [(s, YAHOO_FETCH_TIMINGS.get(s, 0.0)) for s in to_fetch]
    slowest = sorted(fetched_timings, key=lambda x: x[1], reverse=True)[:5]
    slow_text = ", ".join(f"{s}={secs:.1f}s" for s, secs in slowest) if slowest else "none"
    print(
        f"Yahoo batch complete: {len(symbols)} symbols in {elapsed:.2f}s "
        f"(new={len(to_fetch)}, cached={cached_count}, prior incomplete={failed_count}, skipped={skipped_count}); slowest: {slow_text}"
    )
    return merged


def validate_yahoo_data_quality(df, summary, etf):
    """Fail closed when Yahoo coverage collapses enough to make the report misleading."""
    if df is None or df.empty:
        raise ReportIncompleteError(f"{etf}: Yahoo enrichment returned no rows.")

    if "Weight Decimal" not in df.columns:
        raise ReportIncompleteError(f"{etf}: Yahoo quality check is missing portfolio weights.")

    weights = pd.to_numeric(df["Weight Decimal"], errors="coerce").fillna(0.0).clip(lower=0.0)
    total_weight = float(weights.sum())
    if total_weight <= 0:
        raise ReportIncompleteError(f"{etf}: Yahoo quality check found zero usable portfolio weight.")

    if "Current Price" in df.columns:
        prices = pd.to_numeric(df["Current Price"], errors="coerce")
    else:
        prices = pd.Series(np.nan, index=df.index, dtype=float)

    price_coverage = float(weights[prices.notna()].sum() / total_weight)

    covered_weight = safe_float_value(summary.get("Covered Weight")) or 0.0
    pe_weight = safe_float_value(summary.get("PE Coverage Weight")) or 0.0
    forward_pe_weight = safe_float_value(summary.get("Forward PE Coverage Weight")) or 0.0

    target_coverage = float(covered_weight / total_weight)
    pe_coverage = float(pe_weight / total_weight)
    forward_pe_coverage = float(forward_pe_weight / total_weight)

    failures = []
    production_etf = etf in ETFS
    cfg = ETF_CONFIG.get(etf, {})
    min_price = float(cfg.get("min_price_coverage", 0.90))
    min_target = float(cfg.get("min_target_coverage", 0.75))
    min_valuation = float(cfg.get("min_valuation_coverage", 0.75))
    if production_etf and not {"Yahoo Ticker", "Price Date"}.issubset(df.columns):
        failures.append("missing mandatory price date/ticker audit metadata")
    if production_etf:
        # A nominal 5% analyst-target or 1% PE coverage could previously
        # produce a complete-looking yet economically meaningless workbook.
        if price_coverage < min_price:
            failures.append(f"price coverage {price_coverage:.1%} < {min_price:.0%}")
        if target_coverage < min_target:
            failures.append(f"analyst-target coverage {target_coverage:.1%} < {min_target:.0%}")
        if max(pe_coverage, forward_pe_coverage) < min_valuation:
            failures.append(
                f"valuation coverage < {min_valuation:.0%} "
                f"(trailing {pe_coverage:.1%}, forward {forward_pe_coverage:.1%})"
            )
    # Overall 75% coverage can hide a missing high-weight Alphabet/NVDA/etc.
    # Such key names must have a valid low/mean/high band, not merely a price.
    if production_etf:
        target_cols = {"Target Low", "Target Mean", "Target High"}
        if not target_cols.issubset(df.columns):
            failures.append("missing analyst target columns")
        else:
            ticker_series = df["Yahoo Ticker"].fillna("").astype(str)
            key_targets = ticker_series.isin(CORE_TARGET_TICKERS) & (weights >= 0.02)
            lows = pd.to_numeric(df["Target Low"], errors="coerce")
            means = pd.to_numeric(df["Target Mean"], errors="coerce")
            highs = pd.to_numeric(df["Target High"], errors="coerce")
            valid_targets = (
                np.isfinite(lows) & np.isfinite(means) & np.isfinite(highs)
                & (lows > 0) & (lows <= means) & (means <= highs)
            )
            missing_key_targets = key_targets & ~valid_targets
            if missing_key_targets.any():
                names = sorted(ticker_series[missing_key_targets].unique().tolist())
                print(f"WARNING {etf}: major holding analyst targets unavailable: {names}; "
                      "uncovered holdings excluded from projected returns.")
    # Freshness is a weighted gate, not just a non-null price coverage check.
    # Before the fix, yesterday's NVDA price passed with 100% coverage.
    if "Yahoo Ticker" in df.columns and "Price Date" in df.columns:
        required = df["Yahoo Ticker"].fillna("").astype(str).map(required_quote_date)
        checked_quotes = required.notna()
        as_of = df["Price Date"].fillna("").astype(str)
        stale = checked_quotes & (prices.notna() | as_of.ne("")) & (as_of != required)
        # Never allow a non-null stale price to enter any calculation.
        # A failed fetch that already has Current Price=None is different:
        # it can be excluded without blocking other valid holdings.
        stale_priced = stale & prices.notna()
        if stale_priced.any():
            sample = df.loc[stale_priced, ["Yahoo Ticker", "Price Date"]].head(8).to_dict("records")
            failures.append(f"exchange-dated close freshness failed: stale-priced holding would contaminate calculations: {sample}")
        missing_quotes = checked_quotes & prices.isna()
        if missing_quotes.any():
            affected = float(weights[missing_quotes].sum() / total_weight)
            sample = df.loc[missing_quotes, ["Yahoo Ticker", "Price Date"]].head(8).to_dict("records")
            print(f"WARNING {etf}: unavailable verified closes cover {affected:.1%} "
                  f"of portfolio; excluded from calculations: {sample}")
        core = {"NVDA", "AAPL", "MSFT", "AMZN", "META", "AMD", "MU", "AVGO", "TSLA"}
        key_quotes = checked_quotes & df["Yahoo Ticker"].astype(str).isin(core) & (weights >= 0.02)
        missing_fresh_key = key_quotes & (prices.isna() | (as_of != required))
        if missing_fresh_key.any():
            missing = df.loc[missing_fresh_key, "Yahoo Ticker"].astype(str).tolist()
            print(f"WARNING {etf}: major holdings missing verified closes: {missing}; "
                  "excluded, not treated as current prices.")
    floor_price = min(0.50, min_price) if production_etf else 0.50
    if price_coverage < floor_price:
        failures.append(f"price coverage {price_coverage:.1%} < {floor_price:.0%}")
    if target_coverage < 0.05:
        failures.append(f"analyst-target coverage {target_coverage:.1%} < 5%")
    if max(pe_coverage, forward_pe_coverage) < 0.01:
        failures.append(
            f"PE coverage collapsed (trailing {pe_coverage:.1%}, forward {forward_pe_coverage:.1%})"
        )

    if failures:
        error_rows = 0
        if "Yahoo Error" in df.columns:
            error_rows = int(df["Yahoo Error"].notna().sum())
        raise ReportIncompleteError(
            f"{etf}: Yahoo data quality check failed: "
            + "; ".join(failures)
            + f". Yahoo-error rows={error_rows}/{len(df)}. "
            + "Refusing to write history or export/send a misleading report."
        )

    if production_etf and (
        price_coverage < 0.90 or target_coverage < 0.75 or max(pe_coverage, forward_pe_coverage) < 0.75
    ):
        print(
            f"WARNING {etf}: accepted under relaxed coverage thresholds "
            f"(price={price_coverage:.1%}, targets={target_coverage:.1%}, "
            f"PE={pe_coverage:.1%}, forward PE={forward_pe_coverage:.1%})"
        )

    print(
        f"{etf}: Yahoo quality OK — price={price_coverage:.1%}, "
        f"targets={target_coverage:.1%}, PE={pe_coverage:.1%}, "
        f"forward PE={forward_pe_coverage:.1%}"
    )



def required_quote_date(ticker):
    """Session a holding must be priced at; None for cash funds and unlisted codes."""
    ticker = str(ticker or "").strip()
    return expected_completed_session_date(ticker) if is_plausible_yahoo_symbol(ticker) else None


def collect_missing_quote_warnings(all_details):
    """Audit missing prices without ever substituting an older close."""
    warnings = []
    for details in all_details:
        if details is None or details.empty:
            continue
        for _, row in details.iterrows():
            ticker = str(row.get("Yahoo Ticker") or "").strip()
            required = required_quote_date(ticker)
            if required is None:
                continue
            value = safe_float_value(row.get("Current Price"))
            as_of = row.get("Price Date")
            observed = "" if pd.isna(as_of) else str(as_of)
            if value is not None and observed == required:
                continue
            warnings.append({
                "ETF": str(row.get("ETF") or ""),
                "Ticker": ticker,
                "Weight": safe_float_value(row.get("Weight Decimal")) or 0.0,
                "Observed Date": observed,
                "Required Date": required,
                "Issue": "UNAVAILABLE VERIFIED CLOSE" if value is None else "STALE PRICE",
            })
    return warnings


# CALCULATIONS
# ============================================================

# Pure calculation functions live in etf_report.analytics.

def get_etf_current_price(etf):
    price, quote_date = fetch_dated_close(yf.Ticker(etf, session=YAHOO_SESSION), etf)
    expected = expected_completed_session_date(etf)
    if not expected or quote_date != expected or price is None:
        raise ReportIncompleteError(
            f"{etf}: ETF quote stale/missing: {quote_date}; "
            f"expected {expected}. Refusing stale ETF price."
        )
    return price


def summarize_etf(df, etf):
    covered = df.dropna(subset=["Current Price", "Target Low", "Target Mean", "Target High"]).copy()
    pe_ratio, pe_cov = weighted_harmonic_pe(df)
    fpe, fpe_cov = weighted_forward_pe(df)
    total_weight = df["Weight Decimal"].sum()
    listed = df["Yahoo Ticker"].map(required_quote_date).notna()
    missing_quote_weight = df.loc[listed & df["Current Price"].isna(), "Weight Decimal"].sum()

    def covered_return(column):
        """Weighted average over holdings that have the estimate (not zero-filled)."""
        rows = covered.dropna(subset=[column])
        weight = rows["Weight Decimal"].sum()
        return rows[f"Weighted {column}"].sum() / weight if weight > 0 else None

    prime_yfinance_tz_cache([etf])
    required = expected_completed_session_date(etf)
    ticker = yf.Ticker(etf, session=YAHOO_SESSION)
    price, day, source, history, history_source, issue = fetch_daily_prices(etf, ticker, required)
    retrieved = pd.Timestamp.now(tz="UTC").isoformat()
    print(f"ETF DATA {etf}: session={day}, close={source}, history={history_source}, "
          f"retrieved={retrieved}, {issue or 'OK'}")
    if not required or day != required or price is None:
        raise ReportIncompleteError(f"{etf}: ETF quote stale/missing: observed={day}; expected={required}")
    ytd = verified_adjusted_return(etf, history, day)
    return {
        "ETF": etf,
        "Total Holdings Used": len(df),
        "Covered Holdings": len(covered),
        "Total Weight Used": total_weight,
        "Missing Quote Weight": missing_quote_weight,
        "Covered Weight": covered["Weight Decimal"].sum(),
        "ETF YTD Return": ytd,
        "ETF Close": price,
        "ETF Close Session": day,
        "ETF Close Source": source,
        "ETF Close Retrieved UTC": retrieved,
        "ETF History Source": history_source,
        "ETF History End Session": history.index[-1].strftime("%Y-%m-%d") if not history.empty else None,
        "Raw Worst Case Return": covered_return("Low Return"),
        "Raw Mean Case Return": covered_return("Mean Return"),
        "Raw Best Case Return": covered_return("High Return"),
        "Raw Median Case Return": covered_return("Median Return"),
        "PE Ratio": pe_ratio,
        "PE Coverage Weight": pe_cov,
        "Forward PE": fpe,
        "Forward PE Coverage Weight": fpe_cov,
    }


def print_summary(s):
    print("\n" + "=" * 72); print(f"{s['ETF']} Analyst Target Implied 1-Year Performance"); print("=" * 72)
    print(f"Total holdings used: {s['Total Holdings Used']}")
    print(f"Covered holdings:    {s['Covered Holdings']}")
    print(f"Total weight used:   {s['Total Weight Used']:.2%}")
    print(f"Covered weight:      {s['Covered Weight']:.2%}")
    if s.get("ETF YTD Return") is not None and pd.notna(s.get("ETF YTD Return")): print(f"ETF YTD return:      {s['ETF YTD Return']:.2%}")
    print(f"Weighted PE ratio:   {s['PE Ratio']:.2f}x, coverage {s['PE Coverage Weight']:.2%}" if s.get("PE Ratio") is not None and pd.notna(s.get("PE Ratio")) else "Weighted PE ratio:   unavailable")
    print(f"Weighted forward PE: {s['Forward PE']:.2f}x, coverage {s['Forward PE Coverage Weight']:.2%}" if s.get("Forward PE") is not None and pd.notna(s.get("Forward PE")) else "Weighted forward PE: unavailable")
    print("\nImplied ETF return, weighted over covered holdings only:")
    for label, key in (("Worst", "Raw Worst Case Return"), ("Mean", "Raw Mean Case Return"),
                       ("Best", "Raw Best Case Return"), ("Median", "Raw Median Case Return")):
        print(f"{label} case: " + (f"{s[key]:.2%}" if s[key] is not None else "unavailable"))

# ============================================================
# FEAR/GREED + VIX
# ============================================================

def build_vix_summary(periods=(20, 10, 5, 3)):
    try:
        prime_yfinance_tz_cache(["^VIX"])
        vix = yf.Ticker("^VIX", session=YAHOO_SESSION).history(
            period="25y", auto_adjust=False, actions=False, raise_errors=True,
        )
        if vix is None or vix.empty: raise ValueError("No VIX data returned")
        if isinstance(vix.columns, pd.MultiIndex):
            close_cols = [c for c in vix.columns if c[0] == "Close"]
            vix = vix[close_cols[0]].to_frame("VIX")
        else:
            vix = vix[["Close"]].rename(columns={"Close": "VIX"})
        vix = vix.dropna(); vix.index = pd.to_datetime(vix.index)
        rows = []
        for years in periods:
            end = vix.index.max(); start = end - pd.DateOffset(years=years); subset = vix[vix.index >= start]["VIX"].dropna(); latest = subset.iloc[-1]
            rows.append({"Period": f"Last {years} Years", "Start Date": subset.index.min().date(), "End Date": subset.index.max().date(), "Trading Days": len(subset), "Median": subset.median(), "30th Percentile": np.percentile(subset, 30), "70th Percentile": np.percentile(subset, 70), "Mean": subset.mean(), "Min": subset.min(), "Max": subset.max(), "Latest VIX": latest, "Percentile Rank": (subset < latest).mean() * 100})
        summary = pd.DataFrame(rows)
        for c in ["Median", "30th Percentile", "70th Percentile", "Mean", "Min", "Max", "Latest VIX", "Percentile Rank"]: summary[c] = summary[c].round(2)
        return summary, None
    except Exception as e: return pd.DataFrame(), repr(e)


def fear_greed_rating_from_score(score):
    s = safe_float_value(score)
    if s is None: return None
    if s <= 24: return "Extreme Fear"
    if s <= 44: return "Fear"
    if s <= 55: return "Neutral"
    if s <= 75: return "Greed"
    return "Extreme Greed"


def parse_cnn_timestamp(ts):
    try:
        v = safe_float_value(ts)
        if v is None: return None
        dt = pd.to_datetime(v, unit="ms" if v > 10_000_000_000 else "s", utc=True)
        return dt.tz_convert("America/Toronto").strftime("%Y-%m-%d %H:%M")
    except Exception: return None


def build_fear_greed_summary():
    urls = ["https://production.dataviz.cnn.io/index/fearandgreed/graphdata", "https://production.dataviz.cnn.io/index/fearandgreed/graphdata/2020-01-01"]
    headers = dict(HEADERS); headers["Referer"] = "https://www.cnn.com/markets/fear-and-greed"
    last_error = None
    for url in urls:
        try:
            data = requests.get(url, headers=headers, timeout=30).json()
            fg = data.get("fear_and_greed") or data.get("fearAndGreed") or data.get("fear_and_greed_now") or {}
            if not isinstance(fg, dict): continue
            score = safe_float_value(fg.get("score") or fg.get("value") or fg.get("current_score") or fg.get("fearGreedScore"))
            if score is None: continue
            rating = fg.get("rating") or fg.get("classification") or fg.get("status") or fear_greed_rating_from_score(score)
            timestamp = fg.get("timestamp") or fg.get("lastUpdated") or fg.get("asOf") or data.get("timestamp")
            as_of = parse_cnn_timestamp(timestamp) or pd.Timestamp.now(tz="America/Toronto").strftime("%Y-%m-%d %H:%M")
            return pd.DataFrame([{"Metric": "CNN Fear & Greed Index", "Score": score, "Rating": rating, "As of": as_of, "Source": "CNN"}]), None
        except Exception as e: last_error = repr(e)
    return pd.DataFrame(), last_error or "No usable CNN Fear & Greed data returned."

# ============================================================

# ============================================================
# EXCEL EXPORT + PE HISTORY
# ============================================================

REPORT_VERSION = "forward-pe-dashboard-v13-market-data-reliability"
PE_HISTORY_PATH = OUTPUT_DIR / "ETF_PE_history.xlsx"
REPORT_PATH = OUTPUT_DIR / "ETF_analyst_report.xlsx"


def get_report_years():
    current_year = pd.Timestamp(expected_us_close_date()).year
    return current_year - 1, current_year, current_year + 1


def roll_history_to_sessions(old_df):
    """Move rows saved on weekends/holidays to the session their closes belong to.

    A row originally saved on that session wins over one rolled back onto it.
    """
    old_df = old_df.dropna(subset=["Date", "ETF"]).copy()
    sessions = old_df["Date"].map(us_session_on_or_before)
    rolled = sessions != old_df["Date"]
    old_df["Date"] = sessions
    return pd.concat([old_df[rolled], old_df[~rolled]]).drop_duplicates(["Date", "ETF"], keep="last")


def pe_comparable(coverage, missing_quote_weight=None):
    """Whether an ETF-level PE covers enough of the fund to compare across days."""
    if coverage is not None and pd.notna(coverage) and coverage < MIN_REPORTED_COVERAGE:
        return False
    return not (missing_quote_weight is not None and pd.notna(missing_quote_weight)
                and missing_quote_weight > MAX_MISSING_QUOTE_WEIGHT)


def update_pe_history(summaries, history_path=None):
    history_path = Path(history_path) if history_path else PE_HISTORY_PATH
    history_path.parent.mkdir(parents=True, exist_ok=True)
    # Key by market session, not run date, so holiday runs add no false observation.
    session = pd.Timestamp(expected_us_close_date()).date()

    new_df = pd.DataFrame([
        {
            "Date": session,
            "ETF": s.get("ETF"),
            "PE Ratio": s.get("PE Ratio"),
            "Forward PE": s.get("Forward PE"),
            "PE coverage": s.get("PE Coverage Weight"),
            "Forward PE coverage": s.get("Forward PE Coverage Weight"),
            "YTD": s.get("ETF YTD Return"),
            "Covered Weight": s.get("Covered Weight"),
            "Missing Quote Weight": s.get("Missing Quote Weight"),
        }
        for s in summaries
    ])

    if history_path.exists():
        try:
            old_df = pd.read_excel(history_path)
            old_df["Date"] = pd.to_datetime(old_df["Date"], errors="coerce").dt.date
            combined = pd.concat([roll_history_to_sessions(old_df), new_df], ignore_index=True)
        except Exception as e:
            raise RuntimeError(
                f"Could not read existing PE history at {history_path}. "
                "Refusing to rebuild/overwrite it."
            ) from e
    else:
        combined = new_df

    combined = combined.dropna(subset=["Date", "ETF"], how="any")
    combined = combined.drop_duplicates(subset=["Date", "ETF"], keep="last")
    combined = combined.sort_values(["ETF", "Date"]).reset_index(drop=True)

    temp_path = history_path.with_name(history_path.name + ".tmp.xlsx")
    try:
        combined.to_excel(temp_path, index=False)
        temp_path.replace(history_path)
    finally:
        if temp_path.exists():
            temp_path.unlink()

    print(f"Saved PE history: {history_path}")
    return combined


def load_pe_history(history_path=None):
    history_path = Path(history_path) if history_path else PE_HISTORY_PATH
    if not history_path.exists():
        return pd.DataFrame(columns=["Date", "ETF", "PE Ratio", "Forward PE"])

    try:
        hist = pd.read_excel(history_path)
        hist["Date"] = pd.to_datetime(hist["Date"], errors="coerce")
        hist = hist.dropna(subset=["Date", "ETF"])
        return hist.sort_values(["ETF", "Date"])
    except Exception as e:
        print(f"Could not load PE history: {e}")
        return pd.DataFrame(columns=["Date", "ETF", "PE Ratio", "Forward PE"])


def build_excel_summary_rows(summary_df):
    rows = []
    for _, r in summary_df.iterrows():
        etf = r["ETF"]
        if "ETF Close" in r.index:
            current_price = positive_float(r["ETF Close"])
            if current_price is None or r.get("ETF Close Session") != expected_completed_session_date(etf):
                raise ReportIncompleteError(f"{etf}: ETF quote no longer matches the completed session")
        else:
            current_price = get_etf_current_price(etf)
        total_weight = safe_float_value(r.get("Total Weight Used")) or 1.0
        covered_weight = safe_float_value(r.get("Covered Weight"))
        returns_ok = covered_weight is None or covered_weight / total_weight >= MIN_REPORTED_COVERAGE

        def shown_return(key):
            return r.get(key) if returns_ok else None

        def shown_pe(key, coverage_key):
            coverage = safe_float_value(r.get(coverage_key))
            coverage = coverage / total_weight if coverage is not None else None
            return r.get(key) if pe_comparable(coverage, r.get("Missing Quote Weight")) else None

        worst_return = shown_return("Raw Worst Case Return")

        rows.append({
            "ETF": etf,
            "reliable": r.get("Covered Weight"),
            "YTD": r.get("ETF YTD Return"),
            "Average": shown_return("Raw Mean Case Return"),
            "Median": shown_return("Raw Median Case Return"),
            "WORST": worst_return,
            "BEST": shown_return("Raw Best Case Return"),
            "Current pr": current_price,
            "worst price": current_price * (1 + worst_return)
            if current_price is not None and pd.notna(worst_return)
            else None,
            "PE Ratio": shown_pe("PE Ratio", "PE Coverage Weight"),
            "PE coverage": r.get("PE Coverage Weight"),
            "Forward PE": shown_pe("Forward PE", "Forward PE Coverage Weight"),
            "Forward PE coverage": r.get("Forward PE Coverage Weight"),
        })

    return pd.DataFrame(rows)


def prepare_detail_sheet(details):
    df = details.copy()

    # Export must be a pure formatting step. Yahoo data was already fetched in
    # add_yahoo_targets(); retrying missing values here caused serial duplicate
    # network calls every time detail/overlap sheets were built.
    if "Growth Last Year" not in df.columns:
        df["Growth Last Year"] = np.nan

    out = pd.DataFrame()
    out["Ticker"] = df["Yahoo Ticker"]
    out["% of Portfolio"] = df["Weight Decimal"]
    out["YTD"] = df["YTD Return"]
    out["Worst"] = df["Low Return"]
    out["Average"] = df["Mean Return"]
    out["Median"] = df["Median Return"]
    out["Best"] = df["High Return"]
    out["Current"] = df["Current Price"]
    out["Current PE"] = df["Trailing PE"]
    out["Forward PE"] = df["Forward PE"]
    out["Growth Last Year"] = df["Growth Last Year"]
    out["Growth This Year Est"] = df["Growth This Year Est"]
    out["Growth Next Year Est"] = df["Growth Next Year Est"]
    out["Target Ticker"] = df["Yahoo Ticker"]
    out["Worst Target"] = df["Target Low"]
    out["Average Target"] = df["Target Mean"]
    out["Median Target"] = df["Target Median"]
    out["Best Target"] = df["Target High"]
    out["EPS Last Year"] = df["EPS Last Year"]
    out["EPS This Year Est Avg"] = df["EPS This Year Est Avg"]
    out["EPS Next Year Est Avg"] = df["EPS Next Year Est Avg"]
    out["Target Source"] = df["Target Source"] if "Target Source" in df.columns else ""

    return out.sort_values("% of Portfolio", ascending=False).reset_index(drop=True)


def _write_number_or_dash(ws, row, col, val, num_fmt, dash_fmt):
    if val is not None and pd.notna(val):
        ws.write_number(row, col, float(val), num_fmt)
    else:
        ws.write(row, col, "-", dash_fmt)


def _build_forward_pe_dashboard_stats(hist_1y):
    rows = []
    if hist_1y is None or hist_1y.empty:
        return pd.DataFrame()

    for etf, group in hist_1y.groupby("ETF", sort=False):
        g = group.sort_values("Date").copy()
        values = pd.to_numeric(g.get("Forward PE"), errors="coerce").dropna()
        if values.empty:
            continue

        current = float(values.iloc[-1])
        avg = float(values.mean())
        low = float(values.min())
        high = float(values.max())
        premium = (current / avg - 1.0) if avg not in [0, None] else None
        percentile = float((values <= current).mean())

        coverage = None
        if "Forward PE coverage" in g.columns:
            coverage_values = pd.to_numeric(
                g.loc[values.index, "Forward PE coverage"], errors="coerce").dropna()
            if not coverage_values.empty:
                coverage = float(coverage_values.iloc[-1])

        if premium is None or pd.isna(premium):
            status = "N/A"
        elif premium >= 0.05:
            status = "Above 1Y Avg"
        elif premium <= -0.05:
            status = "Below 1Y Avg"
        else:
            status = "Near 1Y Avg"
        if values.index[-1] != g.index[-1]:
            # The newest run lacked coverage; do not present an older value as today's.
            status = f"Last OK {pd.Timestamp(g.loc[values.index[-1], 'Date']):%Y-%m-%d}"

        rows.append({
            "ETF": str(etf),
            "Current Forward PE": current,
            "1Y Avg": avg,
            "1Y Low": low,
            "1Y High": high,
            "Premium/(Discount)": premium,
            "History Percentile": percentile,
            "Forward PE Coverage": coverage,
            "Observations": int(len(values)),
            "Status": status,
        })

    return pd.DataFrame(rows)


def _write_summary_pe_history_data_and_charts(workbook, worksheet, writer, pe_history, chart_start_row, start_col=1):
    title_fmt = workbook.add_format({"bold": True, "font_size": 12})

    if pe_history is None or pe_history.empty:
        worksheet.write(chart_start_row, start_col, "PE history charts will appear after more runs are saved.")
        forward_ws = workbook.add_worksheet("Forward PE")
        writer.sheets["Forward PE"] = forward_ws
        forward_ws.hide_gridlines(2)
        forward_ws.merge_range("A1:P2", "Forward PE Dashboard", workbook.add_format({
            "bold": True, "font_size": 22, "font_color": "#FFFFFF",
            "bg_color": "#0B1F33", "align": "left", "valign": "vcenter",
        }))
        forward_ws.write("A4", "Forward PE history charts will appear after more runs are saved.")
        return

    hist = pe_history.copy()
    hist["Date"] = pd.to_datetime(hist["Date"], errors="coerce")
    hist = hist.dropna(subset=["Date", "ETF"])
    for pe_col, coverage_col in (("PE Ratio", "PE coverage"), ("Forward PE", "Forward PE coverage")):
        if coverage_col in hist.columns:
            missing = hist.get("Missing Quote Weight", pd.Series(np.nan, index=hist.index))
            usable = [pe_comparable(c, m) for c, m in zip(hist[coverage_col], missing)]
            hist[pe_col] = pd.to_numeric(hist[pe_col], errors="coerce").where(usable)

    cutoff = pd.Timestamp.now(tz="America/Toronto").tz_localize(None) - pd.DateOffset(years=1)
    hist_1y = hist[hist["Date"] >= cutoff].copy()
    if hist_1y.empty:
        hist_1y = hist.copy()

    hist_1y = hist_1y.sort_values(["ETF", "Date"]).reset_index(drop=True)
    hist_1y["_Forward PE 1Y Avg"] = hist_1y.groupby("ETF")["Forward PE"].transform(
        lambda s: pd.to_numeric(s, errors="coerce").mean()
    )
    hist_1y["_Forward PE Latest"] = np.nan
    for etf, idx in hist_1y.groupby("ETF").groups.items():
        positions = list(idx)
        valid = [
            pos for pos in positions
            if pd.notna(pd.to_numeric(pd.Series([hist_1y.loc[pos, "Forward PE"]]), errors="coerce").iloc[0])
        ]
        if valid:
            last_pos = valid[-1]
            hist_1y.loc[last_pos, "_Forward PE Latest"] = hist_1y.loc[last_pos, "Forward PE"]

    data_sheet_name = "PE_History_Data"
    data_ws = workbook.add_worksheet(data_sheet_name)
    writer.sheets[data_sheet_name] = data_ws
    data_ws.hide()

    headers = [
        "Date", "ETF", "PE Ratio", "Forward PE", "PE coverage", "Forward PE coverage",
        "YTD", "Covered Weight", "Forward PE 1Y Avg", "Forward PE Latest"
    ]
    for col, header in enumerate(headers):
        data_ws.write(0, col, header)

    date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd"})
    num_fmt = workbook.add_format({"num_format": "0.00"})
    pct_fmt = workbook.add_format({"num_format": "0.00%"})

    for r, (_, row) in enumerate(hist_1y.iterrows(), start=1):
        data_ws.write_datetime(r, 0, pd.Timestamp(row["Date"]).to_pydatetime(), date_fmt)
        data_ws.write(r, 1, row.get("ETF", ""))
        for col, key in ((2, "PE Ratio"), (3, "Forward PE")):
            # Leave gaps empty: Excel charts would plot a "-" text cell as zero.
            if pd.notna(row.get(key)):
                data_ws.write_number(r, col, float(row[key]), num_fmt)
        _write_number_or_dash(data_ws, r, 4, row.get("PE coverage"), pct_fmt, pct_fmt)
        _write_number_or_dash(data_ws, r, 5, row.get("Forward PE coverage"), pct_fmt, pct_fmt)
        _write_number_or_dash(data_ws, r, 6, row.get("YTD"), pct_fmt, pct_fmt)
        _write_number_or_dash(data_ws, r, 7, row.get("Covered Weight"), pct_fmt, pct_fmt)
        _write_number_or_dash(data_ws, r, 8, row.get("_Forward PE 1Y Avg"), num_fmt, num_fmt)
        latest = row.get("_Forward PE Latest")
        if latest is not None and pd.notna(latest):
            data_ws.write_number(r, 9, float(latest), num_fmt)
        else:
            data_ws.write_blank(r, 9, None)

    # Summary keeps Current PE history only.
    worksheet.write(chart_start_row, start_col, "Current PE history, last 1 year", title_fmt)

    etf_order = [e for e in ETFS if e in set(hist_1y["ETF"].astype(str))]
    etf_order += [e for e in hist_1y["ETF"].astype(str).unique() if e not in etf_order]

    for i, etf in enumerate(etf_order):
        summary_chart_row = chart_start_row + 2 + (i // 2) * 16
        summary_chart_col = start_col + (i % 2) * 8
        seq_positions = [
            j + 1
            for j, (_, row) in enumerate(hist_1y.iterrows())
            if str(row.get("ETF")) == etf
        ]
        if not seq_positions:
            continue

        first_row = min(seq_positions)
        last_row = max(seq_positions)

        current_chart = workbook.add_chart({"type": "line"})
        current_chart.add_series({
            "name": f"{etf} Current PE",
            "categories": [data_sheet_name, first_row, 0, last_row, 0],
            "values": [data_sheet_name, first_row, 2, last_row, 2],
            "line": {"color": "#4472C4", "width": 2.25},
            "marker": {"type": "circle", "size": 4, "border": {"color": "#4472C4"}, "fill": {"color": "#FFFFFF"}},
        })
        current_chart.set_title({"name": f"{etf} Current PE"})
        current_chart.set_x_axis({"name": "Date", "date_axis": True, "num_format": "mmm yyyy"})
        current_chart.set_y_axis({"name": "PE", "major_gridlines": {"visible": True}})
        current_chart.set_legend({"none": True})
        current_chart.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": "#D9E2F3"}})
        current_chart.set_plotarea({"fill": {"color": "#FFFFFF"}})
        current_chart.set_size({"width": 520, "height": 300})
        worksheet.insert_chart(summary_chart_row, summary_chart_col, current_chart)

    # ---------------- Forward PE Dashboard ----------------
    forward_ws = workbook.add_worksheet("Forward PE")
    writer.sheets["Forward PE"] = forward_ws
    forward_ws.hide_gridlines(2)
    forward_ws.set_tab_color("#1F4E78")
    forward_ws.set_zoom(90)
    forward_ws.set_column("A:A", 3)
    forward_ws.set_column("B:B", 11)
    forward_ws.set_column("C:F", 13)
    forward_ws.set_column("G:H", 17)
    forward_ws.set_column("I:I", 13)
    forward_ws.set_column("J:J", 18)
    forward_ws.set_column("K:P", 12)

    dashboard_title_fmt = workbook.add_format({
        "bold": True, "font_size": 22, "font_color": "#FFFFFF",
        "bg_color": "#0B1F33", "align": "left", "valign": "vcenter",
    })
    dashboard_subtitle_fmt = workbook.add_format({
        "font_size": 10, "font_color": "#D9E2F3",
        "bg_color": "#0B1F33", "align": "left", "valign": "vcenter",
    })
    kpi_label_fmt = workbook.add_format({
        "bold": True, "font_size": 9, "font_color": "#5B6573",
        "bg_color": "#F3F6FA", "align": "center", "valign": "vcenter",
        "top": 1, "left": 1, "right": 1, "border_color": "#D9E2F3",
    })
    kpi_value_fmt = workbook.add_format({
        "bold": True, "font_size": 18, "font_color": "#0B1F33",
        "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter",
        "bottom": 1, "left": 1, "right": 1, "border_color": "#D9E2F3",
    })
    table_header_fmt = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#1F4E78",
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#D9E2F3",
    })
    table_text_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
    })
    table_num_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "num_format": '0.0x',
    })
    table_pct_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "num_format": "0.0%",
    })
    table_int_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "num_format": "0",
    })
    status_above_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "font_color": "#9C0006", "bg_color": "#FFC7CE",
    })
    status_near_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "font_color": "#9C6500", "bg_color": "#FFEB9C",
    })
    status_below_fmt = workbook.add_format({
        "align": "center", "valign": "vcenter", "border": 1, "border_color": "#E7ECF2",
        "font_color": "#006100", "bg_color": "#C6EFCE",
    })
    section_header_fmt = workbook.add_format({
        "bold": True, "font_size": 12, "font_color": "#FFFFFF",
        "bg_color": "#1F4E78", "align": "left", "valign": "vcenter",
    })

    forward_ws.merge_range("A1:P2", "Forward PE Dashboard", dashboard_title_fmt)
    forward_ws.merge_range(
        "A3:P3",
        "1-year valuation context • Premium/(Discount) compares current Forward PE with its own 1Y average • Percentile shows where today sits in the 1Y history",
        dashboard_subtitle_fmt,
    )

    stats = _build_forward_pe_dashboard_stats(hist_1y)
    tracked_count = int(len(stats))
    median_fpe = float(stats["Current Forward PE"].median()) if not stats.empty else None
    avg_premium = float(stats["Premium/(Discount)"].dropna().mean()) if not stats.empty and stats["Premium/(Discount)"].notna().any() else None
    median_pctile = float(stats["History Percentile"].median()) if not stats.empty else None

    kpis = [
        ("ETFs Tracked", tracked_count, "count"),
        ("Median Forward PE", median_fpe, "multiple"),
        ("Avg vs 1Y Mean", avg_premium, "percent"),
        ("Median History Percentile", median_pctile, "percent"),
    ]
    kpi_blocks = [("B5:D5", "B6:D7"), ("F5:H5", "F6:H7"), ("J5:L5", "J6:L7"), ("N5:P5", "N6:P7")]
    for (label, value, kind), (label_rng, value_rng) in zip(kpis, kpi_blocks):
        forward_ws.merge_range(label_rng, label, kpi_label_fmt)
        if value is None or (isinstance(value, float) and pd.isna(value)):
            display = "-"
        elif kind == "count":
            display = str(int(value))
        elif kind == "multiple":
            display = f"{value:.1f}x"
        else:
            display = f"{value:.0%}"
        forward_ws.merge_range(value_rng, display, kpi_value_fmt)

    forward_ws.merge_range("B9:J9", "Forward PE Cross-Section", section_header_fmt)

    table_headers = [
        "ETF", "Current", "1Y Avg", "1Y Low", "1Y High",
        "Premium/(Discount)", "Percentile", "Coverage", "Obs.", "Status"
    ]
    table_row = 9  # zero-based row 10
    for col, header in enumerate(table_headers, start=1):
        forward_ws.write(table_row, col, header, table_header_fmt)

    if not stats.empty:
        stats_display = stats.sort_values("Premium/(Discount)", ascending=False, na_position="last").reset_index(drop=True)
        for i, row in stats_display.iterrows():
            r = table_row + 1 + i
            forward_ws.write(r, 1, row["ETF"], table_text_fmt)
            _write_number_or_dash(forward_ws, r, 2, row["Current Forward PE"], table_num_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 3, row["1Y Avg"], table_num_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 4, row["1Y Low"], table_num_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 5, row["1Y High"], table_num_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 6, row["Premium/(Discount)"], table_pct_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 7, row["History Percentile"], table_pct_fmt, table_text_fmt)
            _write_number_or_dash(forward_ws, r, 8, row["Forward PE Coverage"], table_pct_fmt, table_text_fmt)
            forward_ws.write_number(r, 9, int(row["Observations"]), table_int_fmt)
            status = row["Status"]
            status_fmt = status_near_fmt
            if status == "Above 1Y Avg":
                status_fmt = status_above_fmt
            elif status == "Below 1Y Avg":
                status_fmt = status_below_fmt
            forward_ws.write(r, 10, status, status_fmt)

        first_data_excel = table_row + 2
        last_data_excel = table_row + 1 + len(stats_display)
        forward_ws.conditional_format(
            f"G{first_data_excel}:G{last_data_excel}",
            {"type": "3_color_scale", "min_color": "#C6EFCE", "mid_color": "#FFFFFF", "max_color": "#FFC7CE"},
        )
        forward_ws.conditional_format(
            f"H{first_data_excel}:H{last_data_excel}",
            {"type": "data_bar", "bar_color": "#5B9BD5"},
        )
        forward_ws.conditional_format(
            f"I{first_data_excel}:I{last_data_excel}",
            {"type": "data_bar", "bar_color": "#70AD47"},
        )

    charts_start_row = table_row + max(len(stats), 1) + 4
    forward_ws.merge_range(charts_start_row - 1, 1, charts_start_row - 1, 15, "Forward PE History — Last 1 Year", section_header_fmt)

    for i, etf in enumerate(etf_order):
        chart_row = charts_start_row + (i // 2) * 17
        chart_col = 1 + (i % 2) * 8
        seq_positions = [
            j + 1
            for j, (_, row) in enumerate(hist_1y.iterrows())
            if str(row.get("ETF")) == etf
        ]
        if not seq_positions:
            continue

        first_row = min(seq_positions)
        last_row = max(seq_positions)
        etf_stats = stats[stats["ETF"] == etf]
        current = float(etf_stats.iloc[0]["Current Forward PE"]) if not etf_stats.empty else None
        avg = float(etf_stats.iloc[0]["1Y Avg"]) if not etf_stats.empty else None
        chart_title = f"{etf} | {current:.1f}x vs {avg:.1f}x 1Y avg" if current is not None and avg is not None else f"{etf} Forward PE"

        forward_chart = workbook.add_chart({"type": "line"})
        forward_chart.add_series({
            "name": "Forward PE",
            "categories": [data_sheet_name, first_row, 0, last_row, 0],
            "values": [data_sheet_name, first_row, 3, last_row, 3],
            "line": {"color": "#4472C4", "width": 2.5},
            "marker": {"type": "circle", "size": 4, "border": {"color": "#4472C4"}, "fill": {"color": "#FFFFFF"}},
        })
        forward_chart.add_series({
            "name": "1Y Average",
            "categories": [data_sheet_name, first_row, 0, last_row, 0],
            "values": [data_sheet_name, first_row, 8, last_row, 8],
            "line": {"color": "#ED7D31", "width": 1.5, "dash_type": "dash"},
            "marker": {"type": "none"},
        })
        forward_chart.add_series({
            "name": "Latest",
            "categories": [data_sheet_name, first_row, 0, last_row, 0],
            "values": [data_sheet_name, first_row, 9, last_row, 9],
            "line": {"none": True},
            "marker": {"type": "diamond", "size": 8, "border": {"color": "#C00000"}, "fill": {"color": "#C00000"}},
            "data_labels": {"value": True, "num_format": '0.0x', "position": "above", "font": {"bold": True, "color": "#C00000"}},
        })
        forward_chart.set_title({"name": chart_title, "name_font": {"bold": True, "color": "#0B1F33"}})
        forward_chart.set_x_axis({
            "date_axis": True, "num_format": "mmm yy",
            "line": {"color": "#B4C6E7"},
            "label_position": "low",
        })
        forward_chart.set_y_axis({
            "name": "Forward PE", "num_format": '0.0x',
            "major_gridlines": {"visible": True, "line": {"color": "#E7ECF2"}},
            "line": {"color": "#B4C6E7"},
        })
        forward_chart.set_legend({"position": "bottom", "font": {"size": 9}})
        forward_chart.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": "#D9E2F3"}})
        forward_chart.set_plotarea({"fill": {"color": "#FFFFFF"}, "border": {"none": True}})
        forward_chart.set_size({"width": 560, "height": 300})
        forward_ws.insert_chart(chart_row, chart_col, forward_chart)

    forward_ws.freeze_panes(table_row + 1, 1)


def _make_edge_formats(workbook):
    base = {"border": 1, "align": "center", "valign": "vcenter"}
    return {
        "top_left": workbook.add_format({**base, "top": 2, "left": 2}),
        "top": workbook.add_format({**base, "top": 2}),
        "top_right": workbook.add_format({**base, "top": 2, "right": 2}),
        "left": workbook.add_format({**base, "left": 2}),
        "right": workbook.add_format({**base, "right": 2}),
        "bottom_left": workbook.add_format({**base, "bottom": 2, "left": 2}),
        "bottom": workbook.add_format({**base, "bottom": 2}),
        "bottom_right": workbook.add_format({**base, "bottom": 2, "right": 2}),
    }


def _apply_thick_outer_block(ws, edge_formats, first_row, first_col, last_row, last_col):
    """Apply a thick outside border to a rectangular section without changing inner cell formats."""
    for r in range(first_row, last_row + 1):
        for c in range(first_col, last_col + 1):
            if r == first_row and c == first_col:
                fmt = edge_formats["top_left"]
            elif r == first_row and c == last_col:
                fmt = edge_formats["top_right"]
            elif r == last_row and c == first_col:
                fmt = edge_formats["bottom_left"]
            elif r == last_row and c == last_col:
                fmt = edge_formats["bottom_right"]
            elif r == first_row:
                fmt = edge_formats["top"]
            elif r == last_row:
                fmt = edge_formats["bottom"]
            elif c == first_col:
                fmt = edge_formats["left"]
            elif c == last_col:
                fmt = edge_formats["right"]
            else:
                continue

            ws.conditional_format(r, c, r, c, {"type": "no_blanks", "format": fmt})
            ws.conditional_format(r, c, r, c, {"type": "blanks", "format": fmt})






def _excel_quote_sheet_name(sheet_name):
    """Return a safely quoted Excel sheet reference name."""
    return str(sheet_name).replace("'", "''")



def _write_etf_overlap_sheet(workbook, writer, all_details, etf_sheet_map):
    """
    ETF Overlap tab, corrected version.

    What it does:
      1. Uses the same ticker + weight data written to each ETF tab by prepare_detail_sheet().
      2. Precomputes all ETF pair overlaps in Python.
      3. Uses minimum-weight overlap as the main overlap method:
           overlap = SUM(MIN(weight_in_ETF_1, weight_in_ETF_2))
         Example: ETF A NVDA 60%, META 40%; ETF B NVDA 40%, META 60% => overlap = 40% + 40% = 80%.
      4. Puts the ETF dropdown list on a separate hidden sheet so it cannot be overwritten.
      5. Visible ETF Overlap tab uses simple INDEX/MATCH formulas only.
    """

    try:
        workbook.set_calc_mode("auto")
    except Exception:
        pass

    # ---------------- Formats ----------------
    title_fmt = workbook.add_format({"bold": True, "font_size": 14, "align": "left", "valign": "vcenter"})
    label_fmt = workbook.add_format({"bold": True, "border": 1, "align": "left", "valign": "vcenter", "bg_color": "#E2F0D9"})
    input_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "bg_color": "#FFF2CC"})
    header_fmt = workbook.add_format({"bold": True, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#D9EAF7"})
    text_fmt = workbook.add_format({"border": 1, "align": "left", "valign": "vcenter"})
    center_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter"})
    number_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    pct_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%"})
    note_fmt = workbook.add_format({"italic": True, "font_color": "#666666"})

    # ---------------- Build temporary ETF holdings from each ETF tab's source data ----------------
    details_by_etf = {}
    for details in all_details:
        if details is None or details.empty or "ETF" not in details.columns:
            continue
        vals = details["ETF"].dropna().astype(str).unique()
        if len(vals) > 0:
            details_by_etf[str(vals[0])] = details

    etf_holdings = {}
    etf_names = []

    for item in etf_sheet_map:
        etf_label = str(item.get("etf", "")).strip()
        sheet_name = str(item.get("sheet_name", "")).strip()
        details = details_by_etf.get(etf_label)

        if not sheet_name or details is None or details.empty:
            continue

        # This is exactly what each ETF tab writes: column A = Ticker, column B = % of Portfolio.
        try:
            tab_df = prepare_detail_sheet(details)
        except Exception:
            continue

        if tab_df.empty or "Ticker" not in tab_df.columns or "% of Portfolio" not in tab_df.columns:
            continue

        ticker_map = {}
        for _, row in tab_df.iterrows():
            ticker = str(row.get("Ticker", "")).strip().upper()
            if not ticker or ticker.lower() in {"nan", "none", "-", "--"}:
                continue

            weight = safe_float_value(row.get("% of Portfolio"))
            if weight is None or pd.isna(weight) or weight <= 0:
                continue

            name = ticker
            if "Yahoo Ticker" in details.columns and "Name" in details.columns:
                try:
                    m = details[details["Yahoo Ticker"].astype(str).str.upper().str.strip() == ticker]
                    if not m.empty:
                        nv = m.iloc[0].get("Name", ticker)
                        if pd.notna(nv) and str(nv).strip():
                            name = str(nv).strip()
                except Exception:
                    pass

            if ticker not in ticker_map:
                ticker_map[ticker] = {"Ticker": ticker, "Name": name, "Weight": float(weight)}
            else:
                ticker_map[ticker]["Weight"] += float(weight)
                if ticker_map[ticker]["Name"] == ticker and name != ticker:
                    ticker_map[ticker]["Name"] = name

        rows = sorted(ticker_map.values(), key=lambda x: x["Weight"], reverse=True)
        if rows:
            etf_holdings[sheet_name] = rows
            etf_names.append(sheet_name)

    etf_names = list(dict.fromkeys(etf_names))

    # ---------------- Visible tab ----------------
    ws = workbook.add_worksheet("ETF Overlap")
    writer.sheets["ETF Overlap"] = ws
    ws.write(0, 0, "ETF Overlap", title_fmt)

    if len(etf_names) < 2:
        ws.write(2, 0, "Need at least two ETF sheets to calculate overlap.", text_fmt)
        return

    default_1 = "QQQ" if "QQQ" in etf_names else etf_names[0]
    default_2 = "XLK" if "XLK" in etf_names and "XLK" != default_1 else next((x for x in etf_names if x != default_1), etf_names[0])

    # ---------------- Hidden ETF dropdown list, separate sheet so it cannot be overwritten ----------------
    list_ws = workbook.add_worksheet("Overlap_Lists")
    writer.sheets["Overlap_Lists"] = list_ws
    list_ws.write(0, 0, "ETF List", header_fmt)
    for i, etf in enumerate(etf_names, start=1):
        list_ws.write(i, 0, etf)
    list_ws.hide()
    list_last_row = len(etf_names) + 1

    # ---------------- Hidden temporary holdings sheet ----------------
    temp_ws = workbook.add_worksheet("Overlap_Tickers")
    writer.sheets["Overlap_Tickers"] = temp_ws
    temp_headers = ["ETF", "Ticker", "Name", "Weight"]
    for c, h in enumerate(temp_headers):
        temp_ws.write(0, c, h, header_fmt)

    temp_row = 1
    for etf in etf_names:
        for r in etf_holdings[etf]:
            temp_ws.write(temp_row, 0, etf)
            temp_ws.write(temp_row, 1, r["Ticker"])
            temp_ws.write(temp_row, 2, r["Name"])
            temp_ws.write_number(temp_row, 3, r["Weight"], pct_fmt)
            temp_row += 1
    temp_ws.set_column("A:A", 14)
    temp_ws.set_column("B:B", 14)
    temp_ws.set_column("C:C", 36)
    temp_ws.set_column("D:D", 14)
    temp_ws.hide()

    # ---------------- Python precomputed pair overlap ----------------
    pair_rows = []
    summary_rows = []
    pair_summary = {}

    for etf1 in etf_names:
        h1 = {r["Ticker"]: r for r in etf_holdings[etf1]}
        for etf2 in etf_names:
            if etf1 == etf2:
                continue

            h2 = {r["Ticker"]: r for r in etf_holdings[etf2]}
            common = sorted(
                set(h1).intersection(h2),
                key=lambda t: min(h1[t]["Weight"], h2[t]["Weight"]),
                reverse=True,
            )

            overlap_weight = sum(min(h1[t]["Weight"], h2[t]["Weight"]) for t in common)
            raw_etf1_common_weight = sum(h1[t]["Weight"] for t in common)
            raw_etf2_common_weight = sum(h2[t]["Weight"] for t in common)

            summary = {
                "Pair Key": f"{etf1}|{etf2}",
                "ETF 1": etf1,
                "ETF 2": etf2,
                "Count": len(common),
                "Overlap Weight": overlap_weight,
                "Raw ETF 1 Common Weight": raw_etf1_common_weight,
                "Raw ETF 2 Common Weight": raw_etf2_common_weight,
            }
            pair_summary[(etf1, etf2)] = summary
            summary_rows.append(summary)

            for rank, ticker in enumerate(common, start=1):
                w1 = h1[ticker]["Weight"]
                w2 = h2[ticker]["Weight"]
                min_w = min(w1, w2)
                pair_rows.append({
                    "Pair Key": f"{etf1}|{etf2}",
                    "ETF 1": etf1,
                    "ETF 2": etf2,
                    "Rank": rank,
                    "Ticker": ticker,
                    "Name": h1[ticker].get("Name") or h2[ticker].get("Name") or ticker,
                    "ETF 1 Weight": w1,
                    "ETF 2 Weight": w2,
                    "Min Weight": min_w,
                    "Rank Key": f"{etf1}|{etf2}|{rank}",
                })

    # Hidden pair detail sheet.
    pair_ws = workbook.add_worksheet("Overlap_Pairs")
    writer.sheets["Overlap_Pairs"] = pair_ws
    pair_headers = ["Pair Key", "ETF 1", "ETF 2", "Rank", "Ticker", "Name", "ETF 1 Weight", "ETF 2 Weight", "Min Weight", "Rank Key"]
    for c, h in enumerate(pair_headers):
        pair_ws.write(0, c, h, header_fmt)

    for r, row in enumerate(pair_rows, start=1):
        pair_ws.write(r, 0, row["Pair Key"])
        pair_ws.write(r, 1, row["ETF 1"])
        pair_ws.write(r, 2, row["ETF 2"])
        pair_ws.write_number(r, 3, row["Rank"], number_fmt)
        pair_ws.write(r, 4, row["Ticker"])
        pair_ws.write(r, 5, row["Name"])
        pair_ws.write_number(r, 6, row["ETF 1 Weight"], pct_fmt)
        pair_ws.write_number(r, 7, row["ETF 2 Weight"], pct_fmt)
        pair_ws.write_number(r, 8, row["Min Weight"], pct_fmt)
        pair_ws.write(r, 9, row["Rank Key"])

    pair_ws.set_column("A:A", 24)
    pair_ws.set_column("B:C", 12)
    pair_ws.set_column("D:D", 8)
    pair_ws.set_column("E:E", 12)
    pair_ws.set_column("F:F", 36)
    pair_ws.set_column("G:I", 14)
    pair_ws.set_column("J:J", 28)
    pair_ws.hide()
    last_pair_row = max(len(pair_rows) + 1, 2)

    # Hidden summary lookup sheet.
    sum_ws = workbook.add_worksheet("Overlap_Summary")
    writer.sheets["Overlap_Summary"] = sum_ws
    sum_headers = ["Pair Key", "ETF 1", "ETF 2", "# Overlap", "Overlap Weight", "Raw ETF 1 Common Weight", "Raw ETF 2 Common Weight"]
    for c, h in enumerate(sum_headers):
        sum_ws.write(0, c, h, header_fmt)

    summary_rows = sorted(summary_rows, key=lambda x: (x["ETF 1"], x["ETF 2"]))
    for r, row in enumerate(summary_rows, start=1):
        sum_ws.write(r, 0, row["Pair Key"])
        sum_ws.write(r, 1, row["ETF 1"])
        sum_ws.write(r, 2, row["ETF 2"])
        sum_ws.write_number(r, 3, row["Count"], number_fmt)
        sum_ws.write_number(r, 4, row["Overlap Weight"], pct_fmt)
        sum_ws.write_number(r, 5, row["Raw ETF 1 Common Weight"], pct_fmt)
        sum_ws.write_number(r, 6, row["Raw ETF 2 Common Weight"], pct_fmt)
    sum_ws.hide()
    last_summary_row = max(len(summary_rows) + 1, 2)

    # ---------------- User input area ----------------
    ws.write(1, 0, "ETF 1", label_fmt)
    ws.write(1, 1, default_1, input_fmt)
    ws.write(2, 0, "ETF 2", label_fmt)
    ws.write(2, 1, default_2, input_fmt)
    ws.write(1, 3, "Select any two ETF tabs from this report.", note_fmt)
    ws.write(2, 3, "Main overlap uses SUM(MIN(weight in ETF 1, weight in ETF 2)).", note_fmt)

    validation_source = f"=Overlap_Lists!$A$2:$A${list_last_row}"
    ws.data_validation("B2", {"validate": "list", "source": validation_source})
    ws.data_validation("B3", {"validate": "list", "source": validation_source})

    # ---------------- Metrics ----------------
    default_summary = pair_summary.get((default_1, default_2), {
        "Count": 0,
        "Overlap Weight": 0,
        "Raw ETF 1 Common Weight": 0,
        "Raw ETF 2 Common Weight": 0,
    })

    pair_key_lookup = f"Overlap_Summary!$A$2:$A${last_summary_row}"
    count_lookup = f"Overlap_Summary!$D$2:$D${last_summary_row}"
    overlap_lookup = f"Overlap_Summary!$E$2:$E${last_summary_row}"
    raw1_lookup = f"Overlap_Summary!$F$2:$F${last_summary_row}"
    raw2_lookup = f"Overlap_Summary!$G$2:$G${last_summary_row}"

    ws.write(4, 0, "Metric", header_fmt)
    ws.write(4, 1, "Value", header_fmt)

    ws.write(5, 0, "Number of overlapping stocks", text_fmt)
    ws.write_formula(5, 1, f'=IFERROR(INDEX({count_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', number_fmt, default_summary["Count"])

    # The two ETF overlap percentages are equal by the user's requested min-weight method.
    ws.write(6, 0, "ETF 1 overlap weight, min method", text_fmt)
    ws.write_formula(6, 1, f'=IFERROR(INDEX({overlap_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', pct_fmt, default_summary["Overlap Weight"])

    ws.write(7, 0, "ETF 2 overlap weight, min method", text_fmt)
    ws.write_formula(7, 1, f'=IFERROR(INDEX({overlap_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', pct_fmt, default_summary["Overlap Weight"])

    ws.write(8, 0, "Overlap weight", text_fmt)
    ws.write_formula(8, 1, f'=IFERROR(INDEX({overlap_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', pct_fmt, default_summary["Overlap Weight"])

    ws.write(9, 0, "ETF 1 raw common-stock weight", text_fmt)
    ws.write_formula(9, 1, f'=IFERROR(INDEX({raw1_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', pct_fmt, default_summary["Raw ETF 1 Common Weight"])

    ws.write(10, 0, "ETF 2 raw common-stock weight", text_fmt)
    ws.write_formula(10, 1, f'=IFERROR(INDEX({raw2_lookup},MATCH($B$2&"|"&$B$3,{pair_key_lookup},0)),0)', pct_fmt, default_summary["Raw ETF 2 Common Weight"])

    # ---------------- Selected ticker-level table ----------------
    table_row = 12
    headers = ["Ticker", "Name", "ETF 1 Weight", "ETF 2 Weight", "Min Weight"]
    for c, h in enumerate(headers):
        ws.write(table_row, c, h, header_fmt)

    default_rows = [r for r in pair_rows if r["ETF 1"] == default_1 and r["ETF 2"] == default_2]
    rank_key_range = f"Overlap_Pairs!$J$2:$J${last_pair_row}"
    ticker_range = f"Overlap_Pairs!$E$2:$E${last_pair_row}"
    name_range = f"Overlap_Pairs!$F$2:$F${last_pair_row}"
    w1_range = f"Overlap_Pairs!$G$2:$G${last_pair_row}"
    w2_range = f"Overlap_Pairs!$H$2:$H${last_pair_row}"
    min_range = f"Overlap_Pairs!$I$2:$I${last_pair_row}"

    output_rows = 500
    for i in range(output_rows):
        r0 = table_row + 1 + i
        rank = i + 1
        rank_key_formula = f'$B$2&"|"&$B$3&"|"&{rank}'
        cached = default_rows[i] if i < len(default_rows) else None
        ws.write_formula(r0, 0, f'=IFERROR(INDEX({ticker_range},MATCH({rank_key_formula},{rank_key_range},0)),"")', text_fmt, cached["Ticker"] if cached else "")
        ws.write_formula(r0, 1, f'=IFERROR(INDEX({name_range},MATCH({rank_key_formula},{rank_key_range},0)),"")', text_fmt, cached["Name"] if cached else "")
        ws.write_formula(r0, 2, f'=IFERROR(INDEX({w1_range},MATCH({rank_key_formula},{rank_key_range},0)),"")', pct_fmt, cached["ETF 1 Weight"] if cached else "")
        ws.write_formula(r0, 3, f'=IFERROR(INDEX({w2_range},MATCH({rank_key_formula},{rank_key_range},0)),"")', pct_fmt, cached["ETF 2 Weight"] if cached else "")
        ws.write_formula(r0, 4, f'=IFERROR(INDEX({min_range},MATCH({rank_key_formula},{rank_key_range},0)),"")', pct_fmt, cached["Min Weight"] if cached else "")

    # ---------------- Static all-pair summary on the right, useful even if formulas are not recalculated ----------------
    summary_col = 6  # G
    summary_row = 4
    static_headers = ["ETF 1", "ETF 2", "# Overlap", "Overlap Weight", "Raw ETF 1 Common", "Raw ETF 2 Common"]
    for c, h in enumerate(static_headers):
        ws.write(summary_row, summary_col + c, h, header_fmt)

    for r, row in enumerate(summary_rows, start=summary_row + 1):
        ws.write(r, summary_col + 0, row["ETF 1"], text_fmt)
        ws.write(r, summary_col + 1, row["ETF 2"], text_fmt)
        ws.write_number(r, summary_col + 2, row["Count"], number_fmt)
        ws.write_number(r, summary_col + 3, row["Overlap Weight"], pct_fmt)
        ws.write_number(r, summary_col + 4, row["Raw ETF 1 Common Weight"], pct_fmt)
        ws.write_number(r, summary_col + 5, row["Raw ETF 2 Common Weight"], pct_fmt)

    if summary_rows:
        ws.autofilter(summary_row, summary_col, summary_row + len(summary_rows), summary_col + len(static_headers) - 1)

    ws.set_column("A:A", 30)
    ws.set_column("B:B", 38)
    ws.set_column("C:E", 16)
    ws.set_column("D:D", 16)
    ws.set_column("E:E", 16)
    ws.set_column("G:H", 14)
    ws.set_column("I:I", 12)
    ws.set_column("J:L", 18)
    ws.freeze_panes(table_row + 1, 0)

def export_excel_report(all_details, summaries, output_path=None, report_date=None, pe_history=None):
    output_path = Path(output_path) if output_path else REPORT_PATH

    if report_date is None:
        today = pd.Timestamp.now(tz="America/Toronto")
        report_date = f"{today.month}/{today.day}/{today.year}"

    last_year, current_year, next_year = get_report_years()

    summary_df = pd.DataFrame(summaries)
    summary_rows = build_excel_summary_rows(summary_df)
    quote_warnings = collect_missing_quote_warnings(all_details)
    fear_greed_summary, fear_greed_error = build_fear_greed_summary()
    vix_summary, vix_error = build_vix_summary()
    pe_history = load_pe_history() if pe_history is None else pe_history

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        workbook = writer.book
        try:
            workbook.set_calc_mode("auto")
        except Exception:
            pass

        header_fmt = workbook.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#E2F0D9"})
        header_white_fmt = workbook.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#FFFFFF"})
        section_fmt = workbook.add_format({"bold": True, "font_size": 12, "align": "left", "valign": "vcenter"})
        group_header_fmt = workbook.add_format({"bold": True, "align": "center", "valign": "vcenter", "border": 1, "bg_color": "#FFFFFF"})
        blank_no_border_fmt = workbook.add_format({"align": "center", "valign": "vcenter"})

        normal_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter"})
        text_fmt = workbook.add_format({"border": 1, "align": "left", "valign": "vcenter"})
        pct_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%"})
        pct_red_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%", "font_color": "#FF0000"})
        pct_green_fill_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%", "bg_color": "#C6E0B4"})
        money_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0.00"})
        money_red_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0.00", "font_color": "#FF0000"})
        number_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00"})
        int_fmt = workbook.add_format({"border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0"})
        total_pct_fmt = workbook.add_format({"bold": True, "border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%"})
        total_text_fmt = workbook.add_format({"bold": True, "border": 1, "align": "center", "valign": "vcenter"})
        edge_formats = _make_edge_formats(workbook)

        # ---------------- Summary sheet ----------------
        worksheet = workbook.add_worksheet("Summary")
        writer.sheets["Summary"] = worksheet

        # Summary sheet column layout is intentionally explicit.
        # Excel columns:
        # B ETF/date, C reliable, D YTD, E Average, F Median, G WORST, H BEST,
        # I Current pr, J worst price, K PE Ratio, L Forward PE,
        # M PE coverage, N Forward PE coverage.
        start_row = 3
        start_col = 1
        summary_columns = [
            ("B", report_date, None, header_fmt),
            ("C", "reliable", "reliable", pct_fmt),
            ("D", "YTD", "YTD", pct_fmt),
            ("E", "Average", "Average", pct_fmt),
            ("F", "Median", "Median", pct_fmt),
            ("G", "WORST", "WORST", pct_fmt),
            ("H", "BEST", "BEST", pct_fmt),
            ("I", "Current pr", "Current pr", money_fmt),
            ("J", "worst price", "worst price", money_red_fmt),
            ("K", "PE Ratio", "PE Ratio", number_fmt),
            ("L", "Forward PE", "Forward PE", number_fmt),
            ("M", "PE coverage", "PE coverage", pct_fmt),
            ("N", "Forward PE coverage", "Forward PE coverage", pct_fmt),
        ]

        worksheet.write(0, 1, "Summary order check: K=PE Ratio, L=Forward PE, M=PE coverage, N=Forward PE coverage", section_fmt)
        if quote_warnings:
            worksheet.write(1, 1,
                f"PARTIAL DATA: {len(quote_warnings)} missing/invalid holding close(s). "
                "Estimates exclude those holdings; see Data_Quality and Price_Audit.", section_fmt)
        worksheet.write(2, 1,
            f'Returns are weighted over covered holdings. "-" = coverage below {MIN_REPORTED_COVERAGE:.0%}, '
            f"or for PE more than {MAX_MISSING_QUOTE_WEIGHT:.0%} of the fund missing a verified close.")
        worksheet.write(start_row, start_col, report_date, header_fmt)
        for offset, (_excel_col, label, _key, _fmt) in enumerate(summary_columns[1:], start=1):
            worksheet.write(start_row, start_col + offset, label, header_white_fmt)

        # Hard override for Summary header cells. 0-indexed columns: K=10, L=11, M=12, N=13.
        worksheet.write(start_row, 10, "PE Ratio", header_white_fmt)
        worksheet.write(start_row, 11, "Forward PE", header_white_fmt)
        worksheet.write(start_row, 12, "PE coverage", header_white_fmt)
        worksheet.write(start_row, 13, "Forward PE coverage", header_white_fmt)

        for i, row in summary_rows.iterrows():
            r = start_row + 1 + i
            worksheet.write(r, start_col, row["ETF"], text_fmt)
            for offset, (_excel_col, _label, key, value_fmt) in enumerate(summary_columns[1:], start=1):
                _write_number_or_dash(worksheet, r, start_col + offset, row[key], value_fmt, normal_fmt)

            # Hard override for Summary value cells. This prevents any earlier layout code from keeping
            # Forward PE separated from PE Ratio.
            _write_number_or_dash(worksheet, r, 10, row["PE Ratio"], number_fmt, normal_fmt)
            _write_number_or_dash(worksheet, r, 11, row["Forward PE"], number_fmt, normal_fmt)
            _write_number_or_dash(worksheet, r, 12, row["PE coverage"], pct_fmt, normal_fmt)
            _write_number_or_dash(worksheet, r, 13, row["Forward PE coverage"], pct_fmt, normal_fmt)

        end_row = start_row + len(summary_rows)
        # Excel ranks text above any number, so "-" would otherwise match ">= 30%".
        worksheet.conditional_format(f"D5:H{end_row + 1}", {"type": "formula", "criteria": "=ISTEXT(D5)", "stop_if_true": True})
        worksheet.conditional_format(f"D5:H{end_row + 1}", {"type": "cell", "criteria": "<", "value": 0, "format": pct_red_fmt})
        worksheet.conditional_format(f"D5:H{end_row + 1}", {"type": "cell", "criteria": ">=", "value": 0.3, "format": pct_green_fill_fmt})

        fg_start = end_row + 4
        worksheet.write(fg_start, start_col, "Fear & Greed Index", section_fmt)
        if fear_greed_error:
            worksheet.write(fg_start + 1, start_col, f"Fear & Greed data unavailable: {fear_greed_error}", text_fmt)
            vix_start = fg_start + 4
        else:
            for j, h in enumerate(fear_greed_summary.columns, start_col):
                worksheet.write(fg_start + 1, j, h, header_white_fmt)
            for i, row in fear_greed_summary.iterrows():
                rr = fg_start + 2 + i
                for j, h in enumerate(fear_greed_summary.columns, start_col):
                    val = row[h]
                    if h == "Score":
                        worksheet.write_number(rr, j, float(val), number_fmt)
                    else:
                        worksheet.write(rr, j, str(val), text_fmt if h in ["Metric", "Rating", "Source"] else normal_fmt)
            vix_start = fg_start + 5

        worksheet.write(vix_start, start_col, "VIX percentile analysis", section_fmt)
        if vix_error:
            worksheet.write(vix_start + 1, start_col, f"VIX data unavailable: {vix_error}", text_fmt)
            chart_start = vix_start + 4
        else:
            for j, h in enumerate(vix_summary.columns, start_col):
                worksheet.write(vix_start + 1, j, h, header_white_fmt)
            for i, row in vix_summary.iterrows():
                rr = vix_start + 2 + i
                for j, h in enumerate(vix_summary.columns, start_col):
                    val = row[h]
                    if h == "Period":
                        worksheet.write(rr, j, val, text_fmt)
                    elif h in ["Start Date", "End Date"]:
                        worksheet.write(rr, j, str(val), normal_fmt)
                    elif h == "Trading Days":
                        worksheet.write_number(rr, j, int(val), int_fmt)
                    elif h == "Percentile Rank":
                        worksheet.write_number(rr, j, val / 100.0, pct_fmt)
                    else:
                        worksheet.write_number(rr, j, float(val), number_fmt)
            chart_start = vix_start + 2 + len(vix_summary) + 3

        _write_summary_pe_history_data_and_charts(workbook, worksheet, writer, pe_history, chart_start, start_col=start_col)

        worksheet.set_column("B:B", 14)
        worksheet.set_column("C:H", 12)
        worksheet.set_column("I:N", 14)
        worksheet.freeze_panes(start_row + 1, 0)

        # ---------------- ETF detail sheets ----------------
        etf_sheet_map = []

        for details in all_details:
            if details.empty:
                continue

            etf_values = details["ETF"].dropna().astype(str).unique()
            etf = etf_values[0] if len(etf_values) > 0 else f"ETF_{len(writer.sheets)}"

            safe_sheet_base = (
                etf.replace(".", "_").replace("/", "_").replace("\\", "_")
                .replace("?", "_").replace("*", "_").replace("[", "_")
                .replace("]", "_").replace(":", "_")
            )[:31]

            safe_sheet = safe_sheet_base or f"ETF_{len(writer.sheets)}"
            counter = 1
            used_sheets_lower = {name.lower() for name in writer.sheets.keys()}
            while safe_sheet.lower() in used_sheets_lower:
                suffix = f"_{counter}"
                safe_sheet = safe_sheet_base[:31 - len(suffix)] + suffix
                counter += 1

            detail = prepare_detail_sheet(details)
            ws = workbook.add_worksheet(safe_sheet)
            writer.sheets[safe_sheet] = ws
            etf_sheet_map.append({"etf": etf, "sheet_name": safe_sheet})

            ws.write(0, 0, report_date, group_header_fmt)
            ws.write(0, 1, "Weight", group_header_fmt)
            ws.write(0, 2, "YTD", group_header_fmt)
            ws.merge_range(0, 3, 0, 6, "Analyst Target Return", group_header_fmt)
            ws.write(0, 7, "", blank_no_border_fmt)
            ws.write(0, 8, "Price", group_header_fmt)
            ws.merge_range(0, 9, 0, 10, "PE ratio", group_header_fmt)
            ws.merge_range(0, 11, 0, 13, "Growth", group_header_fmt)
            ws.write(0, 14, "", blank_no_border_fmt)
            ws.merge_range(0, 15, 0, 18, "12-month estimate price target", group_header_fmt)
            ws.merge_range(0, 19, 0, 21, "EPS (Est Avg)", group_header_fmt)

            headers2 = [
                etf, "% of Portfolio", "YTD",
                "Worst", "Average", "Median", "Best", "",
                "Current",
                "Current", "Forward",
                str(last_year), str(current_year), str(next_year), "",
                "Worst", "Average", "Median", "Best",
                str(last_year), str(current_year), str(next_year),
            ]

            for c, h in enumerate(headers2):
                ws.write(1, c, h, blank_no_border_fmt if c in [7, 14] else header_white_fmt)

            data_start = 2
            for i, row in detail.iterrows():
                r = data_start + i
                ws.write(r, 0, row["Ticker"], text_fmt)
                _write_number_or_dash(ws, r, 1, row["% of Portfolio"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 2, row["YTD"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 3, row["Worst"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 4, row["Average"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 5, row["Median"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 6, row["Best"], pct_fmt, normal_fmt)
                ws.write(r, 7, "", blank_no_border_fmt)
                _write_number_or_dash(ws, r, 8, row["Current"], money_red_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 9, row["Current PE"], number_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 10, row["Forward PE"], number_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 11, row["Growth Last Year"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 12, row["Growth This Year Est"], pct_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 13, row["Growth Next Year Est"], pct_fmt, normal_fmt)
                ws.write(r, 14, row["Target Ticker"], text_fmt)
                _write_number_or_dash(ws, r, 15, row["Worst Target"], money_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 16, row["Average Target"], money_fmt, normal_fmt)
                if str(row.get("Target Source") or "").startswith("ALPHABET PROXY:"):
                    ws.write_comment(r, 16, row["Target Source"])
                _write_number_or_dash(ws, r, 17, row["Median Target"], money_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 18, row["Best Target"], money_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 19, row["EPS Last Year"], number_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 20, row["EPS This Year Est Avg"], number_fmt, normal_fmt)
                _write_number_or_dash(ws, r, 21, row["EPS Next Year Est Avg"], number_fmt, normal_fmt)

            total_row = data_start + len(detail) + 2
            first_excel_row = data_start + 1
            last_excel_row = data_start + len(detail)
            last_data_row = last_excel_row - 1

            ws.write(total_row, 0, "TOTAL", total_text_fmt)
            # Cached results are written too: phone/email previews never recalculate.
            weights = pd.to_numeric(detail["% of Portfolio"], errors="coerce").fillna(0.0)
            weight_range = f"B{first_excel_row}:B{last_excel_row}"
            ws.write_formula(total_row, 1, f"=SUM({weight_range})", total_pct_fmt, float(weights.sum()))
            for col, key in ((2, "YTD"), (3, "Worst"), (4, "Average"), (5, "Median"), (6, "Best")):
                letter = "ABCDEFG"[col]
                value_range = f"{letter}{first_excel_row}:{letter}{last_excel_row}"
                covered = f"SUMPRODUCT({weight_range},--ISNUMBER({value_range}))"
                values = pd.to_numeric(detail[key], errors="coerce")
                covered_weight = float(weights[values.notna()].sum())
                enough = covered_weight > 0 and covered_weight >= MIN_REPORTED_COVERAGE * float(weights.sum())
                ws.write_formula(
                    total_row, col,
                    f'=IFERROR(IF({covered}<{MIN_REPORTED_COVERAGE}*SUM({weight_range}),"-",'
                    f'SUMPRODUCT({weight_range},{value_range})/{covered}),"-")',
                    total_pct_fmt,
                    float((weights * values).sum()) / covered_weight if enough else "-",
                )

            ws.conditional_format(f"C3:G{last_excel_row}", {"type": "formula", "criteria": "=ISTEXT(C3)", "stop_if_true": True})
            ws.conditional_format(f"C3:G{last_excel_row}", {"type": "cell", "criteria": "<", "value": 0, "format": pct_red_fmt})
            ws.conditional_format(f"C3:G{last_excel_row}", {"type": "cell", "criteria": ">=", "value": 0.3, "format": pct_green_fill_fmt})
            ws.conditional_format(f"L3:N{last_excel_row}", {"type": "formula", "criteria": "=ISTEXT(L3)", "stop_if_true": True})
            ws.conditional_format(f"L3:N{last_excel_row}", {"type": "cell", "criteria": "<", "value": 0, "format": pct_red_fmt})
            ws.conditional_format(f"L3:N{last_excel_row}", {"type": "cell", "criteria": ">=", "value": 0.3, "format": pct_green_fill_fmt})

            # Thick outside blocks: title row + subheader row + all data rows.
            if len(detail) > 0:
                _apply_thick_outer_block(ws, edge_formats, 0, 3, last_data_row, 6)    # Analyst Target Return
                _apply_thick_outer_block(ws, edge_formats, 0, 8, last_data_row, 8)    # Price
                _apply_thick_outer_block(ws, edge_formats, 0, 9, last_data_row, 10)   # PE ratio
                _apply_thick_outer_block(ws, edge_formats, 0, 11, last_data_row, 13)  # Growth
                _apply_thick_outer_block(ws, edge_formats, 0, 15, last_data_row, 18)  # 12-month estimate price target
                _apply_thick_outer_block(ws, edge_formats, 0, 19, last_data_row, 21)  # EPS (Est Avg)

            ws.freeze_panes(2, 1)
            ws.set_column("A:A", 11)
            ws.set_column("B:B", 14)
            ws.set_column("C:G", 11)
            ws.set_column("H:H", 3)
            ws.set_column("I:I", 12)
            ws.set_column("J:K", 11)
            ws.set_column("L:N", 11)
            ws.set_column("O:O", 11)
            ws.set_column("P:S", 12)
            ws.set_column("T:V", 11)
            ws.set_default_row(18)

        # ---------------- Explicit data-quality exceptions ----------------
        quality_ws = workbook.add_worksheet("Data_Quality")
        writer.sheets["Data_Quality"] = quality_ws
        quality_ws.freeze_panes(1, 0)
        quality_ws.set_column("A:B", 16)
        quality_ws.set_column("C:C", 19)
        quality_ws.set_column("D:E", 20)
        quality_ws.set_column("F:F", 33)
        for j, header in enumerate(["ETF", "Ticker", "Portfolio Weight", "Observed Close Date",
                                     "Required Close Date", "Issue"]):
            quality_ws.write(0, j, header, header_fmt)
        if not quote_warnings:
            quality_ws.write(1, 0, "No missing verified holding closes")
        else:
            for idx, warning in enumerate(quote_warnings, start=1):
                quality_ws.write(idx, 0, warning["ETF"])
                quality_ws.write(idx, 1, warning["Ticker"])
                quality_ws.write_number(idx, 2, warning["Weight"], pct_fmt)
                quality_ws.write(idx, 3, warning["Observed Date"])
                quality_ws.write(idx, 4, warning["Required Date"])
                quality_ws.write(idx, 5, warning["Issue"])
        print(f"Data quality: {len(quote_warnings)} missing/invalid holding close(s)")

        # ---------------- Dated quote audit (do not label an old close as today's) ----------------
        audit = workbook.add_worksheet("Price_Audit")
        writer.sheets["Price_Audit"] = audit
        audit.freeze_panes(1, 0)
        audit.set_column("A:A", 13)
        audit.set_column("B:B", 17)
        audit.set_column("C:C", 17)
        audit.set_column("D:E", 20)
        audit.set_column("F:F", 21)
        quote_provenance = ["Price Source", "Price Retrieved UTC", "History Source",
                            "History End Session", "History Retrieved UTC"]
        audit.set_column("G:K", 35)
        audit_headers = ["ETF", "Ticker", "Unadjusted Close", "Quote Session", "Required Session", "Status", *quote_provenance]
        for column, heading in enumerate(audit_headers):
            audit.write(0, column, heading, header_fmt)
        audit_row = 1
        for summary in summaries:
            if "ETF Close" not in summary:
                continue
            etf = summary["ETF"]
            source_rows = [
                etf, etf, summary["ETF Close"], summary["ETF Close Session"],
                expected_completed_session_date(etf), "ETF CLOSE",
                summary.get("ETF Close Source"), summary.get("ETF Close Retrieved UTC"),
                summary.get("ETF History Source"), summary.get("ETF History End Session"),
                summary.get("ETF Close Retrieved UTC") if summary.get("ETF History Source") else None,
            ]
            audit.write_row(audit_row, 0, source_rows)
            audit_row += 1
        for details in all_details:
            if details is None or details.empty:
                continue
            for _, holding in details.iterrows():
                etf_name = str(holding.get("ETF", ""))
                ticker = str(holding.get("Yahoo Ticker", ""))
                price = safe_float_value(holding.get("Current Price"))
                quote_date = holding.get("Price Date")
                quote_date = "" if pd.isna(quote_date) else str(quote_date)
                required = expected_completed_session_date(ticker) or ""
                yahoo_error = str(holding.get("Yahoo Error") or "")
                if price is None and yahoo_error.startswith("preflight skipped:"):
                    status = "SKIPPED NON-EQUITY"
                elif required:
                    status = "OK" if quote_date == required and price is not None else "STALE/MISSING"
                else:
                    status = "NON-US" if price is not None else "MISSING NON-US"
                audit.write(audit_row, 0, etf_name)
                audit.write(audit_row, 1, ticker)
                if price is not None:
                    audit.write_number(audit_row, 2, float(price))
                audit.write(audit_row, 3, quote_date)
                audit.write(audit_row, 4, required)
                audit.write(audit_row, 5, status)
                for col, key in enumerate(quote_provenance, start=6):
                    value = holding.get(key)
                    audit.write(audit_row, col, "" if pd.isna(value) else str(value))
                audit_row += 1
        print(f"Quote audit: {audit_row - 1} rows with exchange-local completed-session checks")

        # Preserve provenance without shifting the fixed-position ETF dashboards.
        target_audit = workbook.add_worksheet("Target_Audit")
        writer.sheets["Target_Audit"] = target_audit
        target_audit.freeze_panes(1, 0)
        target_audit.set_column("A:B", 16)
        target_audit.set_column("C:G", 17)
        target_audit.set_column("H:H", 90)
        target_audit.set_column("I:I", 22)
        valuation_provenance = ["Target Retrieved UTC", "Trailing PE Source", "Forward PE Source", "PE Retrieved UTC"]
        valuation_provenance.append("Data Diagnostic")
        target_audit.set_column("J:M", 38)
        target_audit.set_column("N:N", 75)
        for column, label in enumerate([
            "ETF", "Ticker", "Portfolio Weight %", "Target Low", "Target Mean",
            "Target High", "Target Median", "Target Source", "Status", *valuation_provenance,
        ]):
            target_audit.write(0, column, label, header_fmt)
        target_row = 1
        for details in all_details:
            if details is None or details.empty:
                continue
            for _, holding in details.iterrows():
                source = holding.get("Target Source")
                source = "" if pd.isna(source) else str(source)
                status = (
                    "MISSING / INVALID" if not complete_target_trio(holding)
                    else "PROXY - ESTIMATE" if source.startswith("ALPHABET PROXY:")
                    else "DIRECT / SECONDARY"
                )
                target_audit.write(target_row, 0, str(holding.get("ETF", "")), text_fmt)
                target_audit.write(target_row, 1, str(holding.get("Yahoo Ticker", "")), text_fmt)
                for col, key in enumerate([
                    "Weight", "Target Low", "Target Mean", "Target High", "Target Median"
                ], start=2):
                    number = positive_float(holding.get(key))
                    if number is not None:
                        target_audit.write_number(target_row, col, number, number_fmt)
                    else:
                        target_audit.write(target_row, col, "-", normal_fmt)
                target_audit.write(target_row, 7, source, text_fmt)
                target_audit.write(target_row, 8, status, text_fmt)
                for col, key in enumerate(valuation_provenance, start=9):
                    value = holding.get(key)
                    target_audit.write(target_row, col, "" if pd.isna(value) else str(value))
                target_row += 1
        print(f"Target audit: {target_row - 1} rows; analyst target sources recorded")

        # ---------------- ETF Overlap sheet ----------------
        _write_etf_overlap_sheet(workbook, writer, all_details, etf_sheet_map)

        print(f"Saved Excel report: {output_path}")
        return output_path


# ============================================================
# RUNNERS
# ============================================================

def run_one_etf(etf):
    if etf.upper() == "TECH":
        etf = "TECH.TO"
    if etf.upper() == "CHPS":
        etf = "CHPS.TO"

    total_started = time.perf_counter()

    source_started = time.perf_counter()
    holdings = pull_issuer_holdings(etf)
    source_seconds = time.perf_counter() - source_started

    yahoo_started = time.perf_counter()
    enriched = calculate_returns(add_yahoo_targets(holdings))
    yahoo_seconds = time.perf_counter() - yahoo_started

    summary_started = time.perf_counter()
    summary = summarize_etf(enriched, etf)
    validate_yahoo_data_quality(enriched, summary, etf)
    summary_seconds = time.perf_counter() - summary_started
    print_summary(summary)

    PIPELINE_TIMINGS[etf] = {
        "source_seconds": source_seconds,
        "yahoo_seconds": yahoo_seconds,
        "summary_seconds": summary_seconds,
        "total_seconds": time.perf_counter() - total_started,
    }
    print(
        f"TIMING {etf}: source={source_seconds:.2f}s, yahoo={yahoo_seconds:.2f}s, "
        f"summary={summary_seconds:.2f}s, total={PIPELINE_TIMINGS[etf]['total_seconds']:.2f}s"
    )

    output_cols = [
        "ETF", "Yahoo Ticker", "Raw Ticker", "Name", "Weight", "Weight Decimal",
        "Current Price", "Price Date", "Target Low", "Target Mean", "Target High", "Target Median", "Analyst Count", "Target Source",
        "Trailing PE", "Forward PE", "YTD Return",
        "EPS Last Year", "EPS This Year Est Avg", "EPS Next Year Est Avg",
        "Growth Last Year", "Growth This Year Est", "Growth Next Year Est",
        "Low Return", "Mean Return", "High Return", "Median Return",
        "Weighted Low Return", "Weighted Mean Return", "Weighted High Return", "Weighted Median Return",
        "Shares Held", "Identifier", "Source Note", "Yahoo Error",
        "Price Source", "Price Retrieved UTC", "History Source", "History End Session",
        "History Retrieved UTC", "Target Retrieved UTC", "Trailing PE Source",
        "Forward PE Source", "PE Retrieved UTC", "Data Diagnostic",
    ]

    enriched = enriched[[c for c in output_cols if c in enriched.columns]]
    enriched = enriched.sort_values("Weight", ascending=False).reset_index(drop=True)
    return enriched, summary


def main_with_excel():
    pipeline_started = time.perf_counter()
    (REPORT_PATH.parent / MANIFEST_NAME).unlink(missing_ok=True)
    YAHOO_SESSION.reset()
    FMP.reset()
    for cache in (YAHOO_TARGET_CACHE, YAHOO_FAILURES, YAHOO_FETCH_TIMINGS, PIPELINE_TIMINGS):
        cache.clear()
    print(f"ETF analyst report version: {REPORT_VERSION}")
    print("FMP fallback configured: " + ("yes" if os.getenv("FMP_API_KEY") else "no"))

    all_details = []
    summaries = []
    failures = []

    for etf in ETFS:
        try:
            details, summary = run_one_etf(etf)
            all_details.append(details)
            summaries.append(summary)
        except Exception as e:
            print("\n" + "!" * 72)
            print(f"FAILED: {etf}")
            print(repr(e))
            print("!" * 72)
            failures.append({"ETF": etf, "Error": repr(e)})

    print("Yahoo transport after ETF enrichment: " + json.dumps(dict(YAHOO_SESSION.metrics), sort_keys=True))
    completed_etfs = {str(s.get("ETF", "")).strip() for s in summaries}
    required_etfs = set(ETFS)
    missing_required = sorted(required_etfs - completed_etfs)

    # Important: do not create/email a partial workbook.
    # Before this fix, if SOXX failed, the script still exported the workbook with
    # the successful ETFs only, so the email looked successful but SOXX was missing.
    if failures or missing_required:
        print("\nFailures:")
        for f in failures:
            print(f"{f['ETF']}: {f['Error']}")

        if missing_required:
            print("\nMissing required ETF(s): " + ", ".join(missing_required))

        raise ReportIncompleteError(
            "Report incomplete. No Excel report was exported. "
            "Missing or failed ETF(s): " + ", ".join(missing_required or [f["ETF"] for f in failures])
        )

    report_started = time.perf_counter()
    pe_history = update_pe_history(summaries)
    export_excel_report(all_details, summaries, pe_history=pe_history)
    write_delivery_manifest(REPORT_PATH, warnings=collect_missing_quote_warnings(all_details))
    report_seconds = time.perf_counter() - report_started
    print("Yahoo transport after workbook export: " + json.dumps(dict(YAHOO_SESSION.metrics), sort_keys=True))

    total_seconds = time.perf_counter() - pipeline_started
    print("\n" + "=" * 72)
    print("PIPELINE TIMING SUMMARY")
    print("=" * 72)
    for etf in ETFS:
        timing = PIPELINE_TIMINGS.get(etf)
        if timing:
            print(
                f"{etf}: source={timing['source_seconds']:.2f}s, "
                f"yahoo={timing['yahoo_seconds']:.2f}s, total={timing['total_seconds']:.2f}s"
            )
    if YAHOO_FETCH_TIMINGS:
        slowest = sorted(YAHOO_FETCH_TIMINGS.items(), key=lambda x: x[1], reverse=True)[:10]
        print("Slowest Yahoo symbols: " + ", ".join(f"{s}={secs:.1f}s" for s, secs in slowest))
    print(f"Excel/history export: {report_seconds:.2f}s")
    print(f"TOTAL PIPELINE: {total_seconds:.2f}s")

    return all_details, summaries, failures



def main():
    return main_with_excel()


# ============================================================
# SCRIPT RUN
# ============================================================

if __name__ == "__main__":
    main_with_excel()
