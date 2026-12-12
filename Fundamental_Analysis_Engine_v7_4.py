# -*- coding: utf-8 -*-
"""
FUNDAMENTAL STOCK ANALYSIS ENGINE v7.4 — DATA RELIABILITY + DCF + PEERS + VALIDATION

เป้าหมาย
- ดึงข้อมูลล่าสุดที่ Yahoo Finance มีให้ โดยพยายามใช้ราคาปัจจุบัน/ล่าสุดก่อนราคาปิด
- ใช้ TTM/งบล่าสุดเมื่อหาได้ และ fallback ไปงบรายปี
- ตรวจความสดและคุณภาพข้อมูลก่อนให้คะแนน
- คำนวณ Beta / Risk-free / WACC แบบ dynamic แทนค่าคงที่
- แยก "คุณภาพบริษัท" ออกจาก "ราคาแพง/ถูก"
- สร้าง ranking และ Excel เพื่อแกะดูตัวแปรได้ง่าย
- ไม่ใช้ Technical Analysis เป็นคะแนนหลัก
- วิเคราะห์ Call และ Put แยกกัน พร้อมจัดอันดับ Debit Spread ทั้งสองฝั่ง
- เพิ่มตารางเทียบ Call vs Put ตามวันหมดอายุเดียวกัน
- v6: ลดการเรียกข้อมูลซ้ำ, คำนวณ Max Pain เร็วขึ้น, จำกัด IV inversion ที่ไม่น่าเชื่อถือ
- v6: แก้การเติบโตกำไรให้เทียบปีต่อปี, ป้องกัน ratio ผิดความหมายเมื่อ denominator ไม่เหมาะสม
- v6: Piotroski F-Score แสดงเมื่อข้อมูลครบ 9 ข้อเท่านั้น และเพิ่มอายุงบการเงินในรายงาน
- v6: ทำ quick summary และจัดชีต SUMMARY ให้อยู่หน้าแรกของ Excel
- v7.1: Retry/backoff, data freshness, detailed provenance, and fetch diagnostics
- v7.2: Bear/Base/Bull DCF, fair value, implied upside, and margin of safety
- v7.3: Sector-aware valuation rules, separate quality/value scores, and peer comparison
- v7.4: Offline automated tests and a no-look-ahead backtest framework for point-in-time signals

ข้อสำคัญ
- ไม่มีโมเดลใดรับประกันกำไรหรือความแม่นยำสูงสุดได้
- Backtest ที่แท้จริงของ Fundamental Model ต้องใช้ point-in-time fundamentals
  เพื่อไม่ให้เกิด look-ahead bias; Yahoo Finance current endpoints ไม่ได้ให้ historical
  point-in-time snapshot แบบครบถ้วน จึงไม่ควรแกล้งสร้าง backtest ที่ดูแม่นเกินจริง
"""

import warnings
import os

# อย่าซ่อน Warning ทั้งหมด เพราะอาจกลบสัญญาณว่า API/ไลบรารีเปลี่ยนพฤติกรรม
warnings.filterwarnings("once", category=FutureWarning)

import time
import random
import math
import sys
from pathlib import Path
from datetime import datetime, timezone
try:
    from zoneinfo import ZoneInfo
except Exception:
    ZoneInfo = None

import numpy as np
import pandas as pd

try:
    import yfinance as yf
except ModuleNotFoundError:
    if "--self-test" in sys.argv or os.environ.get("FUNDAMENTAL_ENGINE_SELF_TEST") == "1":
        yf = None
    else:
        raise


# =========================================================
# CONFIG — จุดที่แก้ง่าย
# =========================================================

TICKERS = ["CBNA"]

# Normalize symbols once so accidental spaces / lowercase letters do not break lookups.
TICKERS = list(dict.fromkeys(
    str(t).strip().upper() for t in TICKERS if str(t).strip()
))

# ดึงราคาย้อนหลังสำหรับ beta / CAGR / risk
PRICE_HISTORY_PERIOD = "10y"
BETA_PERIOD = "5y"

# พยายามดึงราคาล่าสุดแบบ 1 นาที ถ้าไม่ได้ให้ fallback ไป daily/fast_info
TRY_INTRADAY = True
INTRADAY_PERIOD = "5d"
INTRADAY_INTERVAL = "1m"

# benchmark
MARKET_TICKER = "SPY"
RISK_FREE_TICKER = "^TNX"       # 10Y Treasury yield proxy

# ถ้าดึง dynamic market data ไม่ได้ จะใช้ fallback
DEFAULT_RISK_FREE_RATE = 0.045
DEFAULT_MARKET_RETURN = 0.10

TAX_RATE = 0.21
# หน่วงสั้น ๆ เฉพาะระหว่างหุ้น เพื่อลดเวลารอโดยไม่ยิงคำขอติดกันเกินไป
SLEEP_MIN = 0.2
SLEEP_MAX = 0.6

# Output: ปรับโฟลเดอร์ได้ผ่าน environment variable FUNDAMENTAL_OUTPUT_DIR
# ค่าเริ่มต้นคือโฟลเดอร์ "ผลลัพธ์" ข้างไฟล์สคริปต์ จึงไม่ผูกกับ path ของเครื่องใดเครื่องหนึ่ง
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_EXCEL = True
OUTPUT_DIR = Path(os.environ.get("FUNDAMENTAL_OUTPUT_DIR", str(SCRIPT_DIR / "ผลลัพธ์"))).expanduser()
OUTPUT_FILE = OUTPUT_DIR / "Fundamental_Analysis_Report.xlsx"

# ข้อมูล insider/institutional รายชื่อเต็มใช้เวลาเรียกเพิ่มและไม่ได้เปลี่ยนคะแนนหลัก
# เปิด True เมื่อต้องการแท็บรายละเอียดเหล่านี้ใน Excel
INCLUDE_OWNERSHIP_DETAILS = False

# เก็บประวัติ SPY 10Y ที่ดาวน์โหลดไปคำนวณผลตอบแทนตลาด เพื่อใช้เป็น benchmark beta ต่อ
_MARKET_HISTORY_CACHE = pd.DataFrame()
_YF_HISTORY_CACHE = {}
_YF_INFO_CACHE = {}

# Decision thresholds — แก้ได้ง่าย
BUY_SCORE = 7.0
HOLD_SCORE = 5.5
REDUCE_SCORE = 4.0
MIN_TARGET_UPSIDE_FOR_BUY = 0.10
MIN_ROIC_SPREAD_FOR_BUY = 0.00
MIN_DATA_CONFIDENCE = 70.0

# Score weights — ไม่ใช่การ optimize เพื่อรับประกันผลตอบแทน
WEIGHTS = {
    "growth": 0.225,
    "profitability": 0.275,
    "financial": 0.225,
    "valuation": 0.275,
}

# Options Analysis — เป็นโมดูลเสริม แยกจาก Fundamental Total Score
ENABLE_OPTIONS_ANALYSIS = True
OPTIONS_MAX_EXPIRATIONS = 8
OPTIONS_MAX_DTE = 365
OPTIONS_TARGET_DTES = [7, 14, 30, 60, 90, 180, 365]
OPTIONS_CONTRACT_MULTIPLIER = 100
OPTIONS_IV_LOWER = 0.0001
OPTIONS_IV_UPPER = 5.0
OPTIONS_MIN_QUOTE = 1e-8

# v7 reliability / freshness controls
ENGINE_VERSION = "v7.4"
DATA_RETRY_ATTEMPTS = 3
DATA_RETRY_BASE_SECONDS = 0.8
DATA_RETRY_MAX_SECONDS = 8.0
MAX_QUOTE_AGE_DAYS = 3.0
MAX_STATEMENT_AGE_DAYS = 500.0
ENABLE_DATA_CACHE = True

# v7.2 DCF controls (five-year explicit forecast; currency follows Yahoo's reported figures)
DCF_FORECAST_YEARS = 5
DCF_DEFAULT_FCF_GROWTH = 0.05
DCF_MAX_BASE_GROWTH = 0.20
DCF_MIN_BASE_GROWTH = -0.10
DCF_TERMINAL_GROWTH_BEAR = 0.00
DCF_TERMINAL_GROWTH_BASE = 0.025
DCF_TERMINAL_GROWTH_BULL = 0.03

# v7.3 scores: quality is kept separate from valuation; Total_Score becomes a blended rank score.
QUALITY_WEIGHTS = {"growth": 0.35, "profitability": 0.35, "financial": 0.30}
INVESTMENT_WEIGHTS = {"quality": 0.70, "valuation": 0.30}

# Peer mapping can be customized. PLTR defaults to software/data platform peers.
# Other symbols fall back to a broad sector peer set, which is less precise than industry-level peers.
ENABLE_PEER_COMPARISON = True
PEER_TICKERS_BY_TICKER = {
    "PLTR": ["CRM", "SNOW", "DDOG", "NOW"],
}
PEER_TICKERS_BY_SECTOR = {
    "Technology": ["MSFT", "ORCL", "CRM", "NOW", "SNOW"],
    "Communication Services": ["GOOGL", "META", "NFLX", "DIS"],
    "Consumer Cyclical": ["AMZN", "HD", "MCD", "LOW"],
    "Consumer Defensive": ["WMT", "COST", "PG", "KO"],
    "Financial Services": ["JPM", "BAC", "GS", "MS"],
    "Healthcare": ["LLY", "JNJ", "ABBV", "MRK"],
    "Industrials": ["CAT", "GE", "HON", "ETN"],
    "Energy": ["XOM", "CVX", "COP", "SLB"],
    "Basic Materials": ["LIN", "SHW", "NEM", "FCX"],
    "Utilities": ["NEE", "DUK", "SO", "CEG"],
    "Real Estate": ["PLD", "AMT", "EQIX", "O"],
}
MAX_PEERS_PER_TICKER = 5

# v7.4: For a valid historical fundamental backtest, supply point-in-time signals in CSV:
# required columns = Date,Ticker,Signal; Signal must be 1 (long) or 0 (cash).
# A signal stamped on date t is applied from the next trading day to avoid look-ahead bias.
BACKTEST_SIGNALS_CSV = ""  # e.g. r"C:\research\historical_signals.csv"; blank disables the backtest
BACKTEST_RISK_FREE_RATE = 0.0
BACKTEST_TRADING_DAYS_PER_YEAR = 252


# =========================================================
# HELPERS
# =========================================================

def safe_float(value):
    """Convert scalar numeric input to a finite float; NaN/inf become missing."""
    try:
        if value is None or pd.isna(value):
            return None
        number = float(value)
        return number if math.isfinite(number) else None
    except (TypeError, ValueError, OverflowError):
        return None


def safe_div(a, b):
    a = safe_float(a)
    b = safe_float(b)
    if a is None or b is None or b == 0:
        return None
    return a / b


def first_valid(*values):
    for value in values:
        value = safe_float(value)
        if value is not None:
            return value
    return None


def fmt(value, multiplier=1, percent=False, decimals=2):
    value = safe_float(value)
    if value is None:
        return "N/A"
    suffix = "%" if percent else ""
    return f"{value * multiplier:.{decimals}f}{suffix}"


def fmt_money(value, decimals=2):
    value = safe_float(value)
    if value is None:
        return "N/A"
    return f"${value:,.{decimals}f}"


def fmt_ratio(value):
    value = safe_float(value)
    if value is None:
        return "N/A"
    return f"{value:.2f}x"


def strip_tz(data):
    """Remove timezone from DatetimeIndex / Series when possible."""
    try:
        if hasattr(data, "index") and getattr(data.index, "tz", None) is not None:
            data = data.copy()
            data.index = data.index.tz_convert(None)
        elif hasattr(data, "dt") and getattr(data.dt, "tz", None) is not None:
            data = data.copy()
            data = data.dt.tz_convert(None)
    except Exception:
        pass
    return data


def clean_statement(df):
    """Sort financial statement columns newest -> oldest where possible."""
    if df is None or df.empty:
        return pd.DataFrame()
    out = df.copy()
    try:
        converted = pd.to_datetime(out.columns, errors="coerce")
        if not converted.isna().all():
            order = np.argsort(np.array(converted.astype("int64")))[::-1]
            out = out.iloc[:, order]
    except Exception:
        pass
    return out


def latest_statement_date(df):
    """Return the newest parseable financial statement column date, if present."""
    if df is None or df.empty:
        return None
    try:
        parsed = pd.to_datetime(df.columns, errors="coerce")
        parsed = parsed[~pd.isna(parsed)]
        if len(parsed) == 0:
            return None
        return pd.Timestamp(parsed.max()).tz_localize(None) if pd.Timestamp(parsed.max()).tzinfo else pd.Timestamp(parsed.max())
    except Exception:
        return None


def get_f(df, keys, prev=False):
    """Read latest or previous statement value, newest first."""
    if df is None or df.empty:
        return None
    df = clean_statement(df)
    idx = 1 if prev else 0
    for key in keys:
        if key not in df.index:
            continue
        try:
            s = df.loc[key].dropna()
            if len(s) > idx:
                return safe_float(s.iloc[idx])
        except Exception:
            continue
    return None


def statement_history(df, key_candidates, years=10):
    if df is None or df.empty:
        return []
    df = clean_statement(df)
    for key in key_candidates:
        if key not in df.index:
            continue
        try:
            s = df.loc[key].dropna()
            result = []
            for idx, value in s.iloc[:years].items():
                label = idx.strftime("%Y") if hasattr(idx, "strftime") else str(idx)
                result.append((label, safe_float(value)))
            return result
        except Exception:
            continue
    return []


def growth_rate(current, previous):
    """Year-over-year growth only when the prior value is positive.

    If the prior period is zero/negative (common for net income during a loss),
    a conventional percentage growth rate is not comparable; return None and
    allow Yahoo's reported growth field or the report's N/A handling to apply.
    """
    current = safe_float(current)
    previous = safe_float(previous)
    if current is None or previous is None or previous <= 0:
        return None
    return (current - previous) / previous


def cagr(current, old, years):
    current = safe_float(current)
    old = safe_float(old)
    if current is None or old is None or old <= 0 or current <= 0 or years <= 0:
        return None
    try:
        return (current / old) ** (1.0 / years) - 1.0
    except Exception:
        return None


def get_fast_value(fast_info, keys):
    for key in keys:
        try:
            if hasattr(fast_info, "get"):
                value = fast_info.get(key)
            else:
                value = fast_info[key]
            value = safe_float(value)
            if value is not None:
                return value
        except Exception:
            try:
                value = safe_float(fast_info[key])
                if value is not None:
                    return value
            except Exception:
                pass
    return None


def _retry_call(func, *args, attempts=None, base_delay=None, max_delay=None, label="data request", **kwargs):
    """Retry transient request failures with capped exponential backoff and jitter."""
    attempts = max(1, int(attempts or DATA_RETRY_ATTEMPTS))
    base_delay = float(DATA_RETRY_BASE_SECONDS if base_delay is None else base_delay)
    max_delay = float(DATA_RETRY_MAX_SECONDS if max_delay is None else max_delay)
    last_exc = None
    for attempt in range(attempts):
        try:
            return func(*args, **kwargs)
        except Exception as exc:
            last_exc = exc
            if attempt >= attempts - 1:
                break
            wait = min(max_delay, base_delay * (2 ** attempt)) + random.uniform(0.0, 0.25)
            print(f"[RETRY] {label}: {type(exc).__name__}; attempt {attempt + 1}/{attempts - 1}; wait {wait:.1f}s")
            time.sleep(wait)
    if last_exc is not None:
        raise last_exc
    raise RuntimeError(f"{label} failed without an exception")


def safe_history(stock, **kwargs):
    """Fetch history with retry/backoff, yfinance-version fallback and in-process cache."""
    ticker = str(getattr(stock, "ticker", "") or "").strip().upper()
    cache_key = None
    if ENABLE_DATA_CACHE and ticker:
        normalized_kwargs = tuple(sorted((str(k), repr(v)) for k, v in kwargs.items()))
        cache_key = (ticker, normalized_kwargs)
        cached = _YF_HISTORY_CACHE.get(cache_key)
        if cached is not None:
            return cached.copy()

    request_kwargs = dict(kwargs)
    last_empty = None
    for attempt in range(max(1, DATA_RETRY_ATTEMPTS)):
        try:
            try:
                frame = stock.history(**request_kwargs)
            except TypeError as exc:
                # yfinance releases differ on `repair`; retry this request without that option.
                if "repair" in request_kwargs:
                    request_kwargs.pop("repair", None)
                    frame = stock.history(**request_kwargs)
                else:
                    raise exc
            if frame is not None and not frame.empty:
                if cache_key is not None:
                    _YF_HISTORY_CACHE[cache_key] = frame.copy()
                return frame
            last_empty = pd.DataFrame() if frame is None else frame
            if attempt < DATA_RETRY_ATTEMPTS - 1:
                wait = min(DATA_RETRY_MAX_SECONDS, DATA_RETRY_BASE_SECONDS * (2 ** attempt)) + random.uniform(0, 0.25)
                print(f"[RETRY] {ticker or 'unknown ticker'} history returned empty data; attempt {attempt + 1}/{DATA_RETRY_ATTEMPTS - 1}; wait {wait:.1f}s")
                time.sleep(wait)
        except Exception as exc:
            if attempt >= DATA_RETRY_ATTEMPTS - 1:
                raise
            wait = min(DATA_RETRY_MAX_SECONDS, DATA_RETRY_BASE_SECONDS * (2 ** attempt)) + random.uniform(0, 0.25)
            print(f"[RETRY] {ticker or 'unknown ticker'} history: {type(exc).__name__}: {exc}; attempt {attempt + 1}/{DATA_RETRY_ATTEMPTS - 1}; wait {wait:.1f}s")
            time.sleep(wait)
    return last_empty if last_empty is not None else pd.DataFrame()


def latest_price(stock, daily_df):
    """Try true latest quote first, then latest intraday bar, then daily close."""
    source = "daily_close"
    price = None
    timestamp = None

    # 1) fast_info — best current quote candidate exposed by yfinance
    try:
        fi = stock.fast_info
        price = get_fast_value(fi, ["last_price", "regular_market_price"])
        if price is not None:
            source = "fast_info.last_price"
            try:
                raw_ts = fi.get("last_trade_timestamp") if hasattr(fi, "get") else fi["last_trade_timestamp"]
                if raw_ts is not None:
                    timestamp = pd.to_datetime(raw_ts, unit="s", errors="coerce")
            except Exception:
                pass
    except Exception:
        pass

    # 2) 1-minute bars — useful during/near market session
    if price is None and TRY_INTRADAY:
        try:
            intraday = safe_history(
                stock,
                period=INTRADAY_PERIOD,
                interval=INTRADAY_INTERVAL,
                prepost=False,
                auto_adjust=False,
                repair=True,
            )
            if intraday is not None and not intraday.empty and "Close" in intraday.columns:
                intraday = strip_tz(intraday.dropna(subset=["Close"]))
                if not intraday.empty:
                    price = safe_float(intraday["Close"].iloc[-1])
                    timestamp = intraday.index[-1]
                    source = "1m_last_bar"
        except Exception:
            pass

    # 3) daily close fallback
    if price is None and daily_df is not None and not daily_df.empty:
        try:
            price = safe_float(daily_df["Close"].dropna().iloc[-1])
            timestamp = daily_df["Close"].dropna().index[-1]
            source = "daily_close"
        except Exception:
            pass

    return price, timestamp, source


def annualized_return(price_series, years=5):
    if price_series is None or price_series.empty:
        return None
    s = price_series.dropna()
    if len(s) < 2:
        return None
    end = s.iloc[-1]
    start = s.iloc[0]
    if start <= 0 or end <= 0:
        return None
    actual_days = max((s.index[-1] - s.index[0]).days, 1)
    actual_years = actual_days / 365.25
    if actual_years < max(1.0, years * 0.7):
        return None
    return (end / start) ** (1.0 / actual_years) - 1.0


def dynamic_market_inputs():
    """Pull risk-free rate and market-return proxy; cache SPY history for beta reuse."""
    global _MARKET_HISTORY_CACHE
    risk_free = DEFAULT_RISK_FREE_RATE
    market_return = DEFAULT_MARKET_RETURN
    rf_source = "fallback"
    mr_source = "fallback"

    try:
        rf = safe_history(
            yf.Ticker(RISK_FREE_TICKER),
            period="5d", interval="1d", auto_adjust=False, repair=True
        )
        if rf is not None and not rf.empty:
            latest = safe_float(rf["Close"].dropna().iloc[-1])
            if latest is not None and -1 < latest < 20:
                risk_free = latest / 100.0
                rf_source = RISK_FREE_TICKER
    except Exception:
        pass

    try:
        market = safe_history(
            yf.Ticker(MARKET_TICKER),
            period="10y", interval="1d", auto_adjust=True, repair=True
        )
        if market is not None and not market.empty:
            market = strip_tz(market)
            _MARKET_HISTORY_CACHE = market.copy()
            s = market["Close"].dropna()
            if len(s) > 500:
                observed = annualized_return(s, years=10)
                if observed is not None:
                    market_return = observed
                    mr_source = f"{MARKET_TICKER}_10Y_CAGR"
    except Exception:
        pass

    return risk_free, market_return, rf_source, mr_source


def calc_beta(stock_close, market_close):
    if stock_close is None or market_close is None:
        return None
    try:
        sr = stock_close.pct_change()
        mr = market_close.pct_change()
        combined = pd.concat([sr.rename("stock"), mr.rename("market")], axis=1).dropna()
        if len(combined) < 252:
            return None
        market_var = combined["market"].var()
        if market_var is None or market_var == 0:
            return None
        return safe_float(combined["stock"].cov(combined["market"]) / market_var)
    except Exception:
        return None


def max_drawdown(close):
    if close is None or close.empty:
        return None
    s = close.dropna()
    if s.empty:
        return None
    dd = s / s.cummax() - 1.0
    return safe_float(dd.min())


def check(value, predicate):
    """Return None when data is missing, rather than treating missing as False."""
    if value is None:
        return None
    try:
        return bool(predicate(value))
    except Exception:
        return None


def score_from_checks(checks, default=5.0):
    valid = [c for c in checks if c is not None]
    if not valid:
        return default
    return sum(bool(c) for c in valid) / len(valid) * 10.0


def confidence_score(required_metrics, warnings_list):
    available = sum(v is not None for v in required_metrics.values())
    total = max(len(required_metrics), 1)
    base = available / total * 100.0
    penalty = min(30.0, len(warnings_list) * 3.0)
    return max(0.0, min(100.0, base - penalty))


def quality_checks(metrics):
    issues = []

    for name in ["gross_margin", "operating_margin", "net_margin", "roa", "roe", "roic"]:
        v = safe_float(metrics.get(name))
        if v is not None and (v < -2 or v > 2):
            issues.append(f"{name} out of normal range: {v:.2f}")

    for name in ["current_ratio", "debt_to_equity", "debt_to_assets", "net_debt_to_ebitda"]:
        v = safe_float(metrics.get(name))
        if v is not None and v < -100:
            issues.append(f"{name} suspicious: {v:.2f}")

    if metrics.get("market_cap") is not None and metrics["market_cap"] <= 0:
        issues.append("market_cap <= 0")
    if metrics.get("current_price") is not None and metrics["current_price"] <= 0:
        issues.append("current_price <= 0")

    return issues


def determine_action(total_score, data_confidence, target_upside, roic_spread):
    if data_confidence < MIN_DATA_CONFIDENCE:
        return "DATA_REVIEW"

    # Missing valuation upside or ROIC-WACC spread must not silently pass a BUY gate.
    if total_score >= BUY_SCORE:
        if target_upside is None or roic_spread is None:
            return "DATA_REVIEW"
        if (
            target_upside >= MIN_TARGET_UPSIDE_FOR_BUY
            and roic_spread >= MIN_ROIC_SPREAD_FOR_BUY
        ):
            return "BUY"

    if total_score >= HOLD_SCORE:
        return "HOLD"
    if total_score >= REDUCE_SCORE:
        return "REDUCE"
    return "AVOID"


def try_get_df(obj, attributes, diagnostics=None, ticker=None, label="STATEMENT_DATA", source_tracker=None):
    """Return the first non-empty statement DataFrame and optionally log retrieval failures.

    AttributeError is ignored because yfinance versions expose different aliases.
    Other exceptions are retained in diagnostics when no usable statement is found.
    """
    errors = []
    for attr in attributes:
        try:
            value = getattr(obj, attr)
            if value is not None and isinstance(value, pd.DataFrame) and not value.empty:
                if source_tracker is not None:
                    source_tracker[label] = f"Yahoo Finance via yfinance.{attr}"
                return value
        except AttributeError:
            continue
        except Exception as first_exc:
            try:
                value = _retry_call(lambda attr=attr: getattr(obj, attr), attempts=DATA_RETRY_ATTEMPTS,
                                    label=f"{label} {ticker or ''} {attr}")
                if value is not None and isinstance(value, pd.DataFrame) and not value.empty:
                    if source_tracker is not None:
                        source_tracker[label] = f"Yahoo Finance via yfinance.{attr} (retry success)"
                    return value
            except AttributeError:
                continue
            except Exception as retry_exc:
                errors.append(f"{attr}: first={type(first_exc).__name__}: {first_exc}; retry={type(retry_exc).__name__}: {retry_exc}")

    if diagnostics is not None:
        message = (
            "Yahoo Finance did not return a non-empty DataFrame for any of: "
            + ", ".join(attributes)
        )
        if errors:
            message += " | Retrieval errors: " + " ; ".join(errors)
        diagnostics.append({
            "Ticker": str(ticker or "").strip().upper(),
            "Stage": label,
            "Issue": message,
        })
    return pd.DataFrame()




def _valid_ticker(value):
    return str(value or "").strip().upper()


def data_freshness_status(quote_age_days, statement_age_days,
                          max_quote_age_days=MAX_QUOTE_AGE_DAYS,
                          max_statement_age_days=MAX_STATEMENT_AGE_DAYS):
    """Compact freshness label. It does not imply the underlying data are complete."""
    quote_age = safe_float(quote_age_days)
    stmt_age = safe_float(statement_age_days)
    if quote_age is None:
        return "UNKNOWN_QUOTE_AGE"
    if quote_age > max_quote_age_days:
        return "STALE_PRICE"
    if stmt_age is None:
        return "UNKNOWN_STATEMENT_DATE"
    if stmt_age > max_statement_age_days:
        return "STALE_STATEMENTS"
    return "FRESH_WITHIN_RULES"


def sector_profile(sector):
    """Sector-sensitive valuation thresholds; broad-sector defaults are explicit heuristics."""
    text = str(sector or "").strip().lower()
    if "financial" in text or "bank" in text or "insurance" in text:
        return {"profile": "Financial Services", "pe_max": 20.0, "forward_pe_max": 18.0,
                "ev_ebitda_max": None, "pb_max": 2.5, "use_fcf_yield": False,
                "financial_statement_style": "balance_sheet_and_roe"}
    if "technology" in text:
        return {"profile": "Technology", "pe_max": 45.0, "forward_pe_max": 40.0,
                "ev_ebitda_max": 35.0, "pb_max": 8.0, "use_fcf_yield": True,
                "financial_statement_style": "growth_and_cash_flow"}
    if "healthcare" in text:
        return {"profile": "Healthcare", "pe_max": 35.0, "forward_pe_max": 30.0,
                "ev_ebitda_max": 30.0, "pb_max": 6.0, "use_fcf_yield": True,
                "financial_statement_style": "growth_and_cash_flow"}
    if "real estate" in text:
        return {"profile": "Real Estate", "pe_max": 35.0, "forward_pe_max": 30.0,
                "ev_ebitda_max": 25.0, "pb_max": 3.0, "use_fcf_yield": False,
                "financial_statement_style": "asset_and_leverage; FFO/AFFO not assumed available"}
    if "utilities" in text:
        return {"profile": "Utilities", "pe_max": 28.0, "forward_pe_max": 25.0,
                "ev_ebitda_max": 20.0, "pb_max": 3.0, "use_fcf_yield": False,
                "financial_statement_style": "capital_intensive"}
    if "energy" in text or "basic materials" in text:
        return {"profile": "Cyclical / Commodities", "pe_max": 25.0, "forward_pe_max": 22.0,
                "ev_ebitda_max": 18.0, "pb_max": 4.0, "use_fcf_yield": True,
                "financial_statement_style": "cyclical; use peer medians cautiously"}
    return {"profile": str(sector or "General"), "pe_max": 30.0, "forward_pe_max": 28.0,
            "ev_ebitda_max": 25.0, "pb_max": 4.0, "use_fcf_yield": True,
            "financial_statement_style": "general_industrial"}


def industry_aware_profile(sector, industry=""):
    """Refine broad sector thresholds when Yahoo provides a recognizable industry label."""
    profile = dict(sector_profile(sector))
    profile["sector_category"] = profile["profile"]
    industry_text = str(industry or "").strip().lower().replace("—", "-")
    if not industry_text:
        profile["industry_rule"] = "sector-level fallback"
        return profile

    category = profile["sector_category"]
    rule = "sector-level thresholds"
    if category == "Technology" and any(k in industry_text for k in ["software", "application", "infrastructure", "information technology services"]):
        profile.update({"pe_max": 55.0, "forward_pe_max": 45.0, "ev_ebitda_max": 40.0, "pb_max": 10.0})
        rule = "software / software infrastructure"
    elif category == "Technology" and any(k in industry_text for k in ["semiconductor", "semi-conductor", "chip"]):
        profile.update({"pe_max": 40.0, "forward_pe_max": 35.0, "ev_ebitda_max": 30.0, "pb_max": 8.0})
        rule = "semiconductors"
    elif category == "Healthcare" and any(k in industry_text for k in ["biotechnology", "biotech"]):
        profile.update({"pe_max": 50.0, "forward_pe_max": 40.0, "ev_ebitda_max": 40.0})
        rule = "biotechnology; negative earnings multiples remain unavailable"
    elif category == "Healthcare" and any(k in industry_text for k in ["drug manufacturer", "pharmaceutical", "drug manufacturers"]):
        profile.update({"pe_max": 30.0, "forward_pe_max": 27.0, "ev_ebitda_max": 25.0})
        rule = "pharmaceuticals"
    elif category == "Financial Services" and any(k in industry_text for k in ["bank", "regional bank", "diversified bank"]):
        profile.update({"pe_max": 18.0, "forward_pe_max": 16.0, "pb_max": 2.0})
        rule = "banks; emphasize P/B and ROE"
    elif category == "Financial Services" and "insurance" in industry_text:
        profile.update({"pe_max": 18.0, "forward_pe_max": 17.0, "pb_max": 2.0})
        rule = "insurance; emphasize P/B and ROE"
    elif category == "Real Estate" and any(k in industry_text for k in ["reit", "real estate investment trust"]):
        profile.update({"use_fcf_yield": False, "financial_statement_style": "REIT; FFO/AFFO not assumed available"})
        rule = "REIT; P/FFO and AFFO are preferred but not fabricated if absent"
    elif category == "Cyclical / Commodities" and any(k in industry_text for k in ["oil & gas", "oil and gas", "exploration", "production"]):
        profile.update({"pe_max": 22.0, "forward_pe_max": 20.0, "ev_ebitda_max": 15.0})
        rule = "oil and gas / exploration and production"
    elif any(k in industry_text for k in ["aerospace", "defense", "industrial machinery"]):
        profile.update({"pe_max": 30.0, "forward_pe_max": 26.0, "ev_ebitda_max": 22.0})
        rule = "aerospace, defense, or industrial machinery"
    elif any(k in industry_text for k in ["retail", "apparel", "restaurants"]):
        profile.update({"pe_max": 30.0, "forward_pe_max": 25.0, "ev_ebitda_max": 20.0})
        rule = "retail / apparel / restaurants"

    if rule != "sector-level thresholds":
        profile["profile"] = f"{category} / {rule.split(';')[0]}"
    profile["industry_rule"] = rule
    return profile


def combine_investment_score(growth_score, profitability_score, financial_score, valuation_score):
    """Return separated quality and investment scores, both on a 0-10 scale."""
    components = {
        "growth": safe_float(growth_score),
        "profitability": safe_float(profitability_score),
        "financial": safe_float(financial_score),
    }
    valid = [(QUALITY_WEIGHTS[k], v) for k, v in components.items() if v is not None]
    quality = (sum(w * v for w, v in valid) / sum(w for w, _ in valid)) if valid else None
    valuation = safe_float(valuation_score)
    if quality is None or valuation is None:
        return quality, None
    blend_q = INVESTMENT_WEIGHTS["quality"]
    blend_v = INVESTMENT_WEIGHTS["valuation"]
    denom = (blend_q if quality is not None else 0.0) + (blend_v if valuation is not None else 0.0)
    total = (blend_q * quality + blend_v * valuation) / denom if denom else None
    return max(0.0, min(10.0, quality)), max(0.0, min(10.0, total)) if total is not None else None


def _dcf_equity_value_per_share(current_fcf, growth, discount_rate, terminal_growth,
                               debt, cash, shares, years=DCF_FORECAST_YEARS):
    """Basic FCFF DCF. Returns None for unusable inputs instead of manufacturing a value."""
    vals = [safe_float(current_fcf), safe_float(growth), safe_float(discount_rate),
            safe_float(terminal_growth), safe_float(debt), safe_float(cash), safe_float(shares)]
    fcf, g, r, tg, debt_v, cash_v, shares_v = vals
    if any(v is None for v in vals) or fcf <= 0 or shares_v <= 0 or years < 1:
        return None
    if r <= tg or r <= -1 or g <= -1 or tg <= -1:
        return None
    pv_explicit = 0.0
    last_fcf = fcf
    for year in range(1, int(years) + 1):
        last_fcf *= (1.0 + g)
        pv_explicit += last_fcf / ((1.0 + r) ** year)
    terminal_value = last_fcf * (1.0 + tg) / (r - tg)
    pv_terminal = terminal_value / ((1.0 + r) ** int(years))
    enterprise_value = pv_explicit + pv_terminal
    equity_value = enterprise_value - max(debt_v, 0.0) + max(cash_v, 0.0)
    if not math.isfinite(equity_value):
        return None
    return max(0.0, equity_value / shares_v)


def calculate_dcf_scenarios(current_fcf, debt, cash, shares, wacc, base_growth,
                            risk_free_rate=DEFAULT_RISK_FREE_RATE, years=DCF_FORECAST_YEARS):
    """Calculate conservative Bear/Base/Bull DCF scenarios with transparent assumptions."""
    fcf = safe_float(current_fcf)
    debt = safe_float(debt)
    cash = safe_float(cash)
    shares = safe_float(shares)
    wacc = safe_float(wacc)
    base_growth = safe_float(base_growth)
    risk_free_rate = safe_float(risk_free_rate)
    result = {
        "DCF_Bear_Fair_Value": None, "DCF_Base_Fair_Value": None, "DCF_Bull_Fair_Value": None,
        "DCF_Bear_Growth": None, "DCF_Base_Growth": None, "DCF_Bull_Growth": None,
        "DCF_Bear_WACC": None, "DCF_Base_WACC": None, "DCF_Bull_WACC": None,
        "DCF_Terminal_Growth_Bear": DCF_TERMINAL_GROWTH_BEAR,
        "DCF_Terminal_Growth_Base": DCF_TERMINAL_GROWTH_BASE,
        "DCF_Terminal_Growth_Bull": DCF_TERMINAL_GROWTH_BULL,
        "DCF_Forecast_Years": int(years), "DCF_Status": "UNAVAILABLE",
    }
    if fcf is None or fcf <= 0:
        result["DCF_Status"] = "FCF_NON_POSITIVE_OR_MISSING"
        return result
    if any(v is None for v in [debt, cash, shares]) or shares <= 0:
        result["DCF_Status"] = "MISSING_DEBT_CASH_OR_SHARES"
        return result
    if base_growth is None:
        base_growth = DCF_DEFAULT_FCF_GROWTH
    base_growth = max(DCF_MIN_BASE_GROWTH, min(DCF_MAX_BASE_GROWTH, base_growth))
    if wacc is None or not (0.03 <= wacc <= 0.30):
        rf = risk_free_rate if risk_free_rate is not None else DEFAULT_RISK_FREE_RATE
        wacc = max(0.08, min(0.18, rf + 0.05))
    base_wacc = max(0.05, min(0.25, wacc))
    assumptions = {
        "Bear": (max(-0.20, base_growth - 0.05), min(0.30, base_wacc + 0.02), DCF_TERMINAL_GROWTH_BEAR),
        "Base": (base_growth, base_wacc, DCF_TERMINAL_GROWTH_BASE),
        "Bull": (min(0.25, base_growth + 0.05), max(0.05, base_wacc - 0.01), DCF_TERMINAL_GROWTH_BULL),
    }
    for name, (growth, discount_rate, terminal_growth) in assumptions.items():
        if terminal_growth >= discount_rate:
            terminal_growth = max(0.0, discount_rate - 0.01)
        value = _dcf_equity_value_per_share(
            fcf, growth, discount_rate, terminal_growth, debt, cash, shares, years=years
        )
        result[f"DCF_{name}_Fair_Value"] = value
        result[f"DCF_{name}_Growth"] = growth
        result[f"DCF_{name}_WACC"] = discount_rate
        result[f"DCF_Terminal_Growth_{name}"] = terminal_growth
    result["DCF_Status"] = "OK" if result["DCF_Base_Fair_Value"] is not None else "CALCULATION_FAILED"
    return result


def valuation_upside(fair_value, current_price):
    fair_value, current_price = safe_float(fair_value), safe_float(current_price)
    if fair_value is None or current_price is None or current_price <= 0:
        return None
    return fair_value / current_price - 1.0


def margin_of_safety(fair_value, current_price):
    fair_value, current_price = safe_float(fair_value), safe_float(current_price)
    if fair_value is None or current_price is None or fair_value <= 0:
        return None
    return (fair_value - current_price) / fair_value


def _performance_metrics(return_series, equity_curve, periods_per_year=BACKTEST_TRADING_DAYS_PER_YEAR,
                         risk_free_rate=BACKTEST_RISK_FREE_RATE):
    returns = pd.to_numeric(return_series, errors="coerce").dropna()
    equity = pd.to_numeric(equity_curve, errors="coerce").dropna()
    if returns.empty or equity.empty:
        return {"Total_Return": None, "CAGR": None, "Annualized_Volatility": None,
                "Sharpe_Zero_RF": None, "Max_Drawdown": None}
    total_return = float(equity.iloc[-1] - 1.0)
    n = len(returns)
    years = n / float(periods_per_year)
    cagr_value = (float(equity.iloc[-1]) ** (1.0 / years) - 1.0) if years > 0 and equity.iloc[-1] > 0 else None
    vol = float(returns.std(ddof=1) * math.sqrt(periods_per_year)) if n > 1 else None
    annual_rf = safe_float(risk_free_rate) or 0.0
    daily_rf = (1.0 + annual_rf) ** (1.0 / periods_per_year) - 1.0 if annual_rf > -1.0 else 0.0
    excess_returns = returns - daily_rf
    sharpe = (float(excess_returns.mean() / returns.std(ddof=1) * math.sqrt(periods_per_year))
              if n > 1 and returns.std(ddof=1) > 0 else None)
    drawdown = equity / equity.cummax() - 1.0
    return {"Total_Return": total_return, "CAGR": cagr_value, "Annualized_Volatility": vol,
            "Sharpe_RiskFree_Adjusted": sharpe, "Max_Drawdown": float(drawdown.min())}


def run_strategy_backtest(price_df, signals_df, ticker, risk_free_rate=BACKTEST_RISK_FREE_RATE):
    """Backtest dated long/cash signals; t close signal acts from t+1 bar; no short/leverage."""
    ticker = _valid_ticker(ticker)
    required = {"Date", "Ticker", "Signal"}
    if signals_df is None or not required.issubset(set(signals_df.columns)):
        raise ValueError("signals CSV must contain Date, Ticker, Signal columns")
    if price_df is None or price_df.empty:
        raise ValueError(f"no price history available for {ticker}")
    price_col = "Adj Close" if "Adj Close" in price_df.columns else "Close"
    if price_col not in price_df.columns:
        raise ValueError("price data must contain Close or Adj Close")

    prices = price_df[[price_col]].copy().rename(columns={price_col: "Price"})
    prices.index = pd.to_datetime(prices.index, errors="coerce", utc=True).tz_convert(None).normalize()
    prices = prices[~prices.index.isna()].sort_index()
    prices = prices[~prices.index.duplicated(keep="last")]
    prices["Price"] = pd.to_numeric(prices["Price"], errors="coerce")
    prices = prices.dropna(subset=["Price"])
    prices = prices[prices["Price"] > 0]
    if len(prices) < 3:
        raise ValueError("at least 3 valid price observations are required")

    sig = signals_df.copy()
    sig["Ticker"] = sig["Ticker"].astype(str).map(_valid_ticker)
    sig = sig[sig["Ticker"] == ticker].copy()
    if sig.empty:
        raise ValueError(f"no signals found for {ticker}")
    sig["Date"] = pd.to_datetime(sig["Date"], errors="coerce", utc=True).dt.tz_convert(None).dt.normalize()
    sig["Signal"] = pd.to_numeric(sig["Signal"], errors="coerce")
    sig = sig.dropna(subset=["Date", "Signal"]).sort_values("Date").drop_duplicates("Date", keep="last")
    non_trading_dates = sorted(set(sig["Date"]) - set(prices.index))
    if non_trading_dates:
        raise ValueError(f"signal dates must match trading dates in downloaded price history; unmatched examples: {non_trading_dates[:3]}")
    if not sig["Signal"].isin([0, 1]).all():
        raise ValueError("Signal must be 1 (long) or 0 (cash); shorting/leverage are not enabled")

    # Forward-fill last known signal, then lag one trading bar to avoid using a close signal on that same bar.
    signal_series = sig.set_index("Date")["Signal"].reindex(prices.index).ffill().fillna(0.0)
    position = signal_series.shift(1).fillna(0.0)
    asset_returns = prices["Price"].pct_change().fillna(0.0)
    strategy_returns = position * asset_returns
    benchmark_returns = asset_returns.copy()
    strategy_equity = (1.0 + strategy_returns).cumprod()
    benchmark_equity = (1.0 + benchmark_returns).cumprod()
    daily = pd.DataFrame({
        "Date": prices.index, "Ticker": ticker, "Price": prices["Price"].values,
        "Signal_Available_At_Close": signal_series.values, "Position_For_Return": position.values,
        "Strategy_Return": strategy_returns.values, "Benchmark_Return": benchmark_returns.values,
        "Strategy_Equity": strategy_equity.values, "Benchmark_Equity": benchmark_equity.values,
        "Strategy_Drawdown": (strategy_equity / strategy_equity.cummax() - 1.0).values,
        "Benchmark_Drawdown": (benchmark_equity / benchmark_equity.cummax() - 1.0).values,
    })
    strat_metrics = _performance_metrics(strategy_returns, strategy_equity, risk_free_rate=risk_free_rate)
    bench_metrics = _performance_metrics(benchmark_returns, benchmark_equity, risk_free_rate=risk_free_rate)
    summary = {
        "Ticker": ticker, "Backtest_Status": "OK", "Start_Date": prices.index.min(), "End_Date": prices.index.max(),
        "Observations": len(prices), "Signal_Records": len(sig),
        **{f"Strategy_{k}": v for k, v in strat_metrics.items()},
        **{f"BuyHold_{k}": v for k, v in bench_metrics.items()},
        "Excess_Total_Return": (strat_metrics["Total_Return"] - bench_metrics["Total_Return"])
            if strat_metrics["Total_Return"] is not None and bench_metrics["Total_Return"] is not None else None,
        "Signal_Timing": "Close signal applied from next trading bar; no same-bar look-ahead",
        "Costs_Modelled": "No fees, slippage, taxes, borrowing costs, or market impact",
        "Fundamental_Data_Limitation": "Valid only if input signals were created from point-in-time data available on each signal date",
    }
    return summary, daily


def build_peer_comparison(results_df, diagnostics=None):
    """Fetch lightweight peer snapshots and compare same-named metrics by median."""
    diagnostics = diagnostics if diagnostics is not None else []
    comparison_rows = []
    snapshots = []
    if not ENABLE_PEER_COMPARISON or results_df is None or results_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    metric_map = {
        "PE": ("PE", "multiple"), "Forward_PE": ("Forward_PE", "multiple"),
        "PS": ("PS", "multiple"), "PB": ("PB", "multiple"), "EV_EBITDA": ("EV_EBITDA", "multiple"),
        "Revenue_Growth": ("Revenue_Growth", "higher_is_generally_better"),
        "Gross_Margin": ("Gross_Margin", "higher_is_generally_better"),
        "Operating_Margin": ("Operating_Margin", "higher_is_generally_better"),
        "Net_Margin": ("Net_Margin", "higher_is_generally_better"),
        "ROE": ("ROE", "higher_is_generally_better"),
    }
    run_stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for _, target in results_df.iterrows():
        ticker = _valid_ticker(target.get("Ticker"))
        sector = str(target.get("Sector") or "")
        profile = industry_aware_profile(sector, target.get("Industry", ""))["profile"]
        peer_list = PEER_TICKERS_BY_TICKER.get(ticker)
        peer_mode = "configured ticker peers"
        if not peer_list:
            peer_list = PEER_TICKERS_BY_SECTOR.get(sector, [])
            peer_mode = "broad sector fallback"
        peer_list = list(dict.fromkeys(_valid_ticker(x) for x in (peer_list or []) if _valid_ticker(x) and _valid_ticker(x) != ticker))[:MAX_PEERS_PER_TICKER]
        peer_metrics = []
        for peer in peer_list:
            cache_key = peer
            try:
                if cache_key in _YF_INFO_CACHE:
                    info = _YF_INFO_CACHE[cache_key]
                else:
                    peer_obj = yf.Ticker(peer)
                    info = _retry_call(
                        peer_obj.get_info if hasattr(peer_obj, "get_info") else lambda: peer_obj.info,
                        attempts=DATA_RETRY_ATTEMPTS, label=f"peer info {peer}"
                    ) or {}
                    _YF_INFO_CACHE[cache_key] = dict(info)
                growth = safe_float(info.get("revenueGrowth"))
                gross_margin = safe_float(info.get("grossMargins"))
                operating_margin = safe_float(info.get("operatingMargins"))
                net_margin = safe_float(info.get("profitMargins"))
                roe = safe_float(info.get("returnOnEquity"))
                snapshot = {
                    "Target_Ticker": ticker, "Peer_Ticker": peer,
                    "Peer_Company": info.get("longName") or info.get("shortName") or peer,
                    "Peer_Sector": info.get("sector") or "N/A", "Peer_Industry": info.get("industry") or "N/A",
                    "PE": safe_float(info.get("trailingPE")) if safe_float(info.get("trailingPE")) and safe_float(info.get("trailingPE")) > 0 else None,
                    "Forward_PE": safe_float(info.get("forwardPE")) if safe_float(info.get("forwardPE")) and safe_float(info.get("forwardPE")) > 0 else None,
                    "PS": safe_float(info.get("priceToSalesTrailing12Months")) if safe_float(info.get("priceToSalesTrailing12Months")) and safe_float(info.get("priceToSalesTrailing12Months")) > 0 else None,
                    "PB": safe_float(info.get("priceToBook")) if safe_float(info.get("priceToBook")) and safe_float(info.get("priceToBook")) > 0 else None,
                    "EV_EBITDA": safe_float(info.get("enterpriseToEbitda")) if safe_float(info.get("enterpriseToEbitda")) and safe_float(info.get("enterpriseToEbitda")) > 0 else None,
                    "Revenue_Growth": growth, "Gross_Margin": gross_margin,
                    "Operating_Margin": operating_margin, "Net_Margin": net_margin, "ROE": roe,
                    "Peer_Data_Source": "Yahoo Finance via yfinance", "Peer_Snapshot_Time": run_stamp,
                    "Peer_Selection_Method": peer_mode,
                }
                snapshots.append(snapshot)
                peer_metrics.append(snapshot)
            except Exception as exc:
                diagnostics.append({"Ticker": ticker, "Stage": "PEER_DATA", "Issue": f"{peer}: {type(exc).__name__}: {exc}"})

        for metric, (target_col, metric_kind) in metric_map.items():
            tv = safe_float(target.get(target_col))
            peer_values = [safe_float(p.get(metric)) for p in peer_metrics if safe_float(p.get(metric)) is not None]
            if not peer_values:
                comparison_rows.append({
                    "Ticker": ticker, "Sector_Profile": profile, "Metric": metric,
                    "Company_Value": tv, "Peer_Median": None, "Peer_Count": 0,
                    "Difference_vs_Peer_Median_Pct": None, "Comparison": "No peer data available",
                    "Peer_Selection_Method": peer_mode,
                })
                continue
            med = float(np.median(peer_values))
            diff = (tv - med) / abs(med) if tv is not None and med != 0 else None
            if tv is None:
                label = "Company metric unavailable"
            elif metric_kind == "multiple":
                label = "Below peer median" if tv < med else "Above peer median" if tv > med else "At peer median"
            else:
                label = "Below peer median" if tv < med else "Above peer median" if tv > med else "At peer median"
            comparison_rows.append({
                "Ticker": ticker, "Sector_Profile": profile, "Metric": metric,
                "Company_Value": tv, "Peer_Median": med, "Peer_Count": len(peer_values),
                "Difference_vs_Peer_Median_Pct": diff, "Comparison": label,
                "Peer_Selection_Method": peer_mode,
            })
    return pd.DataFrame(comparison_rows), pd.DataFrame(snapshots)


def prepare_backtest_outputs(price_histories, diagnostics=None):
    """Run only when user supplies dated signals; no current fundamentals are reused historically."""
    diagnostics = diagnostics if diagnostics is not None else []
    if not str(BACKTEST_SIGNALS_CSV or "").strip():
        summary = pd.DataFrame([{
            "Ticker": "", "Backtest_Status": "DISABLED",
            "Note": "Set BACKTEST_SIGNALS_CSV to a CSV with Date,Ticker,Signal. Current Yahoo fundamentals are not point-in-time data.",
        }])
        return summary, pd.DataFrame()
    csv_path = Path(BACKTEST_SIGNALS_CSV).expanduser()
    if not csv_path.exists():
        diagnostics.append({"Ticker": "", "Stage": "BACKTEST", "Issue": f"Signals CSV not found: {csv_path}"})
        return pd.DataFrame([{"Ticker": "", "Backtest_Status": "ERROR", "Note": f"Signals CSV not found: {csv_path}"}]), pd.DataFrame()
    try:
        signals = pd.read_csv(csv_path)
        required = {"Date", "Ticker", "Signal"}
        if not required.issubset(signals.columns):
            raise ValueError("signals CSV must contain Date,Ticker,Signal columns")
    except Exception as exc:
        diagnostics.append({"Ticker": "", "Stage": "BACKTEST", "Issue": f"{type(exc).__name__}: {exc}"})
        return pd.DataFrame([{"Ticker": "", "Backtest_Status": "ERROR", "Note": str(exc)}]), pd.DataFrame()

    summaries, daily_frames = [], []
    for ticker, price_df in price_histories.items():
        try:
            summary, daily = run_strategy_backtest(price_df, signals, ticker)
            summary["Signals_File"] = str(csv_path)
            summaries.append(summary)
            daily_frames.append(daily)
        except Exception as exc:
            diagnostics.append({"Ticker": ticker, "Stage": "BACKTEST", "Issue": f"{type(exc).__name__}: {exc}"})
            summaries.append({"Ticker": ticker, "Backtest_Status": "ERROR", "Note": f"{type(exc).__name__}: {exc}"})
    return pd.DataFrame(summaries), pd.concat(daily_frames, ignore_index=True) if daily_frames else pd.DataFrame()


def run_automated_tests():
    """Offline deterministic smoke tests; run with `python ...v7.py --self-test`."""
    import unittest

    class EngineV7Tests(unittest.TestCase):
        def test_ticker_normalization(self):
            self.assertEqual(_valid_ticker("  pltr  "), "PLTR")

        def test_safe_div_missing_zero(self):
            self.assertIsNone(safe_div(1, 0))
            self.assertEqual(safe_div(6, 3), 2.0)

        def test_sector_specific_profile(self):
            self.assertEqual(sector_profile("Financial Services")["profile"], "Financial Services")
            self.assertFalse(sector_profile("Financial Services")["use_fcf_yield"])
            self.assertGreater(sector_profile("Technology")["pe_max"], sector_profile("General")["pe_max"])

        def test_industry_specific_profile(self):
            software = industry_aware_profile("Technology", "Software—Application")
            bank = industry_aware_profile("Financial Services", "Banks—Diversified")
            self.assertIn("software", software["industry_rule"])
            self.assertEqual(bank["pe_max"], 18.0)
            self.assertEqual(bank["sector_category"], "Financial Services")

        def test_dcf_calculates_scenarios(self):
            out = calculate_dcf_scenarios(100, 50, 25, 10, 0.08, 0.05, years=5)
            self.assertEqual(out["DCF_Status"], "OK")
            self.assertIsNotNone(out["DCF_Base_Fair_Value"])
            self.assertGreater(out["DCF_Base_Fair_Value"], 0)
            self.assertGreater(out["DCF_Bull_Fair_Value"], out["DCF_Bear_Fair_Value"])

        def test_dcf_does_not_fabricate_value_for_negative_fcf(self):
            out = calculate_dcf_scenarios(-5, 50, 25, 10, 0.08, 0.05)
            self.assertEqual(out["DCF_Status"], "FCF_NON_POSITIVE_OR_MISSING")
            self.assertIsNone(out["DCF_Base_Fair_Value"])

        def test_scores_separate_quality_and_valuation(self):
            q, total = combine_investment_score(8, 8, 8, 2)
            self.assertAlmostEqual(q, 8.0, places=6)
            self.assertAlmostEqual(total, 6.2, places=6)

        def test_freshness_flags_stale_quote(self):
            self.assertEqual(data_freshness_status(5, 100), "STALE_PRICE")
            self.assertEqual(data_freshness_status(1, 600), "STALE_STATEMENTS")
            self.assertEqual(data_freshness_status(1, 100), "FRESH_WITHIN_RULES")

        def test_backtest_lags_signal_one_bar(self):
            idx = pd.to_datetime(["2024-01-01", "2024-01-02", "2024-01-03", "2024-01-04"])
            prices = pd.DataFrame({"Close": [100.0, 110.0, 121.0, 121.0]}, index=idx)
            signals = pd.DataFrame({"Date": ["2024-01-01", "2024-01-03"], "Ticker": ["ABC", "ABC"], "Signal": [1, 0]})
            summary, daily = run_strategy_backtest(prices, signals, "ABC")
            self.assertEqual(summary["Backtest_Status"], "OK")
            self.assertEqual(daily.loc[1, "Position_For_Return"], 1.0)
            self.assertEqual(daily.loc[2, "Position_For_Return"], 1.0)
            self.assertEqual(daily.loc[3, "Position_For_Return"], 0.0)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(EngineV7Tests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    print(f"Automated tests: {result.testsRun - len(result.failures) - len(result.errors)}/{result.testsRun} passed")
    return result.wasSuccessful()



# =========================================================
# OPTIONS ANALYSIS
# =========================================================
# หมายเหตุ:
# - Yahoo/yfinance ให้ option expirations และ option_chain(expiry)
#   พร้อม calls/puts; fields หลัก ได้แก่ strike, lastPrice, bid, ask,
#   volume, openInterest และ impliedVolatility
# - Greeks/IV ที่คำนวณเพิ่มด้านล่างเป็น model-based และไม่ควรตีความว่า
#   Yahoo ยืนยันค่าพวกนี้โดยตรง
# - OI ไม่บอกว่าใครเป็น long/short จึงไม่สรุป dealer positioning แบบฟันธง
# - Max Pain เป็น descriptive statistic ไม่ใช่ตัวทำนายราคา
# =========================================================


def _norm_pdf(x):
    try:
        return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)
    except Exception:
        return None


def _norm_cdf(x):
    try:
        return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))
    except Exception:
        return None


def _option_mid(row):
    bid = safe_float(row.get("bid"))
    ask = safe_float(row.get("ask"))
    last = safe_float(row.get("lastPrice"))

    if bid is not None and ask is not None and bid >= 0 and ask >= 0 and ask >= bid:
        mid = (bid + ask) / 2.0
        if mid > OPTIONS_MIN_QUOTE:
            return mid, "mid"
    if last is not None and last >= 0:
        return last, "lastPrice"
    return None, "missing"


def _bs_price_greeks(option_type, spot, strike, t, rate, dividend_yield, iv):
    spot = safe_float(spot)
    strike = safe_float(strike)
    t = safe_float(t)
    rate = safe_float(rate)
    dividend_yield = safe_float(dividend_yield)
    iv = safe_float(iv)

    if any(v is None for v in [spot, strike, t, rate, dividend_yield, iv]):
        return {}
    if spot <= 0 or strike <= 0 or t <= 0 or iv <= 0:
        return {}

    try:
        sqrt_t = math.sqrt(t)
        d1 = (
            math.log(spot / strike)
            + (rate - dividend_yield + 0.5 * iv * iv) * t
        ) / (iv * sqrt_t)
        d2 = d1 - iv * sqrt_t

        nd1 = _norm_cdf(d1)
        nd2 = _norm_cdf(d2)
        nmd1 = _norm_cdf(-d1)
        nmd2 = _norm_cdf(-d2)
        pdf_d1 = _norm_pdf(d1)

        if any(v is None for v in [nd1, nd2, nmd1, nmd2, pdf_d1]):
            return {}

        disc_q = math.exp(-dividend_yield * t)
        disc_r = math.exp(-rate * t)

        if option_type == "call":
            price = spot * disc_q * nd1 - strike * disc_r * nd2
            delta = disc_q * nd1
            theta_annual = (
                -(spot * disc_q * pdf_d1 * iv) / (2.0 * sqrt_t)
                - rate * strike * disc_r * nd2
                + dividend_yield * spot * disc_q * nd1
            )
            rho = strike * t * disc_r * nd2
            prob_itm = nd2
        else:
            price = strike * disc_r * nmd2 - spot * disc_q * nmd1
            delta = disc_q * (nd1 - 1.0)
            theta_annual = (
                -(spot * disc_q * pdf_d1 * iv) / (2.0 * sqrt_t)
                + rate * strike * disc_r * nmd2
                - dividend_yield * spot * disc_q * nmd1
            )
            rho = -strike * t * disc_r * nmd2
            prob_itm = nmd2

        gamma = disc_q * pdf_d1 / (spot * iv * sqrt_t)
        vega = spot * disc_q * pdf_d1 * sqrt_t

        return {
            "BS_Price": price,
            "Delta": delta,
            "Gamma": gamma,
            "Theta_Annual": theta_annual,
            "Theta_Daily": theta_annual / 365.25,
            "Vega": vega,
            "Vega_1pct": vega / 100.0,
            "Rho": rho,
            "Prob_ITM": prob_itm,
            "D1": d1,
            "D2": d2,
        }
    except Exception:
        return {}


def _implied_vol_bisection(option_type, market_price, spot, strike, t, rate, dividend_yield):
    market_price = safe_float(market_price)
    spot = safe_float(spot)
    strike = safe_float(strike)
    t = safe_float(t)
    rate = safe_float(rate)
    dividend_yield = safe_float(dividend_yield)

    if any(v is None for v in [market_price, spot, strike, t, rate, dividend_yield]):
        return None
    if market_price <= 0 or spot <= 0 or strike <= 0 or t <= 0:
        return None

    intrinsic = max(
        0.0,
        spot * math.exp(-dividend_yield * t) - strike * math.exp(-rate * t)
    ) if option_type == "call" else max(
        0.0,
        strike * math.exp(-rate * t) - spot * math.exp(-dividend_yield * t)
    )
    # Very small time value makes IV numerically unstable.
    if market_price < intrinsic * 0.999:
        return None

    lo = OPTIONS_IV_LOWER
    hi = OPTIONS_IV_UPPER

    def price_for_iv(iv):
        g = _bs_price_greeks(
            option_type, spot, strike, t, rate, dividend_yield, iv
        )
        return safe_float(g.get("BS_Price")) if g else None

    p_lo = price_for_iv(lo)
    p_hi = price_for_iv(hi)
    if p_lo is None or p_hi is None:
        return None

    if market_price < p_lo * 0.999 or market_price > p_hi * 1.001:
        return None

    for _ in range(80):
        mid = (lo + hi) / 2.0
        p_mid = price_for_iv(mid)
        if p_mid is None:
            return None
        if abs(p_mid - market_price) <= max(1e-7, market_price * 1e-5):
            return mid
        if p_mid > market_price:
            hi = mid
        else:
            lo = mid

    return (lo + hi) / 2.0


def _select_expirations(expirations):
    parsed = []
    today = pd.Timestamp.now().date()

    for x in expirations or []:
        try:
            d = pd.Timestamp(x).date()
            dte = max(0, (d - today).days)
            if dte <= OPTIONS_MAX_DTE:
                parsed.append((str(x), dte))
        except Exception:
            continue

    if not parsed:
        return []

    parsed = sorted(parsed, key=lambda z: (z[1], z[0]))
    selected = []

    # Always keep the nearest available expiry.
    selected.append(parsed[0])

    # Then select expiries closest to the requested DTE buckets.
    for target in OPTIONS_TARGET_DTES:
        candidate = min(parsed, key=lambda z: abs(z[1] - target))
        if candidate not in selected:
            selected.append(candidate)

    # Fill remaining slots by chronological order.
    for candidate in parsed:
        if candidate not in selected:
            selected.append(candidate)
        if len(selected) >= OPTIONS_MAX_EXPIRATIONS:
            break

    return sorted(selected, key=lambda z: (z[1], z[0]))[:OPTIONS_MAX_EXPIRATIONS]


def _prepare_option_rows(df, option_type, ticker, expiry, spot, rate, dividend_yield, dte, t_years):
    rows = []
    if df is None or df.empty:
        return pd.DataFrame()

    work = df.copy()
    for col in ["strike", "lastPrice", "bid", "ask", "volume", "openInterest", "impliedVolatility"]:
        if col not in work.columns:
            work[col] = np.nan

    for _, row in work.iterrows():
        strike = safe_float(row.get("strike"))
        if strike is None or strike <= 0:
            continue

        market_mid, mid_source = _option_mid(row)
        yahoo_iv = safe_float(row.get("impliedVolatility"))

        iv = yahoo_iv if yahoo_iv is not None and 0 < yahoo_iv < OPTIONS_IV_UPPER else None
        iv_source = "Yahoo_IV" if iv is not None else None

        if iv is None and market_mid is not None and mid_source == "mid":
            # IV inversion can be costly and unreliable for stale last-trade prices.
            # Only invert when a two-sided quote exists, is non-crossed, and activity is present.
            raw_bid = safe_float(row.get("bid"))
            raw_ask = safe_float(row.get("ask"))
            raw_volume = safe_float(row.get("volume")) or 0.0
            raw_oi = safe_float(row.get("openInterest")) or 0.0
            quote_is_usable = (
                raw_bid is not None and raw_ask is not None
                and raw_bid >= 0 and raw_ask > 0 and raw_ask >= raw_bid
                and (raw_volume > 0 or raw_oi > 0)
                and (raw_ask - raw_bid) / market_mid <= 0.50
            ) if market_mid > 0 else False
            if quote_is_usable:
                iv = _implied_vol_bisection(
                    option_type, market_mid, spot, strike, t_years, rate, dividend_yield
                )
                if iv is not None:
                    iv_source = "BS_Inverted"

        greeks = _bs_price_greeks(
            option_type, spot, strike, t_years, rate, dividend_yield, iv
        ) if iv is not None else {}

        intrinsic = (
            max(0.0, spot - strike)
            if option_type == "call"
            else max(0.0, strike - spot)
        )
        time_value = max(0.0, market_mid - intrinsic) if market_mid is not None else None

        bid = safe_float(row.get("bid"))
        ask = safe_float(row.get("ask"))
        spread = (ask - bid) if bid is not None and ask is not None and ask >= bid else None
        spread_pct = safe_div(spread, market_mid)

        volume = safe_float(row.get("volume")) or 0.0
        oi = safe_float(row.get("openInterest")) or 0.0

        delta = safe_float(greeks.get("Delta"))
        gamma = safe_float(greeks.get("Gamma"))
        theta_daily = safe_float(greeks.get("Theta_Daily"))
        vega_1pct = safe_float(greeks.get("Vega_1pct"))

        row_out = {
            "Ticker": ticker.upper(),
            "Expiration": str(expiry),
            "DTE": dte,
            "T_Years": t_years,
            "Option_Type": option_type.upper(),
            "Contract_Symbol": row.get("contractSymbol"),
            "Strike": strike,
            "Spot": spot,
            "Moneyness": safe_div(strike, spot),
            "Distance_From_Spot_Pct": safe_div(strike - spot, spot),
            "Last_Trade_Date": row.get("lastTradeDate"),
            "Last_Price": safe_float(row.get("lastPrice")),
            "Bid": bid,
            "Ask": ask,
            "Mid": market_mid,
            "Mid_Source": mid_source,
            "Spread": spread,
            "Spread_Pct": spread_pct,
            "Volume": volume,
            "Open_Interest": oi,
            "OI_Notional": oi * OPTIONS_CONTRACT_MULTIPLIER * spot,
            "Volume_Notional": volume * OPTIONS_CONTRACT_MULTIPLIER * spot,
            "Yahoo_IV": yahoo_iv,
            "IV_Used": iv,
            "IV_Source": iv_source,
            "Intrinsic_Value": intrinsic,
            "Time_Value": time_value,
            "BS_Price": greeks.get("BS_Price"),
            "Model_Edge": (
                market_mid - greeks.get("BS_Price")
                if market_mid is not None and greeks.get("BS_Price") is not None
                else None
            ),
            "Delta": delta,
            "Gamma": gamma,
            "Theta_Annual": greeks.get("Theta_Annual"),
            "Theta_Daily": theta_daily,
            "Vega": greeks.get("Vega"),
            "Vega_1pct": vega_1pct,
            "Rho": greeks.get("Rho"),
            "Prob_ITM": greeks.get("Prob_ITM"),
            "D1": greeks.get("D1"),
            "D2": greeks.get("D2"),
            # Descriptive exposures only. OI does not reveal dealer side.
            "Long_Gamma_Exposure_1pct": (
                gamma * oi * OPTIONS_CONTRACT_MULTIPLIER * spot * spot * 0.01
                if gamma is not None else None
            ),
            "Delta_Exposure_1pct": (
                delta * oi * OPTIONS_CONTRACT_MULTIPLIER * spot * 0.01
                if delta is not None else None
            ),
            "Theta_Decay_1D_OI": (
                theta_daily * oi * OPTIONS_CONTRACT_MULTIPLIER
                if theta_daily is not None else None
            ),
            "Vega_Exposure_1pct_OI": (
                vega_1pct * oi * OPTIONS_CONTRACT_MULTIPLIER
                if vega_1pct is not None else None
            ),
            "In_The_Money_Yahoo": row.get("inTheMoney"),
            "Contract_Size": row.get("contractSize"),
            "Currency": row.get("currency"),
        }

        rows.append(row_out)

    return pd.DataFrame(rows)


def _weighted_mean(series, weights):
    s = pd.to_numeric(series, errors="coerce")
    w = pd.to_numeric(weights, errors="coerce")
    mask = s.notna() & w.notna() & (w > 0)
    if not mask.any():
        return None
    try:
        return float(np.average(s[mask], weights=w[mask]))
    except Exception:
        return None


def _max_pain(chain_df, strikes):
    """Vectorized max-pain calculation with prefix sums (same statistic, less Python looping)."""
    if chain_df is None or chain_df.empty or not strikes:
        return None, None

    settlements = np.asarray(sorted(set(float(x) for x in strikes if safe_float(x) is not None)), dtype=float)
    if settlements.size == 0:
        return None, None

    calls = chain_df[chain_df["Option_Type"] == "CALL"]
    puts = chain_df[chain_df["Option_Type"] == "PUT"]

    def grouped_arrays(frame):
        if frame.empty:
            return np.asarray([], dtype=float), np.asarray([], dtype=float)
        grouped = frame.groupby("Strike", as_index=False)["Open_Interest"].sum().sort_values("Strike")
        ks = pd.to_numeric(grouped["Strike"], errors="coerce").to_numpy(dtype=float)
        oi = pd.to_numeric(grouped["Open_Interest"], errors="coerce").fillna(0).to_numpy(dtype=float)
        mask = np.isfinite(ks) & np.isfinite(oi) & (oi >= 0)
        return ks[mask], oi[mask]

    call_k, call_oi = grouped_arrays(calls)
    put_k, put_oi = grouped_arrays(puts)

    call_prefix_oi = np.concatenate(([0.0], np.cumsum(call_oi)))
    call_prefix_koi = np.concatenate(([0.0], np.cumsum(call_k * call_oi)))
    put_prefix_oi = np.concatenate(([0.0], np.cumsum(put_oi)))
    put_prefix_koi = np.concatenate(([0.0], np.cumsum(put_k * put_oi)))

    # Calls pay when settlement > strike; puts pay when settlement < strike.
    call_idx = np.searchsorted(call_k, settlements, side="left")
    put_idx = np.searchsorted(put_k, settlements, side="right")
    call_payout = settlements * call_prefix_oi[call_idx] - call_prefix_koi[call_idx]
    put_total_oi = put_prefix_oi[-1]
    put_total_koi = put_prefix_koi[-1]
    put_payout = (put_total_koi - put_prefix_koi[put_idx]) - settlements * (put_total_oi - put_prefix_oi[put_idx])
    payouts = np.maximum(0.0, call_payout + put_payout) * OPTIONS_CONTRACT_MULTIPLIER

    best_idx = int(np.argmin(payouts))
    return float(settlements[best_idx]), float(payouts[best_idx])


def _find_delta_iv(df, target_delta):
    if df is None or df.empty or "Delta" not in df.columns:
        return None, None

    work = df.copy()
    work["Delta"] = pd.to_numeric(work["Delta"], errors="coerce")
    work["IV_Used"] = pd.to_numeric(work["IV_Used"], errors="coerce")
    work = work.dropna(subset=["Delta", "IV_Used"])

    if work.empty:
        return None, None

    idx = (work["Delta"] - target_delta).abs().idxmin()
    try:
        return safe_float(work.loc[idx, "IV_Used"]), safe_float(work.loc[idx, "Strike"])
    except Exception:
        return None, None


def _build_expiry_summary(chain_df, expiry, dte, spot, realized_vol):
    if chain_df is None or chain_df.empty:
        return None

    calls = chain_df[chain_df["Option_Type"] == "CALL"].copy()
    puts = chain_df[chain_df["Option_Type"] == "PUT"].copy()

    call_volume = float(calls["Volume"].sum())
    put_volume = float(puts["Volume"].sum())
    call_oi = float(calls["Open_Interest"].sum())
    put_oi = float(puts["Open_Interest"].sum())

    pcr_volume = safe_div(put_volume, call_volume)
    pcr_oi = safe_div(put_oi, call_oi)

    strikes = sorted(set(pd.to_numeric(chain_df["Strike"], errors="coerce").dropna().tolist()))
    if not strikes:
        return None

    atm_strike = min(strikes, key=lambda k: abs(k - spot))
    atm_calls = calls[calls["Strike"] == atm_strike]
    atm_puts = puts[puts["Strike"] == atm_strike]

    atm_call_iv = _weighted_mean(atm_calls["IV_Used"], atm_calls["Open_Interest"])
    atm_put_iv = _weighted_mean(atm_puts["IV_Used"], atm_puts["Open_Interest"])
    atm_iv_candidates = [x for x in [atm_call_iv, atm_put_iv] if x is not None]
    atm_iv = float(np.mean(atm_iv_candidates)) if atm_iv_candidates else None

    call_mid = _weighted_mean(atm_calls["Mid"], atm_calls["Open_Interest"])
    put_mid = _weighted_mean(atm_puts["Mid"], atm_puts["Open_Interest"])
    if call_mid is None:
        call_mid = safe_float(atm_calls["Mid"].mean()) if not atm_calls.empty else None
    if put_mid is None:
        put_mid = safe_float(atm_puts["Mid"].mean()) if not atm_puts.empty else None

    straddle = call_mid + put_mid if call_mid is not None and put_mid is not None else None
    expected_move_pct = safe_div(straddle, spot)
    expected_move_abs = straddle
    upper_be = spot + straddle if straddle is not None else None
    lower_be = max(0.0, spot - straddle) if straddle is not None else None

    call_25d_iv, call_25d_strike = _find_delta_iv(calls, 0.25)
    put_25d_iv, put_25d_strike = _find_delta_iv(puts, -0.25)
    skew_25d = (
        put_25d_iv - call_25d_iv
        if put_25d_iv is not None and call_25d_iv is not None
        else None
    )

    max_pain_strike, max_pain_payout = _max_pain(chain_df, strikes)

    iv_rv_spread = (
        atm_iv - realized_vol
        if atm_iv is not None and realized_vol is not None
        else None
    )
    iv_rv_ratio = safe_div(atm_iv, realized_vol)

    gamma_1pct = safe_float(chain_df["Long_Gamma_Exposure_1pct"].sum())
    delta_1pct = safe_float(chain_df["Delta_Exposure_1pct"].sum())
    theta_1d = safe_float(chain_df["Theta_Decay_1D_OI"].sum())
    vega_1pct = safe_float(chain_df["Vega_Exposure_1pct_OI"].sum())

    valid_iv = chain_df["IV_Used"].dropna()
    iv_min = safe_float(valid_iv.min()) if not valid_iv.empty else None
    iv_max = safe_float(valid_iv.max()) if not valid_iv.empty else None

    liquid = chain_df[
        (chain_df["Open_Interest"] > 0) | (chain_df["Volume"] > 0)
    ]
    liquidity_coverage = safe_div(len(liquid), len(chain_df)) if len(chain_df) else None

    return {
        "Ticker": chain_df["Ticker"].iloc[0],
        "Expiration": expiry,
        "DTE": dte,
        "Spot": spot,
        "ATM_Strike": atm_strike,
        "ATM_Call_IV": atm_call_iv,
        "ATM_Put_IV": atm_put_iv,
        "ATM_IV": atm_iv,
        "IV_Min": iv_min,
        "IV_Max": iv_max,
        "25D_Call_IV": call_25d_iv,
        "25D_Call_Strike": call_25d_strike,
        "25D_Put_IV": put_25d_iv,
        "25D_Put_Strike": put_25d_strike,
        "25D_Skew_PutMinusCall": skew_25d,
        "Call_Mid_ATM": call_mid,
        "Put_Mid_ATM": put_mid,
        "ATM_Straddle": straddle,
        "Expected_Move_$": expected_move_abs,
        "Expected_Move_%": expected_move_pct,
        "Lower_Breakeven": lower_be,
        "Upper_Breakeven": upper_be,
        "Call_Volume": call_volume,
        "Put_Volume": put_volume,
        "Put_Call_Volume": pcr_volume,
        "Call_OI": call_oi,
        "Put_OI": put_oi,
        "Put_Call_OI": pcr_oi,
        "Call_OI_Notional": safe_float(calls["OI_Notional"].sum()),
        "Put_OI_Notional": safe_float(puts["OI_Notional"].sum()),
        "IV_Weighted_OI": _weighted_mean(chain_df["IV_Used"], chain_df["Open_Interest"]),
        "IV_Weighted_Volume": _weighted_mean(chain_df["IV_Used"], chain_df["Volume"]),
        "Realized_Volatility_Annual": realized_vol,
        "IV_minus_Realized_Vol": iv_rv_spread,
        "IV_to_Realized_Ratio": iv_rv_ratio,
        "Max_Pain_Strike": max_pain_strike,
        "Max_Pain_Distance_%": safe_div(max_pain_strike - spot, spot) if max_pain_strike is not None else None,
        "Max_Pain_Total_Payout": max_pain_payout,
        "Long_Gamma_Exposure_1pct": gamma_1pct,
        "Delta_Exposure_1pct": delta_1pct,
        "Theta_Decay_1D_OI": theta_1d,
        "Vega_Exposure_1pct_OI": vega_1pct,
        "Liquidity_Coverage": liquidity_coverage,
        "Contracts": len(chain_df),
    }


def _nearest_summary(summary_df, target_dte):
    if summary_df is None or summary_df.empty:
        return None
    idx = (summary_df["DTE"] - target_dte).abs().idxmin()
    return summary_df.loc[idx].to_dict()


def _bs_probability_beyond_level(spot, level, t_years, rate, dividend_yield, iv, option_type):
    """Black-Scholes risk-neutral probability of finishing beyond a price level.

    This is a model-implied probability under risk-neutral assumptions, NOT a
    real-world forecast and NOT a guarantee of the probability of profit.
    """
    spot = safe_float(spot)
    level = safe_float(level)
    t_years = safe_float(t_years)
    rate = safe_float(rate)
    dividend_yield = safe_float(dividend_yield)
    iv = safe_float(iv)
    if any(v is None for v in [spot, level, t_years, rate, dividend_yield, iv]):
        return None
    if spot <= 0 or t_years <= 0 or iv <= 0:
        return None
    if option_type.lower() == "put" and level <= 0:
        return 0.0
    if level <= 0:
        return 1.0 if option_type.lower() == "call" else 0.0
    try:
        d2 = (
            math.log(spot / level)
            + (rate - dividend_yield - 0.5 * iv * iv) * t_years
        ) / (iv * math.sqrt(t_years))
        if option_type.lower() == "call":
            return max(0.0, min(1.0, _norm_cdf(d2)))
        return max(0.0, min(1.0, _norm_cdf(-d2)))
    except Exception:
        return None


def _liquidity_score_from_spread(spread_pct):
    """Heuristic execution-quality score (0-100); lower bid/ask spread is better."""
    x = safe_float(spread_pct)
    if x is None or x < 0:
        return None
    if x <= 0.02:
        return 100.0
    if x <= 0.05:
        return 85.0
    if x <= 0.10:
        return 65.0
    if x <= 0.20:
        return 35.0
    if x <= 0.35:
        return 15.0
    return 0.0


def _iv_relative_value_score(iv_rv_ratio):
    """Relative premium heuristic for option buyers; compares IV to historical RV."""
    x = safe_float(iv_rv_ratio)
    if x is None or x <= 0:
        return None
    if x <= 0.70:
        return 95.0
    if x <= 0.90:
        return 85.0
    if x <= 1.10:
        return 65.0
    if x <= 1.30:
        return 45.0
    if x <= 1.60:
        return 25.0
    return 10.0


def _move_efficiency_score(required_move_pct, move_proxy_pct):
    """Higher score if the breakeven move is small relative to the straddle proxy."""
    req = safe_float(required_move_pct)
    move = safe_float(move_proxy_pct)
    if req is None or move is None or move <= 0 or req < 0:
        return None
    ratio = req / move
    if ratio <= 0.50:
        return 100.0
    if ratio <= 0.75:
        return 85.0
    if ratio <= 1.00:
        return 70.0
    if ratio <= 1.50:
        return 45.0
    if ratio <= 2.00:
        return 25.0
    return 5.0


def _weighted_value_score(components):
    """Weighted, transparent heuristic score; renormalize when inputs are missing."""
    weights = {
        "liquidity": 0.30,
        "iv_relative_value": 0.30,
        "move_efficiency": 0.25,
        "probability": 0.15,
    }
    valid = [(weights[k], safe_float(v)) for k, v in components.items()
             if k in weights and safe_float(v) is not None]
    if not valid:
        return None, 0
    total_w = sum(w for w, _ in valid)
    score = sum(w * v for w, v in valid) / total_w
    return max(0.0, min(100.0, score)), len(valid)


def _value_label(score, components_available):
    if score is None or components_available < 3:
        return "ข้อมูลไม่พอประเมิน"
    if score >= 75:
        return "ค่อนข้างน่าสนใจตามเกณฑ์"
    if score >= 60:
        return "พอพิจารณา / รอจังหวะ"
    if score >= 45:
        return "ปานกลาง / สัญญาณผสม"
    return "ไม่น่าสนใจตามเกณฑ์"


def _option_entry_price(row, side="buy"):
    """Use ask for a buy and bid for a sell when available; otherwise fall back."""
    bid = safe_float(row.get("Bid"))
    ask = safe_float(row.get("Ask"))
    mid = safe_float(row.get("Mid"))
    if side == "buy" and ask is not None and ask > 0 and (bid is None or ask >= bid):
        return ask, "Ask"
    if side == "sell" and bid is not None and bid > 0 and (ask is None or ask >= bid):
        return bid, "Bid"
    if mid is not None and mid > 0:
        return mid, "Mid_or_last_fallback"
    return None, "missing"


def _profit_at_expiry(option_type, spot_at_expiry, strike, entry_premium):
    st = max(0.0, safe_float(spot_at_expiry) or 0.0)
    k = safe_float(strike)
    premium = safe_float(entry_premium)
    if k is None or premium is None:
        return None
    intrinsic = max(st - k, 0.0) if option_type.upper() == "CALL" else max(k - st, 0.0)
    return intrinsic - premium


def _make_scenario_prices(spot, move_abs):
    spot = safe_float(spot)
    move_abs = safe_float(move_abs)
    if spot is None or spot <= 0:
        return {}
    if move_abs is None or move_abs <= 0:
        return {"Down2x": spot, "Down1x": spot, "Spot": spot, "Up1x": spot, "Up2x": spot}
    return {
        "Down2x": max(0.0, spot - 2.0 * move_abs),
        "Down1x": max(0.0, spot - move_abs),
        "Spot": spot,
        "Up1x": spot + move_abs,
        "Up2x": spot + 2.0 * move_abs,
    }


def build_option_value_analysis(chain_df, expiry_df, risk_free_rate, dividend_yield):
    """Rank long calls/puts by relative value and show per-contract expiry P/L scenarios."""
    columns = [
        "Ticker", "Strategy", "Expiration", "DTE", "Spot", "Strike", "Option_Type",
        "Contract_Symbol", "Volume", "Open_Interest", "Bid", "Ask", "Mid", "Entry_Premium", "Entry_Quote_Source",
        "Entry_Contract_Cost_$", "Breakeven", "Required_Move_%", "ATM_Straddle_Move_Proxy_$",
        "ATM_Straddle_Move_Proxy_%", "Required_Move_vs_Move_Proxy", "IV_Used", "Realized_Volatility_Annual",
        "IV_to_Realized_Ratio", "Delta", "Gamma", "Theta_Daily", "Vega_1pct", "Prob_ITM_Model",
        "Model_Profit_Probability_RiskNeutral", "Max_Loss_$", "Max_Gain_$", "Spread_Pct",
        "Liquidity_Score", "IV_RV_Score", "Move_Efficiency_Score", "Probability_Score",
        "Value_Score_0_100", "Value_Rating", "Value_Components_Available", "Value_Data_Confidence_%", "Value_Concerns",
        "Scenario_Move_Basis", "Scenario_Down2x_Underlying", "PnL_Down2xMove_$", "Return_Down2xMove_%",
        "Scenario_Down1x_Underlying", "PnL_Down1xMove_$", "Return_Down1xMove_%",
        "Scenario_Spot_Underlying", "PnL_at_Spot_$", "Return_at_Spot_%",
        "Scenario_Up1x_Underlying", "PnL_Up1xMove_$", "Return_Up1xMove_%",
        "Scenario_Up2x_Underlying", "PnL_Up2xMove_$", "Return_Up2xMove_%",
    ]
    if chain_df is None or chain_df.empty:
        return pd.DataFrame(columns=columns)

    expiry_lookup = {}
    if expiry_df is not None and not expiry_df.empty:
        for _, erow in expiry_df.iterrows():
            expiry_lookup[str(erow.get("Expiration"))] = erow.to_dict()

    output = []
    multiplier = float(OPTIONS_CONTRACT_MULTIPLIER)
    for _, row in chain_df.iterrows():
        opt_type = str(row.get("Option_Type", "")).upper()
        if opt_type not in ("CALL", "PUT"):
            continue
        spot = safe_float(row.get("Spot"))
        strike = safe_float(row.get("Strike"))
        iv = safe_float(row.get("IV_Used"))
        dte = safe_float(row.get("DTE"))
        t_years = safe_float(row.get("T_Years"))
        if t_years is None and dte is not None:
            t_years = max(dte / 365.25, 0.25 / 365.25)
        entry, entry_src = _option_entry_price(row, "buy")
        if spot is None or strike is None or spot <= 0 or strike <= 0 or entry is None or entry <= 0:
            continue

        exp_data = expiry_lookup.get(str(row.get("Expiration")), {})
        move_abs = safe_float(exp_data.get("Expected_Move_$"))
        move_basis = "ATM straddle premium proxy"
        if move_abs is None or move_abs <= 0:
            move_abs = (spot * iv * math.sqrt(t_years)) if iv and t_years else None
            move_basis = "IV x sqrt(T) fallback (approx. 1-sigma)"
        move_pct = safe_div(move_abs, spot)

        if opt_type == "CALL":
            breakeven = strike + entry
            required_move_pct = max(0.0, safe_div(breakeven, spot) - 1.0) if safe_div(breakeven, spot) is not None else None
            max_gain = None  # theoretically unlimited
        else:
            breakeven = strike - entry
            required_move_pct = max(0.0, 1.0 - safe_div(breakeven, spot)) if safe_div(breakeven, spot) is not None else None
            max_gain = max(0.0, strike - entry) * multiplier

        profit_prob = _bs_probability_beyond_level(
            spot, breakeven, t_years, risk_free_rate, dividend_yield,
            iv, "call" if opt_type == "CALL" else "put"
        ) if iv is not None and t_years is not None else None
        rv = safe_float(exp_data.get("Realized_Volatility_Annual"))
        if rv is None:
            rv = safe_float(row.get("Realized_Volatility_Annual"))
        iv_rv_ratio = safe_div(iv, rv) if iv is not None and rv is not None and rv > 0 else None
        bid = safe_float(row.get("Bid"))
        ask = safe_float(row.get("Ask"))
        spread_pct = safe_float(row.get("Spread_Pct"))
        liq_score = _liquidity_score_from_spread(spread_pct) if bid is not None and ask is not None and ask > 0 and ask >= bid else None
        iv_score = _iv_relative_value_score(iv_rv_ratio)
        move_score = _move_efficiency_score(required_move_pct, move_pct)
        prob_score = profit_prob * 100.0 if profit_prob is not None else None
        score, n_components = _weighted_value_score({
            "liquidity": liq_score,
            "iv_relative_value": iv_score,
            "move_efficiency": move_score,
            "probability": prob_score,
        })

        cost = entry * multiplier
        max_loss = cost
        scenario_prices = _make_scenario_prices(spot, move_abs)
        scenario_pnl = {}
        for scen, st in scenario_prices.items():
            per_share = _profit_at_expiry(opt_type, st, strike, entry)
            scenario_pnl[scen] = per_share * multiplier if per_share is not None else None

        concerns = []
        if liq_score is not None and liq_score < 40:
            concerns.append("bid/ask กว้าง ต้นทุนเข้าออกสูง")
        if entry_src != "Ask":
            concerns.append("ราคาเข้าใช้ค่ากลาง/ราคาล่าสุดแทน Ask อาจไม่ใช่ราคาซื้อจริง")
        if iv_rv_ratio is not None and iv_rv_ratio > 1.20:
            concerns.append("IV สูงกว่า realized volatility ย้อนหลังมาก")
        if move_pct is not None and move_pct > 0 and required_move_pct is not None and required_move_pct > 1.50 * move_pct:
            concerns.append("ต้องเคลื่อนที่มากกว่า straddle move proxy อย่างชัดเจน")
        if profit_prob is not None and profit_prob < 0.35:
            concerns.append("ความน่าจะเป็นปิดกำไรจากโมเดลค่อนข้างต่ำ")
        if profit_prob is None or iv_rv_ratio is None or move_pct is None:
            concerns.append("ข้อมูลบางส่วนไม่พอประเมิน")
        if not concerns:
            concerns.append("ผ่านเกณฑ์เชิงสัมพัทธ์ส่วนใหญ่ แต่ยังไม่ใช่สัญญาณซื้ออัตโนมัติ")

        out = {
            "Ticker": row.get("Ticker"), "Strategy": "LONG_CALL" if opt_type == "CALL" else "LONG_PUT",
            "Expiration": row.get("Expiration"), "DTE": dte, "Spot": spot, "Strike": strike,
            "Option_Type": opt_type, "Contract_Symbol": row.get("Contract_Symbol"),
            "Volume": safe_float(row.get("Volume")), "Open_Interest": safe_float(row.get("Open_Interest")),
            "Bid": bid, "Ask": ask, "Mid": safe_float(row.get("Mid")),
            "Entry_Premium": entry, "Entry_Quote_Source": entry_src,
            "Entry_Contract_Cost_$": cost, "Breakeven": breakeven,
            "Required_Move_%": (required_move_pct * 100.0) if required_move_pct is not None else None, "ATM_Straddle_Move_Proxy_$": move_abs,
            "ATM_Straddle_Move_Proxy_%": (move_pct * 100.0) if move_pct is not None else None,
            "Required_Move_vs_Move_Proxy": safe_div(required_move_pct, move_pct) if move_pct and move_pct > 0 else None,
            "IV_Used": iv, "Realized_Volatility_Annual": rv, "IV_to_Realized_Ratio": iv_rv_ratio,
            "Delta": safe_float(row.get("Delta")), "Gamma": safe_float(row.get("Gamma")),
            "Theta_Daily": safe_float(row.get("Theta_Daily")), "Vega_1pct": safe_float(row.get("Vega_1pct")),
            "Prob_ITM_Model": safe_float(row.get("Prob_ITM")),
            "Model_Profit_Probability_RiskNeutral": profit_prob,
            "Max_Loss_$": max_loss, "Max_Gain_$": max_gain, "Spread_Pct": spread_pct,
            "Liquidity_Score": liq_score, "IV_RV_Score": iv_score, "Move_Efficiency_Score": move_score,
            "Probability_Score": prob_score, "Value_Score_0_100": score,
            "Value_Rating": _value_label(score, n_components), "Value_Components_Available": n_components,
            "Value_Data_Confidence_%": n_components / 4.0 * 100.0,
            "Value_Concerns": " | ".join(concerns), "Scenario_Move_Basis": move_basis,
        }
        scen_key = {
            "Down2x": ("Scenario_Down2x_Underlying", "PnL_Down2xMove_$", "Return_Down2xMove_%"),
            "Down1x": ("Scenario_Down1x_Underlying", "PnL_Down1xMove_$", "Return_Down1xMove_%"),
            "Spot": ("Scenario_Spot_Underlying", "PnL_at_Spot_$", "Return_at_Spot_%"),
            "Up1x": ("Scenario_Up1x_Underlying", "PnL_Up1xMove_$", "Return_Up1xMove_%"),
            "Up2x": ("Scenario_Up2x_Underlying", "PnL_Up2xMove_$", "Return_Up2xMove_%"),
        }
        for scen, names in scen_key.items():
            out[names[0]] = scenario_prices.get(scen)
            out[names[1]] = scenario_pnl.get(scen)
            out[names[2]] = (safe_div(scenario_pnl.get(scen), cost) * 100.0) if safe_div(scenario_pnl.get(scen), cost) is not None else None
        output.append(out)

    if not output:
        return pd.DataFrame(columns=columns)
    result = pd.DataFrame(output)
    result = result.sort_values(
        ["Value_Score_0_100", "Value_Data_Confidence_%", "Liquidity_Score", "DTE"],
        ascending=[False, False, False, True], na_position="last"
    ).reset_index(drop=True)
    result.insert(0, "Value_Rank", np.arange(1, len(result) + 1))
    # Keep output schema consistent without using raw-chain columns in ranking order.
    for col in columns:
        if col not in result.columns:
            result[col] = np.nan
    return result[["Value_Rank"] + columns]


def build_debit_spread_analysis(chain_df, expiry_df, risk_free_rate, dividend_yield):
    """Evaluate defined-risk call/put debit verticals using executable-side quotes where possible."""
    columns = [
        "Ticker", "Strategy", "Expiration", "DTE", "Spot", "Long_Strike", "Short_Strike",
        "Long_Contract_Symbol", "Short_Contract_Symbol", "Long_Leg_Entry", "Long_Entry_Source",
        "Short_Leg_Credit", "Short_Entry_Source", "Net_Debit_Per_Share", "Net_Debit_Per_Contract_$",
        "Spread_Width_$", "Breakeven", "Required_Move_%", "ATM_Straddle_Move_Proxy_$",
        "ATM_Straddle_Move_Proxy_%", "Required_Move_vs_Move_Proxy", "IV_Weighted", "Realized_Volatility_Annual",
        "IV_to_Realized_Ratio", "Model_Profit_Probability_RiskNeutral", "Max_Loss_$", "Max_Profit_$",
        "Max_Return_on_Risk_%", "Reward_Risk_Ratio", "Avg_Leg_Spread_Pct", "Liquidity_Score",
        "IV_RV_Score", "Move_Efficiency_Score", "Probability_Score", "Reward_Risk_Score",
        "Value_Score_0_100", "Value_Rating", "Value_Components_Available", "Value_Data_Confidence_%", "Value_Concerns",
        "Scenario_Move_Basis", "Scenario_Down2x_Underlying", "PnL_Down2xMove_$", "Return_Down2xMove_%",
        "Scenario_Down1x_Underlying", "PnL_Down1xMove_$", "Return_Down1xMove_%",
        "Scenario_Spot_Underlying", "PnL_at_Spot_$", "Return_at_Spot_%",
        "Scenario_Up1x_Underlying", "PnL_Up1xMove_$", "Return_Up1xMove_%",
        "Scenario_Up2x_Underlying", "PnL_Up2xMove_$", "Return_Up2xMove_%",
    ]
    if chain_df is None or chain_df.empty:
        return pd.DataFrame(columns=columns)

    expiry_lookup = {}
    if expiry_df is not None and not expiry_df.empty:
        for _, erow in expiry_df.iterrows():
            expiry_lookup[str(erow.get("Expiration"))] = erow.to_dict()

    records = []
    multiplier = float(OPTIONS_CONTRACT_MULTIPLIER)
    # Use matching expiration and verticals of reasonable width relative to the market's priced move.
    for (expiry, opt_type), group in chain_df.groupby(["Expiration", "Option_Type"]):
        opt_type = str(opt_type).upper()
        if opt_type not in ("CALL", "PUT"):
            continue
        group = group.copy().sort_values("Strike").drop_duplicates(subset=["Strike"], keep="first")
        if len(group) < 2:
            continue
        exp_info = expiry_lookup.get(str(expiry), {})
        move_abs = safe_float(exp_info.get("Expected_Move_$"))
        move_basis = "ATM straddle premium proxy"
        first_row = group.iloc[0]
        spot = safe_float(first_row.get("Spot"))
        if spot is None or spot <= 0:
            continue
        dte = safe_float(first_row.get("DTE"))
        t_years = safe_float(first_row.get("T_Years"))
        if t_years is None and dte is not None:
            t_years = max(dte / 365.25, 0.25 / 365.25)
        if move_abs is None or move_abs <= 0:
            atm_iv = safe_float(exp_info.get("ATM_IV"))
            move_abs = spot * atm_iv * math.sqrt(t_years) if atm_iv and t_years else None
            move_basis = "IV x sqrt(T) fallback (approx. 1-sigma)"
        move_pct = safe_div(move_abs, spot)
        max_width = max((3.0 * move_abs) if move_abs and move_abs > 0 else 0.0, spot * 0.10)
        rows = [r for _, r in group.iterrows()]
        for i, first in enumerate(rows):
            for second in rows[i + 1:]:
                k1 = safe_float(first.get("Strike"))
                k2 = safe_float(second.get("Strike"))
                if k1 is None or k2 is None or k2 <= k1:
                    continue
                width = k2 - k1
                if width > max_width:
                    continue

                if opt_type == "CALL":
                    long_row, short_row = first, second
                    long_k, short_k = k1, k2
                    strategy = "CALL_DEBIT_SPREAD"
                    breakeven_calc = lambda debit: long_k + debit
                else:
                    # Long the higher-strike put and short the lower-strike put.
                    long_row, short_row = second, first
                    long_k, short_k = k2, k1
                    strategy = "PUT_DEBIT_SPREAD"
                    breakeven_calc = lambda debit: long_k - debit

                long_entry, long_src = _option_entry_price(long_row, "buy")
                short_credit, short_src = _option_entry_price(short_row, "sell")
                if long_entry is None or short_credit is None:
                    continue
                debit = long_entry - short_credit
                if debit <= 0 or debit >= width:
                    continue

                breakeven = breakeven_calc(debit)
                required_move_pct = (
                    max(0.0, safe_div(breakeven, spot) - 1.0)
                    if opt_type == "CALL" and safe_div(breakeven, spot) is not None
                    else max(0.0, 1.0 - safe_div(breakeven, spot))
                    if opt_type == "PUT" and safe_div(breakeven, spot) is not None
                    else None
                )
                iv_long = safe_float(long_row.get("IV_Used"))
                iv_short = safe_float(short_row.get("IV_Used"))
                iv_values = [x for x in [iv_long, iv_short] if x is not None and x > 0]
                iv_avg = float(np.mean(iv_values)) if iv_values else None
                rv = safe_float(exp_info.get("Realized_Volatility_Annual"))
                if rv is None:
                    rv = safe_float(long_row.get("Realized_Volatility_Annual"))
                iv_rv_ratio = safe_div(iv_avg, rv) if iv_avg is not None and rv is not None and rv > 0 else None
                p_profit = _bs_probability_beyond_level(
                    spot, breakeven, t_years, risk_free_rate, dividend_yield,
                    iv_avg, "call" if opt_type == "CALL" else "put"
                ) if iv_avg is not None and t_years is not None else None

                def leg_spread_score(r):
                    b, a = safe_float(r.get("Bid")), safe_float(r.get("Ask"))
                    sp = safe_float(r.get("Spread_Pct"))
                    if b is None or a is None or a <= 0 or a < b:
                        return None
                    return _liquidity_score_from_spread(sp)

                lscore = leg_spread_score(long_row)
                sscore = leg_spread_score(short_row)
                leg_scores = [x for x in [lscore, sscore] if x is not None]
                liq_score = float(np.mean(leg_scores)) if leg_scores else None
                iv_score = _iv_relative_value_score(iv_rv_ratio)
                move_score = _move_efficiency_score(required_move_pct, move_pct)
                prob_score = p_profit * 100.0 if p_profit is not None else None
                max_loss = debit * multiplier
                max_profit = (width - debit) * multiplier
                rr_ratio = safe_div(max_profit, max_loss)
                rr_score = min(100.0, rr_ratio * 50.0) if rr_ratio is not None else None
                components = {
                    "liquidity": liq_score,
                    "iv_relative_value": iv_score,
                    "move_efficiency": move_score,
                    "probability": prob_score,
                }
                value_score, n_components = _weighted_value_score(components)
                # Add a modest defined-risk reward/risk adjustment after the common value score.
                if value_score is not None and rr_score is not None:
                    value_score = 0.90 * value_score + 0.10 * rr_score
                if rr_score is not None:
                    n_components += 1

                scenario_prices = _make_scenario_prices(spot, move_abs)
                scenario_pnl = {}
                for scen, st in scenario_prices.items():
                    if opt_type == "CALL":
                        payoff = max(st - long_k, 0.0) - max(st - short_k, 0.0)
                    else:
                        payoff = max(long_k - st, 0.0) - max(short_k - st, 0.0)
                    scenario_pnl[scen] = (payoff - debit) * multiplier

                concerns = []
                if liq_score is not None and liq_score < 40:
                    concerns.append("สเปรดของขาใดขาหนึ่งกว้าง")
                if long_src != "Ask" or short_src != "Bid":
                    concerns.append("อย่างน้อยหนึ่งขาใช้ Mid/ราคาล่าสุดแทน Ask/Bid ทำให้ต้นทุนจริงอาจสูงกว่า")
                if iv_rv_ratio is not None and iv_rv_ratio > 1.20:
                    concerns.append("IV สูงเมื่อเทียบกับ realized volatility ย้อนหลัง")
                if move_pct and required_move_pct is not None and required_move_pct > 1.5 * move_pct:
                    concerns.append("ต้องเคลื่อนที่มากกว่า straddle move proxy อย่างชัดเจน")
                if p_profit is not None and p_profit < 0.35:
                    concerns.append("ความน่าจะเป็นปิดกำไรจากโมเดลค่อนข้างต่ำ")
                if not concerns:
                    concerns.append("ความเสี่ยงจำกัดตาม net debit; ตรวจ bid/ask และ thesis ก่อนเทรด")

                out = {
                    "Ticker": long_row.get("Ticker"), "Strategy": strategy, "Expiration": expiry,
                    "DTE": dte, "Spot": spot, "Long_Strike": long_k, "Short_Strike": short_k,
                    "Long_Contract_Symbol": long_row.get("Contract_Symbol"),
                    "Short_Contract_Symbol": short_row.get("Contract_Symbol"),
                    "Long_Leg_Entry": long_entry, "Long_Entry_Source": long_src,
                    "Short_Leg_Credit": short_credit, "Short_Entry_Source": short_src,
                    "Net_Debit_Per_Share": debit, "Net_Debit_Per_Contract_$": max_loss,
                    "Spread_Width_$": width, "Breakeven": breakeven,
                    "Required_Move_%": (required_move_pct * 100.0) if required_move_pct is not None else None, "ATM_Straddle_Move_Proxy_$": move_abs,
                    "ATM_Straddle_Move_Proxy_%": (move_pct * 100.0) if move_pct is not None else None,
                    "Required_Move_vs_Move_Proxy": safe_div(required_move_pct, move_pct) if move_pct and move_pct > 0 else None,
                    "IV_Weighted": iv_avg, "Realized_Volatility_Annual": rv,
                    "IV_to_Realized_Ratio": iv_rv_ratio,
                    "Model_Profit_Probability_RiskNeutral": p_profit,
                    "Max_Loss_$": max_loss, "Max_Profit_$": max_profit,
                    "Max_Return_on_Risk_%": (safe_div(max_profit, max_loss) * 100.0) if safe_div(max_profit, max_loss) is not None else None, "Reward_Risk_Ratio": rr_ratio,
                    "Avg_Leg_Spread_Pct": float(np.mean([safe_float(x.get("Spread_Pct")) for x in [long_row, short_row]
                                                         if safe_float(x.get("Spread_Pct")) is not None]))
                                                if any(safe_float(x.get("Spread_Pct")) is not None for x in [long_row, short_row]) else None,
                    "Liquidity_Score": liq_score, "IV_RV_Score": iv_score,
                    "Move_Efficiency_Score": move_score, "Probability_Score": prob_score,
                    "Reward_Risk_Score": rr_score, "Value_Score_0_100": value_score,
                    "Value_Rating": _value_label(value_score, n_components),
                    "Value_Components_Available": n_components,
                    "Value_Data_Confidence_%": min(100.0, n_components / 5.0 * 100.0),
                    "Value_Concerns": " | ".join(concerns), "Scenario_Move_Basis": move_basis,
                }
                scenario_cols = {
                    "Down2x": ("Scenario_Down2x_Underlying", "PnL_Down2xMove_$", "Return_Down2xMove_%"),
                    "Down1x": ("Scenario_Down1x_Underlying", "PnL_Down1xMove_$", "Return_Down1xMove_%"),
                    "Spot": ("Scenario_Spot_Underlying", "PnL_at_Spot_$", "Return_at_Spot_%"),
                    "Up1x": ("Scenario_Up1x_Underlying", "PnL_Up1xMove_$", "Return_Up1xMove_%"),
                    "Up2x": ("Scenario_Up2x_Underlying", "PnL_Up2xMove_$", "Return_Up2xMove_%"),
                }
                for scen, names in scenario_cols.items():
                    out[names[0]] = scenario_prices.get(scen)
                    out[names[1]] = scenario_pnl.get(scen)
                    out[names[2]] = (safe_div(scenario_pnl.get(scen), max_loss) * 100.0) if safe_div(scenario_pnl.get(scen), max_loss) is not None else None
                records.append(out)

    if not records:
        return pd.DataFrame(columns=columns)
    result = pd.DataFrame(records).sort_values(
        ["Value_Score_0_100", "Value_Data_Confidence_%", "Reward_Risk_Ratio"],
        ascending=[False, False, False], na_position="last"
    ).reset_index(drop=True)
    result.insert(0, "Spread_Rank", np.arange(1, len(result) + 1))
    for col in columns:
        if col not in result.columns:
            result[col] = np.nan
    return result[["Spread_Rank"] + columns]



def build_call_put_comparison(value_df, spread_df):
    """Create an explicit per-expiry comparison of long calls vs long puts and debit spreads.

    The leader is based on relative-value scores, not a prediction of underlying direction.
    Rows are grouped by ticker/expiration/DTE so calls and puts are compared on a common expiry.
    """
    rows = []
    value_df = value_df.copy() if value_df is not None else pd.DataFrame()
    spread_df = spread_df.copy() if spread_df is not None else pd.DataFrame()
    if value_df.empty and spread_df.empty:
        return pd.DataFrame()

    keys = set()
    for df in (value_df, spread_df):
        if not df.empty and {"Ticker", "Expiration", "DTE"}.issubset(df.columns):
            for _, r in df[["Ticker", "Expiration", "DTE"]].drop_duplicates().iterrows():
                keys.add((str(r["Ticker"]), str(r["Expiration"]), safe_float(r["DTE"])))

    def _subset(df, ticker, expiry, dte):
        if df.empty:
            return df
        mask = (df.get("Ticker", pd.Series(index=df.index, dtype=object)).astype(str) == ticker)
        mask &= (df.get("Expiration", pd.Series(index=df.index, dtype=object)).astype(str) == expiry)
        dte_series = pd.to_numeric(df.get("DTE", pd.Series(index=df.index, dtype=float)), errors="coerce")
        if dte is not None:
            mask &= (dte_series - dte).abs() < 1e-9
        return df.loc[mask].copy()

    def _best(df):
        if df.empty:
            return None
        work = df.copy()
        for col in ["Value_Score_0_100", "Value_Data_Confidence_%", "Liquidity_Score", "Open_Interest", "Volume"]:
            if col in work.columns:
                work[col] = pd.to_numeric(work[col], errors="coerce")
        sort_cols = [c for c in ["Value_Score_0_100", "Value_Data_Confidence_%", "Liquidity_Score", "Open_Interest", "Volume"] if c in work.columns]
        if sort_cols:
            work = work.sort_values(sort_cols, ascending=[False] * len(sort_cols), na_position="last")
        return work.iloc[0].to_dict()

    def _side_stats(prefix, df, is_spread=False):
        best = _best(df)
        if best is None:
            return {f"{prefix}_Contracts_Analyzed": 0}
        score_series = pd.to_numeric(df.get("Value_Score_0_100", pd.Series(dtype=float)), errors="coerce").dropna()
        out = {
            f"{prefix}_Contracts_Analyzed": int(len(df)),
            f"{prefix}_Average_Value_Score": safe_float(score_series.mean()) if not score_series.empty else None,
            f"{prefix}_Median_Value_Score": safe_float(score_series.median()) if not score_series.empty else None,
        }
        if is_spread:
            mapping = {
                "Strategy": "Strategy", "Long_Strike": "Long_Strike", "Short_Strike": "Short_Strike",
                "Net_Debit_Per_Contract_$": "Net_Debit_Per_Contract_$", "Breakeven": "Breakeven",
                "Max_Loss_$": "Max_Loss_$", "Max_Profit_$": "Max_Profit_$",
                "Max_Return_on_Risk_%": "Max_Return_on_Risk_%", "Reward_Risk_Ratio": "Reward_Risk_Ratio",
                "Model_Profit_Probability_RiskNeutral": "Model_Profit_Probability_RiskNeutral",
                "Value_Score_0_100": "Best_Value_Score", "Value_Rating": "Value_Rating",
                "Value_Concerns": "Value_Concerns",
            }
        else:
            mapping = {
                "Contract_Symbol": "Best_Contract", "Strike": "Best_Strike", "Entry_Premium": "Entry_Premium_Per_Share",
                "Entry_Contract_Cost_$": "Entry_Contract_Cost_$", "Breakeven": "Breakeven",
                "Required_Move_%": "Required_Move_%", "IV_to_Realized_Ratio": "IV_to_Realized_Ratio",
                "Model_Profit_Probability_RiskNeutral": "Model_Profit_Probability_RiskNeutral",
                "PnL_Down1xMove_$": "PnL_Down1xMove_$", "PnL_at_Spot_$": "PnL_at_Spot_$",
                "PnL_Up1xMove_$": "PnL_Up1xMove_$", "Value_Score_0_100": "Best_Value_Score",
                "Value_Rating": "Value_Rating", "Spread_Pct": "Bid_Ask_Spread_Pct", "Value_Concerns": "Value_Concerns",
                "Delta": "Delta", "Theta_Daily": "Theta_Daily", "Vega_1pct": "Vega_1pct",
            }
        for src, suffix in mapping.items():
            if src in best:
                out[f"{prefix}_{suffix}"] = best.get(src)
        return out

    for ticker, expiry, dte in sorted(keys, key=lambda x: (x[0], x[2] if x[2] is not None else 1e9, x[1])):
        vgroup = _subset(value_df, ticker, expiry, dte)
        sgroup = _subset(spread_df, ticker, expiry, dte)
        calls = vgroup[vgroup.get("Option_Type", pd.Series(index=vgroup.index, dtype=object)).astype(str).str.upper() == "CALL"] if not vgroup.empty else vgroup
        puts = vgroup[vgroup.get("Option_Type", pd.Series(index=vgroup.index, dtype=object)).astype(str).str.upper() == "PUT"] if not vgroup.empty else vgroup
        call_spreads = sgroup[sgroup.get("Strategy", pd.Series(index=sgroup.index, dtype=object)).astype(str) == "CALL_DEBIT_SPREAD"] if not sgroup.empty else sgroup
        put_spreads = sgroup[sgroup.get("Strategy", pd.Series(index=sgroup.index, dtype=object)).astype(str) == "PUT_DEBIT_SPREAD"] if not sgroup.empty else sgroup

        row = {"Ticker": ticker, "Expiration": expiry, "DTE": dte}
        call_stats = _side_stats("Call", calls)
        put_stats = _side_stats("Put", puts)
        call_spread_stats = _side_stats("Call_Spread", call_spreads, is_spread=True)
        put_spread_stats = _side_stats("Put_Spread", put_spreads, is_spread=True)
        row.update(call_stats)
        row.update(put_stats)
        row.update(call_spread_stats)
        row.update(put_spread_stats)

        cscore = safe_float(call_stats.get("Call_Best_Value_Score"))
        pscore = safe_float(put_stats.get("Put_Best_Value_Score"))
        if cscore is None and pscore is None:
            leader = "ข้อมูลไม่พอเปรียบเทียบ"
        elif cscore is None:
            leader = "Put มีข้อมูล/คะแนนดีกว่า (เปรียบเทียบได้จำกัด)"
        elif pscore is None:
            leader = "Call มีข้อมูล/คะแนนดีกว่า (เปรียบเทียบได้จำกัด)"
        elif abs(cscore - pscore) < 5.0:
            leader = "คะแนนใกล้เคียงกัน"
        elif cscore > pscore:
            leader = "Call ได้เปรียบด้านคะแนนสัมพัทธ์"
        else:
            leader = "Put ได้เปรียบด้านคะแนนสัมพัทธ์"
        row["Call_Minus_Put_Best_Score"] = (cscore - pscore) if cscore is not None and pscore is not None else None
        row["Relative_Value_Comparison"] = leader
        row["Interpretation_Note"] = "เทียบคะแนนความคุ้มค่าเชิงสัมพัทธ์ของสัญญาที่เลือก ไม่ใช่การทำนายว่าหุ้นจะขึ้นหรือลง; ตรวจ bid/ask, thesis, IV และเวลาหมดอายุร่วมด้วย"
        rows.append(row)

    result = pd.DataFrame(rows)
    sort_cols = [c for c in ["Ticker", "DTE", "Expiration"] if c in result.columns]
    if sort_cols:
        result = result.sort_values(sort_cols, na_position="last").reset_index(drop=True)
    return result


def analyze_options(stock, ticker, spot, rate, dividend_yield, realized_vol):
    """
    ดึง options chain หลาย expiry แล้วคำนวณ Greeks/IV/market context;
    value ranking และ defined-risk spread analysis ถูกสร้างแยกหลังรวบรวม chain
    """
    empty = {
        "summary": {},
        "expiry_table": pd.DataFrame(),
        "chain_table": pd.DataFrame(),
        "score": 5.0,
        "signal": "OPTIONS_N/A",
        "confidence": 0.0,
        "warnings": [],
    }

    if not ENABLE_OPTIONS_ANALYSIS:
        empty["warnings"] = ["Options analysis disabled by config"]
        return empty

    try:
        expirations = list(stock.options or [])
    except Exception as exc:
        empty["warnings"] = [f"Cannot read expirations: {type(exc).__name__}: {exc}"]
        return empty

    selected = _select_expirations(expirations)
    if not selected:
        empty["warnings"] = ["No supported option expirations found"]
        return empty

    all_chain_rows = []
    summary_rows = []
    warnings_list = []

    for expiry, dte in selected:
        try:
            chain = stock.option_chain(expiry)
            calls = getattr(chain, "calls", None)
            puts = getattr(chain, "puts", None)

            call_rows = _prepare_option_rows(
                calls, "call", ticker, expiry, spot, rate, dividend_yield, dte,
                max(dte / 365.25, 0.25 / 365.25)
            )
            put_rows = _prepare_option_rows(
                puts, "put", ticker, expiry, spot, rate, dividend_yield, dte,
                max(dte / 365.25, 0.25 / 365.25)
            )

            chain_df = pd.concat([call_rows, put_rows], ignore_index=True)
            if chain_df.empty:
                warnings_list.append(f"{expiry}: empty call/put chain")
                continue

            # Put-call parity diagnostic by strike.
            call_small = call_rows[
                ["Strike", "Mid", "IV_Used"]
            ].rename(columns={
                "Mid": "Call_Mid",
                "IV_Used": "Call_IV"
            }) if not call_rows.empty else pd.DataFrame(columns=["Strike", "Call_Mid", "Call_IV"])

            put_small = put_rows[
                ["Strike", "Mid", "IV_Used"]
            ].rename(columns={
                "Mid": "Put_Mid",
                "IV_Used": "Put_IV"
            }) if not put_rows.empty else pd.DataFrame(columns=["Strike", "Put_Mid", "Put_IV"])

            parity = pd.merge(call_small, put_small, on="Strike", how="outer")
            parity["Parity_Theo_CminusP"] = np.nan
            parity["Parity_Market_CminusP"] = np.nan
            parity["Parity_Gap"] = np.nan

            t_years = max(dte / 365.25, 0.25 / 365.25)
            spot_pv = spot * math.exp(-dividend_yield * t_years)

            for idx, prow in parity.iterrows():
                k = safe_float(prow["Strike"])
                c_mid = safe_float(prow["Call_Mid"])
                p_mid = safe_float(prow["Put_Mid"])
                if k is not None:
                    theo = spot_pv - k * math.exp(-rate * t_years)
                    market_cp = c_mid - p_mid if c_mid is not None and p_mid is not None else None
                    parity.at[idx, "Parity_Theo_CminusP"] = theo
                    if market_cp is not None:
                        parity.at[idx, "Parity_Market_CminusP"] = market_cp
                        parity.at[idx, "Parity_Gap"] = market_cp - theo

            chain_df = chain_df.merge(
                parity[["Strike", "Parity_Theo_CminusP", "Parity_Market_CminusP", "Parity_Gap"]],
                on="Strike",
                how="left",
            )

            summary = _build_expiry_summary(
                chain_df, expiry, dte, spot, realized_vol
            )
            if summary is not None:
                summary_rows.append(summary)
                all_chain_rows.append(chain_df)

        except Exception as exc:
            warnings_list.append(f"{expiry}: {type(exc).__name__}: {exc}")

    if not summary_rows:
        empty["warnings"] = warnings_list or ["No usable option chains"]
        return empty

    expiry_df = pd.DataFrame(summary_rows).sort_values(
        ["DTE", "Expiration"]
    ).reset_index(drop=True)
    chain_df = pd.concat(all_chain_rows, ignore_index=True) if all_chain_rows else pd.DataFrame()

    # Use nearest expiry as the primary options context.
    near = expiry_df.iloc[0].to_dict()
    near_30 = _nearest_summary(expiry_df, 30)

    # Directional context: PCR + 25D skew only.
    checks = []

    pcr_oi = safe_float(near.get("Put_Call_OI"))
    pcr_vol = safe_float(near.get("Put_Call_Volume"))
    skew = safe_float(near.get("25D_Skew_PutMinusCall"))

    if pcr_oi is not None:
        checks.append(pcr_oi < 0.90 or pcr_oi > 1.10)
    if pcr_vol is not None:
        checks.append(pcr_vol < 0.90 or pcr_vol > 1.10)
    if skew is not None:
        checks.append(abs(skew) > 0.03)

    # Custom directional votes: lower PCR / negative skew = bullish;
    # higher PCR / positive skew = bearish.
    votes = []
    if pcr_oi is not None:
        votes.append(1 if pcr_oi < 0.80 else -1 if pcr_oi > 1.20 else 0)
    if pcr_vol is not None:
        votes.append(1 if pcr_vol < 0.80 else -1 if pcr_vol > 1.20 else 0)
    if skew is not None:
        votes.append(1 if skew < -0.05 else -1 if skew > 0.05 else 0)

    directional_sum = sum(votes)
    if directional_sum >= 2:
        signal = "OPTIONS_BULLISH"
    elif directional_sum <= -2:
        signal = "OPTIONS_BEARISH"
    else:
        signal = "OPTIONS_NEUTRAL"

    # Convert votes into a 0-10 context score, not a trading-score guarantee.
    if votes:
        score = 5.0 + (directional_sum / len(votes)) * 5.0
        score = max(0.0, min(10.0, score))
    else:
        score = 5.0

    required = {
        "Near_ATM_IV": near.get("ATM_IV"),
        "Near_PCR_OI": near.get("Put_Call_OI"),
        "Near_PCR_Vol": near.get("Put_Call_Volume"),
        "Near_25D_Skew": near.get("25D_Skew_PutMinusCall"),
        "Near_Expected_Move": near.get("Expected_Move_%"),
        "Near_Max_Pain": near.get("Max_Pain_Strike"),
    }
    available = sum(v is not None for v in required.values())
    confidence = available / max(len(required), 1) * 100.0
    confidence -= min(30.0, len(warnings_list) * 3.0)
    confidence = max(0.0, min(100.0, confidence))

    primary = {
        "Options_Signal": signal,
        "Options_Score": score,
        "Options_Data_Confidence": confidence,
        "Options_Near_Expiration": near.get("Expiration"),
        "Options_Near_DTE": near.get("DTE"),
        "Options_Near_ATM_IV": near.get("ATM_IV"),
        "Options_Near_25D_Skew": near.get("25D_Skew_PutMinusCall"),
        "Options_Near_PCR_OI": near.get("Put_Call_OI"),
        "Options_Near_PCR_Volume": near.get("Put_Call_Volume"),
        "Options_Near_Expected_Move_Pct": near.get("Expected_Move_%"),
        "Options_Near_Expected_Move_$": near.get("Expected_Move_$"),
        "Options_Near_Lower_Breakeven": near.get("Lower_Breakeven"),
        "Options_Near_Upper_Breakeven": near.get("Upper_Breakeven"),
        "Options_Near_Max_Pain": near.get("Max_Pain_Strike"),
        "Options_Near_Max_Pain_Distance_Pct": near.get("Max_Pain_Distance_%"),
        "Options_Near_IV_RV_Spread": near.get("IV_minus_Realized_Vol"),
        "Options_Near_IV_RV_Ratio": near.get("IV_to_Realized_Ratio"),
        "Options_Near_Long_Gamma_Exposure_1pct": near.get("Long_Gamma_Exposure_1pct"),
        "Options_Near_Theta_Decay_1D_OI": near.get("Theta_Decay_1D_OI"),
        "Options_Near_Vega_Exposure_1pct_OI": near.get("Vega_Exposure_1pct_OI"),
        "Options_Near_Contracts": near.get("Contracts"),
        "Options_30D_Expiration": near_30.get("Expiration") if near_30 else None,
        "Options_30D_DTE": near_30.get("DTE") if near_30 else None,
        "Options_30D_ATM_IV": near_30.get("ATM_IV") if near_30 else None,
        "Options_30D_PCR_OI": near_30.get("Put_Call_OI") if near_30 else None,
        "Options_30D_25D_Skew": near_30.get("25D_Skew_PutMinusCall") if near_30 else None,
        "Options_30D_Expected_Move_Pct": near_30.get("Expected_Move_%") if near_30 else None,
        "Options_30D_Max_Pain": near_30.get("Max_Pain_Strike") if near_30 else None,
    }

    return {
        "summary": primary,
        "expiry_table": expiry_df,
        "chain_table": chain_df,
        "score": score,
        "signal": signal,
        "confidence": confidence,
        "warnings": warnings_list,
    }




if "--self-test" in sys.argv or os.environ.get("FUNDAMENTAL_ENGINE_SELF_TEST") == "1":
    raise SystemExit(0 if run_automated_tests() else 1)

# =========================================================
# INITIALIZE
# =========================================================

try:
    if hasattr(yf, "config") and hasattr(yf.config, "network"):
        yf.config.network.retries = 2
except Exception:
    pass

print("=" * 100)
print("FUNDAMENTAL STOCK ANALYSIS ENGINE v7.4 — RELIABLE DATA + DCF + PEERS + VALIDATION")
print("Technical Analysis: NOT USED AS MAIN SCORE")
print("Options: CALL and PUT analyzed separately + per-expiry comparison")
print(f"yfinance: {getattr(yf, '__version__', 'unknown')}")
print("=" * 100)

print("\nกำลังดึง Market Inputs ปัจจุบัน...")
risk_free_rate, market_return, rf_source, market_source = dynamic_market_inputs()
print(f"Risk-free: {risk_free_rate * 100:.2f}% ({rf_source})")
print(f"Market return proxy: {market_return * 100:.2f}% ({market_source})")

# Benchmark for beta / market statistics. Reuse SPY 10Y history fetched above.
benchmark_df = _MARKET_HISTORY_CACHE.copy() if not _MARKET_HISTORY_CACHE.empty else pd.DataFrame()
if not benchmark_df.empty and "Close" in benchmark_df.columns:
    try:
        if BETA_PERIOD.endswith("y"):
            beta_years = max(1, int(BETA_PERIOD[:-1]))
            benchmark_df = benchmark_df.tail(252 * beta_years + 30).copy()
    except Exception:
        pass
else:
    try:
        benchmark_df = safe_history(
            yf.Ticker(MARKET_TICKER), period=BETA_PERIOD, interval="1d",
            auto_adjust=True, repair=True,
        )
        benchmark_df = strip_tz(benchmark_df)
    except Exception:
        benchmark_df = pd.DataFrame()

results = []
historical_tables = []
insider_tables = []
institutional_tables = []
options_summary_tables = []
options_expiry_tables = []
options_chain_tables = []
options_value_tables = []
options_spread_tables = []
options_call_put_comparison_tables = []
options_warning_tables = []
run_issues = []
price_histories = {}


# =========================================================
# MAIN LOOP
# =========================================================

for raw_ticker in TICKERS:
    ticker = str(raw_ticker).strip().upper()
    if not ticker:
        print("ข้ามรายการ Ticker ว่าง")
        continue

    print("\n" + "=" * 100)
    print(f"กำลังวิเคราะห์ {ticker}")
    print("=" * 100)
    if results or run_issues:
        delay = random.uniform(SLEEP_MIN, SLEEP_MAX)
        if delay > 0:
            time.sleep(delay)

    try:
        stock = yf.Ticker(ticker)

        # -----------------------------
        # DATA LOAD
        # -----------------------------
        info_errors = []
        if ticker in _YF_INFO_CACHE:
            info = dict(_YF_INFO_CACHE[ticker])
        else:
            try:
                info_getter = stock.get_info if hasattr(stock, "get_info") else lambda: stock.info
                info = _retry_call(info_getter, attempts=DATA_RETRY_ATTEMPTS, label=f"company info {ticker}") or {}
            except Exception as info_exc:
                info_errors.append(f"get_info: {type(info_exc).__name__}: {info_exc}")
                try:
                    info = _retry_call(lambda: stock.info, attempts=DATA_RETRY_ATTEMPTS, label=f"company info fallback {ticker}") or {}
                except Exception as fallback_exc:
                    info = {}
                    info_errors.append(f"info fallback: {type(fallback_exc).__name__}: {fallback_exc}")
            info = dict(info)
            if info:
                _YF_INFO_CACHE[ticker] = info

        if info_errors:
            run_issues.append({
                "Ticker": ticker,
                "Stage": "COMPANY_INFO",
                "Issue": "; ".join(info_errors),
            })
            print(f"[{ticker}] ดึงข้อมูลบริษัทบางส่วนไม่ได้: " + "; ".join(info_errors))

        # Log statement retrieval failures and record the yfinance attribute used for provenance.
        statement_sources = {}
        financials = try_get_df(
            stock, ["ttm_financials", "ttm_income_stmt", "financials"],
            diagnostics=run_issues, ticker=ticker, label="INCOME_STATEMENT_TTM_PREFERRED",
            source_tracker=statement_sources,
        )
        annual_financials = try_get_df(
            stock, ["financials", "income_stmt"], diagnostics=run_issues,
            ticker=ticker, label="ANNUAL_INCOME_STATEMENT", source_tracker=statement_sources,
        )
        balance_sheet = try_get_df(
            stock, ["balance_sheet", "balancesheet"],
            diagnostics=run_issues, ticker=ticker, label="BALANCE_SHEET",
            source_tracker=statement_sources,
        )
        cashflow = try_get_df(
            stock, ["ttm_cashflow", "ttm_cash_flow", "cashflow", "cash_flow"],
            diagnostics=run_issues, ticker=ticker, label="CASH_FLOW_TTM_PREFERRED",
            source_tracker=statement_sources,
        )
        annual_cashflow = try_get_df(
            stock, ["cashflow", "cash_flow"], diagnostics=run_issues,
            ticker=ticker, label="ANNUAL_CASH_FLOW", source_tracker=statement_sources,
        )
        statement_date = latest_statement_date(annual_financials)
        statement_age_days = (
            max(0.0, (pd.Timestamp.now().normalize() - statement_date.normalize()).total_seconds() / 86400.0)
            if statement_date is not None else None
        )

        price_history_error = None
        try:
            price_df = safe_history(
                stock,
                period=PRICE_HISTORY_PERIOD,
                interval="1d",
                auto_adjust=True,
                repair=True,
            )
        except Exception as exc:
            price_df = pd.DataFrame()
            price_history_error = f"{type(exc).__name__}: {exc}"

        if price_df is None or price_df.empty or "Close" not in price_df.columns:
            if price_history_error:
                issue_text = f"Yahoo Finance price request failed: {price_history_error}"
            else:
                issue_text = "Yahoo Finance returned empty/invalid price history"
            issue = {"Ticker": ticker, "Stage": "PRICE_DATA", "Issue": issue_text}
            run_issues.append(issue)
            print(f"[{ticker}] PRICE_DATA ERROR: {issue_text}")
            continue

        price_df = strip_tz(price_df)
        price_histories[ticker] = price_df.copy()
        close = price_df["Close"].dropna()
        current_price, quote_timestamp, quote_source = latest_price(stock, price_df)

        if current_price is None or current_price <= 0:
            issue = {"Ticker": ticker, "Stage": "CURRENT_PRICE", "Issue": "ไม่สามารถหาราคาล่าสุดที่เป็นบวกได้จาก fast_info, intraday และ daily close"}
            run_issues.append(issue)
            print(f"[{ticker}] ไม่สามารถหา Current Price ได้จากทุก fallback")
            continue

        latest_bar_date = pd.Timestamp(close.index[-1])
        # Normalize both quote timestamps and the clock to UTC before calculating data age.
        now_utc_naive = pd.Timestamp.now(tz="UTC").tz_localize(None)
        try:
            if quote_timestamp is None or pd.isna(quote_timestamp):
                raise ValueError("quote timestamp unavailable")
            quote_ts = pd.Timestamp(quote_timestamp)
            if quote_ts.tzinfo is not None:
                quote_ts_naive = quote_ts.tz_convert("UTC").tz_localize(None)
            else:
                # yfinance intraday timestamps may already be UTC-naive after strip_tz().
                quote_ts_naive = quote_ts
            if pd.isna(quote_ts_naive):
                raise ValueError("quote timestamp invalid")
        except Exception:
            quote_ts_naive = latest_bar_date
        data_age_days = max(0.0, (now_utc_naive - quote_ts_naive).total_seconds() / 86400.0)

        # -----------------------------
        # COMPANY
        # -----------------------------
        company_name = info.get("longName") or info.get("shortName") or ticker.upper()
        sector = info.get("sector") or "N/A"
        industry = info.get("industry") or "N/A"
        # -----------------------------
        # MARKET VALUE
        # -----------------------------
        market_cap = safe_float(info.get("marketCap"))
        shares = first_valid(
            info.get("sharesOutstanding"),
            get_f(balance_sheet, ["Ordinary Shares Number"]),
            get_f(annual_financials, ["Basic Average Shares"]),
        )
        if market_cap is None and shares is not None:
            market_cap = current_price * shares

        # -----------------------------
        # REVENUE / PROFIT
        # -----------------------------
        revenue_ttm = get_f(financials, ["Total Revenue", "Operating Revenue"])
        revenue_annual = get_f(annual_financials, ["Total Revenue", "Operating Revenue"])
        revenue_prev = get_f(annual_financials, ["Total Revenue", "Operating Revenue"], prev=True)
        revenue = first_valid(revenue_ttm, revenue_annual)
        revenue_growth = growth_rate(revenue_annual, revenue_prev)
        if revenue_growth is None and (revenue_prev is None or revenue_prev > 0):
            revenue_growth = safe_float(info.get("revenueGrowth"))

        gross_profit = first_valid(
            get_f(financials, ["Gross Profit"]),
            get_f(annual_financials, ["Gross Profit"]),
        )
        gross_profit_prev = get_f(annual_financials, ["Gross Profit"], prev=True)
        if gross_profit is None:
            cost_revenue = first_valid(
                get_f(financials, ["Cost Of Revenue"]),
                get_f(annual_financials, ["Cost Of Revenue"]),
            )
            if revenue is not None and cost_revenue is not None:
                gross_profit = revenue - cost_revenue

        operating_income = first_valid(
            get_f(financials, ["Operating Income", "EBIT"]),
            get_f(annual_financials, ["Operating Income", "EBIT"]),
        )
        if operating_income is None:
            operating_expense = first_valid(
                get_f(financials, ["Operating Expense"]),
                get_f(annual_financials, ["Operating Expense"]),
            )
            if gross_profit is not None and operating_expense is not None:
                operating_income = gross_profit - operating_expense

        annual_net_income = get_f(
            annual_financials, ["Net Income", "Net Income Common Stockholders"]
        )
        annual_net_income_prev = get_f(
            annual_financials,
            ["Net Income", "Net Income Common Stockholders"],
            prev=True,
        )
        net_income = first_valid(
            get_f(financials, ["Net Income", "Net Income Common Stockholders"]),
            annual_net_income,
        )
        # Compare like with like: annual net income vs prior annual net income.
        earnings_growth = growth_rate(annual_net_income, annual_net_income_prev)
        # If the prior annual value is <= 0, don't substitute a potentially mismatched growth rate.
        if earnings_growth is None and (annual_net_income_prev is None or annual_net_income_prev > 0):
            earnings_growth = safe_float(info.get("earningsGrowth"))

        # -----------------------------
        # BALANCE SHEET
        # -----------------------------
        assets = get_f(balance_sheet, ["Total Assets"])
        assets_prev = get_f(balance_sheet, ["Total Assets"], prev=True)
        liabilities = get_f(
            balance_sheet,
            ["Total Liabilities Net Minority Interest", "Total Liabilities"],
        )
        equity = get_f(balance_sheet, ["Stockholders Equity", "Common Stock Equity"])
        if equity is None and assets is not None and liabilities is not None:
            equity = assets - liabilities
        current_assets = get_f(balance_sheet, ["Current Assets"])
        current_liabilities = get_f(balance_sheet, ["Current Liabilities"])
        current_assets_prev = get_f(balance_sheet, ["Current Assets"], prev=True)
        current_liabilities_prev = get_f(balance_sheet, ["Current Liabilities"], prev=True)
        current_ratio = safe_div(current_assets, current_liabilities) if current_liabilities is not None and current_liabilities > 0 else None

        # -----------------------------
        # DEBT / CASH
        # -----------------------------
        long_term_debt = get_f(balance_sheet, ["Long Term Debt", "Long Term Debt And Capital Lease Obligation"])
        current_debt = get_f(balance_sheet, ["Current Debt", "Current Debt And Capital Lease Obligation"])
        total_debt = get_f(balance_sheet, ["Total Debt"])
        if total_debt is None and (long_term_debt is not None or current_debt is not None):
            total_debt = (long_term_debt or 0.0) + (current_debt or 0.0)

        total_debt_prev = get_f(balance_sheet, ["Total Debt"], prev=True)
        if total_debt_prev is None:
            lt_prev = get_f(balance_sheet, ["Long Term Debt", "Long Term Debt And Capital Lease Obligation"], prev=True)
            st_prev = get_f(balance_sheet, ["Current Debt", "Current Debt And Capital Lease Obligation"], prev=True)
            if lt_prev is not None or st_prev is not None:
                total_debt_prev = (lt_prev or 0.0) + (st_prev or 0.0)

        cash = get_f(
            balance_sheet,
            [
                "Cash And Cash Equivalents",
                "Cash Cash Equivalents And Short Term Investments",
                "Cash",
            ],
        )
        net_debt = (
            total_debt - cash
            if total_debt is not None and cash is not None
            else None
        )

        # -----------------------------
        # CASH FLOW
        # -----------------------------
        cfo = first_valid(
            get_f(cashflow, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"]),
            get_f(annual_cashflow, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"]),
        )
        capex = first_valid(
            get_f(cashflow, ["Capital Expenditure"]),
            get_f(annual_cashflow, ["Capital Expenditure"]),
        )
        free_cash_flow = first_valid(
            get_f(cashflow, ["Free Cash Flow"]),
            get_f(annual_cashflow, ["Free Cash Flow"]),
        )
        free_cash_flow_source = "TTM cash flow statement" if get_f(cashflow, ["Free Cash Flow"]) is not None else None
        if free_cash_flow_source is None and get_f(annual_cashflow, ["Free Cash Flow"]) is not None:
            free_cash_flow_source = "Annual cash flow statement"
        if free_cash_flow is None and cfo is not None and capex is not None:
            free_cash_flow = cfo - abs(capex)
            free_cash_flow_source = "Derived: Operating Cash Flow - absolute Capital Expenditure"
        if free_cash_flow_source is None and free_cash_flow is not None:
            free_cash_flow_source = "Yahoo Finance statement (source row not identified)"

        depreciation = first_valid(
            get_f(cashflow, ["Depreciation And Amortization", "Depreciation", "Amortization"]),
            get_f(annual_cashflow, ["Depreciation And Amortization", "Depreciation", "Amortization"]),
        )
        ebitda = first_valid(
            get_f(financials, ["EBITDA"]),
            get_f(annual_financials, ["EBITDA"]),
            (
                operating_income + depreciation
                if operating_income is not None and depreciation is not None
                else None
            ),
        )

        # -----------------------------
        # EPS / BOOK VALUE
        # -----------------------------
        eps = first_valid(
            info.get("trailingEps"),
            safe_div(net_income, shares) if shares is not None and shares > 0 else None,
        )
        annual_eps = first_valid(
            get_f(annual_financials, ["Diluted EPS", "Basic EPS"]),
            safe_div(annual_net_income, shares) if shares is not None and shares > 0 else None,
        )
        forward_eps = safe_float(info.get("forwardEps"))
        bvps = safe_div(equity, shares) if shares is not None and shares > 0 else None

        # -----------------------------
        # PROFITABILITY
        # -----------------------------
        gross_margin = first_valid(info.get("grossMargins"), safe_div(gross_profit, revenue) if revenue is not None and revenue > 0 else None)
        operating_margin = first_valid(info.get("operatingMargins"), safe_div(operating_income, revenue) if revenue is not None and revenue > 0 else None)
        net_margin = first_valid(info.get("profitMargins"), safe_div(net_income, revenue) if revenue is not None and revenue > 0 else None)
        roa = first_valid(info.get("returnOnAssets"), safe_div(net_income, assets) if assets is not None and assets > 0 else None)
        # Negative/zero equity makes ROE misleading; report it as unavailable instead.
        roe = first_valid(info.get("returnOnEquity") if equity is not None and equity > 0 else None,
                          safe_div(net_income, equity) if equity is not None and equity > 0 else None)

        # -----------------------------
        # ROIC / WACC
        # -----------------------------
        invested_capital = None
        if equity is not None and total_debt is not None and cash is not None:
            invested_capital = equity + total_debt - cash
            if invested_capital <= 0:
                invested_capital = None

        nopat = operating_income * (1.0 - TAX_RATE) if operating_income is not None else None
        roic = safe_div(nopat, invested_capital)

        # Dynamic beta
        beta = safe_float(info.get("beta"))
        try:
            benchmark_close = benchmark_df["Close"].dropna() if not benchmark_df.empty else None
            if beta is None:
                beta = calc_beta(close, benchmark_close)
        except Exception:
            pass

        cost_of_equity = None
        if beta is not None:
            cost_of_equity = risk_free_rate + beta * (market_return - risk_free_rate)

        total_capital = (
            market_cap + total_debt
            if market_cap is not None and total_debt is not None
            else None
        )
        debt_weight = safe_div(total_debt, total_capital)
        equity_weight = safe_div(market_cap, total_capital)

        interest_expense = first_valid(
            get_f(financials, ["Interest Expense", "Interest Expense Non Operating"]),
            get_f(annual_financials, ["Interest Expense", "Interest Expense Non Operating"]),
        )
        interest_expense = abs(interest_expense) if interest_expense is not None else None

        avg_debt = None
        if total_debt is not None:
            avg_debt = total_debt if total_debt_prev is None else (total_debt + total_debt_prev) / 2.0

        after_tax_cost_debt = None
        if interest_expense is not None and avg_debt is not None and avg_debt > 0:
            cost_debt = safe_div(interest_expense, avg_debt)
            if cost_debt is not None:
                after_tax_cost_debt = cost_debt * (1.0 - TAX_RATE)

        wacc = None
        if equity_weight is not None and debt_weight is not None and cost_of_equity is not None:
            if after_tax_cost_debt is None:
                after_tax_cost_debt = risk_free_rate * (1.0 - TAX_RATE)
            wacc = equity_weight * cost_of_equity + debt_weight * after_tax_cost_debt

        roic_spread = roic - wacc if roic is not None and wacc is not None else None

        # -----------------------------
        # CREDIT / QUALITY
        # -----------------------------
        cfo_to_net_income = safe_div(cfo, net_income)
        fcf_yield = safe_div(free_cash_flow, market_cap)

        debt_to_equity = safe_div(total_debt, equity) if equity is not None and equity > 0 else None
        debt_to_assets = safe_div(total_debt, assets) if assets is not None and assets > 0 else None
        # EBITDA <= 0 makes Net Debt/EBITDA non-comparable; never let a negative denominator look "low debt".
        net_debt_to_ebitda = safe_div(net_debt, ebitda) if ebitda is not None and ebitda > 0 else None
        interest_coverage = safe_div(operating_income, interest_expense) if interest_expense is not None and interest_expense > 0 else None

        # Altman Z — keep as a reference metric, not a universal truth
        altman_z = None
        altman_status = "N/A"
        retained_earnings = get_f(balance_sheet, ["Retained Earnings"])
        required_altman = [
            current_assets, current_liabilities, assets, retained_earnings,
            operating_income, market_cap, liabilities, revenue
        ]
        if all(v is not None for v in required_altman) and assets > 0 and liabilities > 0:
            working_capital = current_assets - current_liabilities
            altman_z = (
                1.2 * safe_div(working_capital, assets)
                + 1.4 * safe_div(retained_earnings, assets)
                + 3.3 * safe_div(operating_income, assets)
                + 0.6 * safe_div(market_cap, liabilities)
                + 1.0 * safe_div(revenue, assets)
            )
            if altman_z is not None:
                if altman_z > 2.99:
                    altman_status = "SAFE"
                elif altman_z > 1.81:
                    altman_status = "GREY"
                else:
                    altman_status = "DISTRESS"

        # -----------------------------
        # PIOTROSKI F-SCORE
        # -----------------------------
        annual_cfo = get_f(
            annual_cashflow, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"]
        )
        annual_roa = safe_div(annual_net_income, assets) if assets is not None and assets > 0 else None
        annual_roa_prev = safe_div(annual_net_income_prev, assets_prev) if assets_prev is not None and assets_prev > 0 else None
        cr_prev = safe_div(current_assets_prev, current_liabilities_prev) if current_liabilities_prev is not None and current_liabilities_prev > 0 else None
        leverage = safe_div(long_term_debt, assets) if assets is not None and assets > 0 else None
        leverage_prev = safe_div(
            get_f(balance_sheet, ["Long Term Debt", "Long Term Debt And Capital Lease Obligation"], prev=True),
            assets_prev,
        ) if assets_prev is not None and assets_prev > 0 else None
        asset_turnover = safe_div(revenue_annual, assets) if assets is not None and assets > 0 else None
        asset_turnover_prev = safe_div(revenue_prev, assets_prev) if assets_prev is not None and assets_prev > 0 else None
        gross_profit_annual = get_f(annual_financials, ["Gross Profit"])
        if gross_profit_annual is None and revenue_annual is not None:
            annual_cost_of_revenue = get_f(annual_financials, ["Cost Of Revenue"])
            if annual_cost_of_revenue is not None:
                gross_profit_annual = revenue_annual - annual_cost_of_revenue
        gross_margin_annual = safe_div(gross_profit_annual, revenue_annual) if revenue_annual is not None and revenue_annual > 0 else None
        gross_margin_prev = safe_div(gross_profit_prev, revenue_prev) if revenue_prev is not None and revenue_prev > 0 else None
        annual_basic_shares = get_f(annual_financials, ["Basic Average Shares"])
        shares_prev = get_f(annual_financials, ["Basic Average Shares"], prev=True)

        # Unknown criteria stay unknown. We only publish a conventional F-score when all 9 inputs exist.
        criteria = [
            (annual_net_income > 0) if annual_net_income is not None else None,
            (annual_cfo > 0) if annual_cfo is not None else None,
            (annual_roa > annual_roa_prev) if annual_roa is not None and annual_roa_prev is not None else None,
            (annual_cfo > annual_net_income) if annual_cfo is not None and annual_net_income is not None else None,
            (leverage < leverage_prev) if leverage is not None and leverage_prev is not None else None,
            (current_ratio > cr_prev) if current_ratio is not None and cr_prev is not None else None,
            (annual_basic_shares <= shares_prev) if annual_basic_shares is not None and shares_prev is not None else None,
            (gross_margin_annual > gross_margin_prev) if gross_margin_annual is not None and gross_margin_prev is not None else None,
            (asset_turnover > asset_turnover_prev) if asset_turnover is not None and asset_turnover_prev is not None else None,
        ]
        f_score_coverage = sum(item is not None for item in criteria)
        f_score = sum(item is True for item in criteria) if f_score_coverage == 9 else None

        # -----------------------------
        # VALUATION
        # -----------------------------
        enterprise_value = None
        if market_cap is not None and total_debt is not None and cash is not None:
            enterprise_value = market_cap + total_debt - cash

        yahoo_pe = safe_float(info.get("trailingPE"))
        pe = first_valid(yahoo_pe if yahoo_pe is not None and yahoo_pe > 0 else None,
                         safe_div(current_price, eps) if eps is not None and eps > 0 else None)
        forward_pe = safe_div(current_price, forward_eps) if forward_eps is not None and forward_eps > 0 else None
        ps = first_valid(
            info.get("priceToSalesTrailing12Months") if revenue is not None and revenue > 0 else None,
            safe_div(market_cap, revenue) if revenue is not None and revenue > 0 else None,
        )
        pb = first_valid(
            info.get("priceToBook") if equity is not None and equity > 0 else None,
            safe_div(market_cap, equity) if equity is not None and equity > 0 else None,
        )
        yahoo_ev_ebitda = safe_float(info.get("enterpriseToEbitda"))
        ev_ebitda = first_valid(
            yahoo_ev_ebitda if ebitda is not None and ebitda > 0 and yahoo_ev_ebitda is not None and yahoo_ev_ebitda > 0 else None,
            safe_div(enterprise_value, ebitda) if ebitda is not None and ebitda > 0 else None,
        )
        p_fcf = safe_div(market_cap, free_cash_flow) if free_cash_flow is not None and free_cash_flow > 0 else None
        yahoo_peg = safe_float(info.get("pegRatio"))
        peg = yahoo_peg if yahoo_peg is not None and yahoo_peg > 0 else None
        if peg is None and pe is not None and earnings_growth is not None and earnings_growth > 0:
            peg = safe_div(pe, earnings_growth * 100.0)

        dividend_yield = safe_float(info.get("dividendYield"))
        if dividend_yield is not None and dividend_yield > 1:
            dividend_yield /= 100.0
        if dividend_yield is not None and not (0 <= dividend_yield <= 1):
            dividend_yield = None

        # -----------------------------
        # GRAHAM / ANALYST
        # -----------------------------
        graham_number = None
        if eps is not None and eps > 0 and bvps is not None and bvps > 0:
            graham_number = np.sqrt(22.5 * eps * bvps)

        graham_revised = None
        if eps is not None and eps > 0:
            growth_for_graham = earnings_growth * 100.0 if earnings_growth is not None else 0.0
            growth_for_graham = max(0.0, min(growth_for_graham, 15.0))
            graham_revised = eps * (8.5 + 2.0 * growth_for_graham) * 4.4 / max(4.5, risk_free_rate * 100.0)

        target_low = safe_float(info.get("targetLowPrice"))
        target_mean = safe_float(info.get("targetMeanPrice"))
        target_high = safe_float(info.get("targetHighPrice"))
        target_upside = safe_div(
            target_mean - current_price if target_mean is not None else None,
            current_price,
        )
        analyst_count = safe_float(info.get("numberOfAnalystOpinions"))
        recommendation = info.get("recommendationKey") or "N/A"

        # -----------------------------
        # LONG-TERM GROWTH
        # -----------------------------
        revenue_hist = statement_history(annual_financials, ["Total Revenue", "Operating Revenue"], years=10)
        eps_hist = statement_history(annual_financials, ["Diluted EPS", "Basic EPS"], years=10)

        revenue_3y = revenue_hist[3][1] if len(revenue_hist) > 3 else None
        revenue_5y = revenue_hist[5][1] if len(revenue_hist) > 5 else None
        eps_3y = eps_hist[3][1] if len(eps_hist) > 3 else None
        eps_5y = eps_hist[5][1] if len(eps_hist) > 5 else None

        revenue_cagr_3y = cagr(revenue_annual, revenue_3y, 3)
        revenue_cagr_5y = cagr(revenue_annual, revenue_5y, 5)
        eps_cagr_3y = cagr(annual_eps, eps_3y, 3)
        eps_cagr_5y = cagr(annual_eps, eps_5y, 5)

        # -----------------------------
        # v7.2 — DCF FAIR VALUE (FCF-based; missing/non-positive FCF stays unavailable)
        # -----------------------------
        profile = industry_aware_profile(sector, industry)
        growth_for_dcf = first_valid(revenue_cagr_3y, revenue_growth, DCF_DEFAULT_FCF_GROWTH)
        if growth_for_dcf is None:
            growth_for_dcf = DCF_DEFAULT_FCF_GROWTH
        growth_for_dcf = max(DCF_MIN_BASE_GROWTH, min(DCF_MAX_BASE_GROWTH, growth_for_dcf))
        dcf = calculate_dcf_scenarios(
            current_fcf=free_cash_flow, debt=total_debt, cash=cash,
            shares=shares, wacc=wacc, base_growth=growth_for_dcf,
            risk_free_rate=risk_free_rate, years=DCF_FORECAST_YEARS,
        )
        dcf_base_upside = valuation_upside(dcf.get("DCF_Base_Fair_Value"), current_price)
        dcf_bear_upside = valuation_upside(dcf.get("DCF_Bear_Fair_Value"), current_price)
        dcf_bull_upside = valuation_upside(dcf.get("DCF_Bull_Fair_Value"), current_price)
        dcf_margin_of_safety = margin_of_safety(dcf.get("DCF_Base_Fair_Value"), current_price)
        dcf["DCF_Base_Upside"] = dcf_base_upside
        dcf["DCF_Bear_Upside"] = dcf_bear_upside
        dcf["DCF_Bull_Upside"] = dcf_bull_upside
        dcf["DCF_Base_Margin_of_Safety"] = dcf_margin_of_safety
        dcf["DCF_Growth_Assumption_Source"] = "3Y revenue CAGR if available; otherwise revenue growth; otherwise 5% default; clipped to configured range"


        # -----------------------------
        # RISK / MARKET STATS
        # -----------------------------
        daily_returns = close.pct_change().dropna()
        volatility_annual = safe_float(daily_returns.std() * np.sqrt(252)) if not daily_returns.empty else None
        mdd = max_drawdown(close)
        beta_source = "Yahoo beta" if safe_float(info.get("beta")) is not None else "Calculated 5Y"

        # -----------------------------
        # OPTIONS ANALYSIS
        # -----------------------------
        # ใช้ dividend yield จาก Yahoo ถ้ามี; ไม่ให้ option module เปลี่ยน Fundamental Score เดิม
        options_dividend_yield = safe_float(info.get("dividendYield"))
        if options_dividend_yield is None:
            options_dividend_yield = 0.0
        elif options_dividend_yield > 1:
            options_dividend_yield /= 100.0

        try:
            options_result = analyze_options(
                stock=stock,
                ticker=ticker,
                spot=current_price,
                rate=risk_free_rate,
                dividend_yield=max(0.0, options_dividend_yield),
                realized_vol=volatility_annual,
            )
            options_primary = options_result.get("summary", {}) or {}
            if options_result.get("warnings"):
                for warning in options_result["warnings"]:
                    options_warning_tables.append(pd.DataFrame([{
                        "Ticker": ticker.upper(), "Warning": str(warning)
                    }]))
            options_value_df = build_option_value_analysis(
                options_result["chain_table"], options_result["expiry_table"],
                risk_free_rate, max(0.0, options_dividend_yield)
            )
            options_spread_df = build_debit_spread_analysis(
                options_result["chain_table"], options_result["expiry_table"],
                risk_free_rate, max(0.0, options_dividend_yield)
            )
            options_call_put_comparison_df = build_call_put_comparison(
                options_value_df, options_spread_df
            )
            if not options_call_put_comparison_df.empty:
                options_call_put_comparison_tables.append(options_call_put_comparison_df.copy())
        except Exception as options_exc:
            # Options are supplementary; a failure here must not discard successful fundamentals.
            warning = f"Options analysis failed: {type(options_exc).__name__}: {options_exc}"
            options_result = {
                "summary": {},
                "expiry_table": pd.DataFrame(),
                "chain_table": pd.DataFrame(),
                "warnings": [warning],
            }
            options_primary = {}
            options_value_df = pd.DataFrame()
            options_spread_df = pd.DataFrame()
            options_call_put_comparison_df = pd.DataFrame()
            options_warning_tables.append(pd.DataFrame([{
                "Ticker": ticker.upper(), "Warning": warning
            }]))
            print(f"\n{warning}; จะเก็บผล Fundamental ต่อไป")

        if options_primary:
            print()
            print("[ OPTIONS — NEAREST EXPIRY ]")
            print(f"Expiration:                {options_primary.get('Options_Near_Expiration', 'N/A')}")
            print(f"DTE:                       {options_primary.get('Options_Near_DTE', 'N/A')}")
            print(f"ATM IV:                    {fmt(options_primary.get('Options_Near_ATM_IV'), 100, True)}")
            print(f"25D Put-Call Skew:         {fmt(options_primary.get('Options_Near_25D_Skew'), 100, True)}")
            print(f"Put/Call OI:               {fmt_ratio(options_primary.get('Options_Near_PCR_OI'))}")
            print(f"Put/Call Volume:           {fmt_ratio(options_primary.get('Options_Near_PCR_Volume'))}")
            print(f"Expected Move:             {fmt(options_primary.get('Options_Near_Expected_Move_Pct'), 100, True)}")
            print(f"Expected Move ($):         {fmt_money(options_primary.get('Options_Near_Expected_Move_$'))}")
            print(f"Breakeven Range:           {fmt_money(options_primary.get('Options_Near_Lower_Breakeven'))} to {fmt_money(options_primary.get('Options_Near_Upper_Breakeven'))}")
            print(f"Max Pain:                  {fmt_money(options_primary.get('Options_Near_Max_Pain'))}")
            print(f"Max Pain Distance:         {fmt(options_primary.get('Options_Near_Max_Pain_Distance_Pct'), 100, True)}")
            print(f"IV - Realized Vol:         {fmt(options_primary.get('Options_Near_IV_RV_Spread'), 100, True)}")
            print(f"IV / Realized Vol:         {fmt_ratio(options_primary.get('Options_Near_IV_RV_Ratio'))}")
            print(f"Options Score:             {safe_float(options_primary.get('Options_Score')):.2f}/10")
            print(f"Options Signal:            {options_primary.get('Options_Signal')}")
            print(f"Options Data Confidence:   {safe_float(options_primary.get('Options_Data_Confidence')):.1f}%")

            # แสดง contracts ที่ activity สูงสุดของ expiry ใกล้สุด
            if not options_result["chain_table"].empty:
                near_dte = options_primary.get("Options_Near_DTE")
                near_chain = options_result["chain_table"][
                    options_result["chain_table"]["DTE"] == near_dte
                ].copy()
                if not near_chain.empty:
                    near_chain["Activity"] = near_chain["Volume"] + near_chain["Open_Interest"]
                    top_activity = near_chain.sort_values(
                        ["Activity", "Open_Interest", "Volume"],
                        ascending=False
                    ).head(5)
                    cols = [
                        "Option_Type", "Strike", "Mid", "IV_Used", "Delta",
                        "Gamma", "Theta_Daily", "Vega_1pct",
                        "Volume", "Open_Interest", "Spread_Pct"
                    ]
                    cols = [c for c in cols if c in top_activity.columns]
                    print("\n[ OPTIONS — TOP ACTIVITY / NEAREST EXPIRY ]")
                    print(top_activity[cols].round(4).to_string(index=False))

            if options_result["warnings"]:
                print("\n[ OPTIONS DATA WARNINGS ]")
                for issue in options_result["warnings"]:
                    print(f"  ! {issue}")
        else:
            print("\n[ OPTIONS ]")
            print("ไม่พบ option chain ที่ใช้คำนวณได้")
            for issue in options_result["warnings"]:
                print(f"  ! {issue}")

        if not options_value_df.empty:
            options_value_tables.append(options_value_df.copy())
            value_cols = [
                "Value_Rank", "Strategy", "Expiration", "DTE", "Strike", "Entry_Premium",
                "Volume", "Open_Interest", "Spread_Pct", "Entry_Contract_Cost_$", "Breakeven", "Required_Move_%",
                "IV_to_Realized_Ratio", "Model_Profit_Probability_RiskNeutral",
                "Value_Score_0_100", "Value_Rating", "Value_Concerns"
            ]
            value_cols = [c for c in value_cols if c in options_value_df.columns]
            print("\n[ OPTIONS — RELATIVE VALUE / LONG CALL & PUT RANKING ]")
            print(options_value_df.head(5)[value_cols].round(4).to_string(index=False))
            print("หมายเหตุ: Score 0-100 เป็น heuristic เปรียบเทียบสัญญา ไม่ใช่ผลตอบแทนคาดหวังหรือคำสั่งซื้อขาย")
            for side_name, side_code in [("CALL — มุมมองขาขึ้น", "CALL"), ("PUT — มุมมองขาลง/ป้องกันความเสี่ยง", "PUT")]:
                side_df = options_value_df[options_value_df["Option_Type"].astype(str).str.upper() == side_code].copy()
                if not side_df.empty:
                    print(f"\n[ OPTIONS — {side_name} TOP 5 ]")
                    print(side_df.head(5)[value_cols].round(4).to_string(index=False))
            if not options_call_put_comparison_df.empty:
                comparison_cols = [c for c in [
                    "Ticker", "Expiration", "DTE", "Call_Contracts_Analyzed", "Put_Contracts_Analyzed",
                    "Call_Best_Strike", "Call_Best_Value_Score", "Call_Model_Profit_Probability_RiskNeutral",
                    "Put_Best_Strike", "Put_Best_Value_Score", "Put_Model_Profit_Probability_RiskNeutral",
                    "Call_Minus_Put_Best_Score", "Relative_Value_Comparison"
                ] if c in options_call_put_comparison_df.columns]
                print("\n[ OPTIONS — EXPLICIT CALL vs PUT COMPARISON ]")
                print(options_call_put_comparison_df[comparison_cols].round(4).to_string(index=False))

        if not options_spread_df.empty:
            options_spread_tables.append(options_spread_df.copy())
            spread_cols = [
                "Spread_Rank", "Strategy", "Expiration", "DTE", "Long_Strike", "Short_Strike",
                "Net_Debit_Per_Contract_$", "Max_Profit_$", "Reward_Risk_Ratio", "Breakeven",
                "Model_Profit_Probability_RiskNeutral", "Value_Score_0_100", "Value_Rating"
            ]
            spread_cols = [c for c in spread_cols if c in options_spread_df.columns]
            print("\n[ OPTIONS — DEFINED-RISK DEBIT SPREAD RANKING ]")
            print(options_spread_df.head(5)[spread_cols].round(4).to_string(index=False))

        if not options_result["expiry_table"].empty:
            options_expiry = options_result["expiry_table"].copy()
            options_expiry_tables.append(options_expiry)

        if not options_result["chain_table"].empty:
            options_chain = options_result["chain_table"].copy()
            options_chain_tables.append(options_chain)

        if options_primary:
            option_summary_row = {
                "Ticker": ticker.upper(),
                "Current_Price": current_price,
                **options_primary,
            }
            options_summary_tables.append(pd.DataFrame([option_summary_row]))

        # -----------------------------
        # OWNERSHIP
        # -----------------------------
        institutional_ownership = safe_float(info.get("heldPercentInstitutions"))
        insider_ownership = safe_float(info.get("heldPercentInsiders"))

        ownership_score = 5.0
        if institutional_ownership is not None:
            ownership_score += 1.0 if 0.20 <= institutional_ownership <= 0.80 else 0.0
        if insider_ownership is not None:
            ownership_score += 1.0 if insider_ownership > 0.01 else 0.0
        ownership_score = min(10.0, ownership_score)

        # -----------------------------
        # POSITIVE / NEGATIVE FACTORS
        # -----------------------------
        positive = []
        negative = []

        def add_direction(value, positive_condition, positive_text, negative_condition=None, negative_text=None):
            if value is None:
                return
            if positive_condition(value):
                positive.append(positive_text(value))
            elif negative_condition is not None and negative_condition(value):
                negative.append(negative_text(value) if negative_text else "")

        add_direction(
            revenue_growth,
            lambda x: x > 0.10,
            lambda x: f"Revenue Growth แข็งแรง {x * 100:.1f}%",
            lambda x: x < 0,
            lambda x: f"Revenue ลดลง {abs(x) * 100:.1f}%",
        )
        add_direction(
            earnings_growth,
            lambda x: x > 0.15,
            lambda x: f"Earnings Growth แข็งแรง {x * 100:.1f}%",
            lambda x: x < 0,
            lambda x: f"Earnings ลดลง {abs(x) * 100:.1f}%",
        )

        if gross_margin is not None:
            if gross_margin > 0.40:
                positive.append(f"Gross Margin สูง {gross_margin * 100:.1f}%")
            elif gross_margin < 0:
                negative.append(f"Gross Margin ติดลบ {gross_margin * 100:.1f}%")
        if operating_margin is not None:
            if operating_margin > 0.15:
                positive.append(f"Operating Margin ดี {operating_margin * 100:.1f}%")
            elif operating_margin < 0:
                negative.append(f"Operating Margin ติดลบ {operating_margin * 100:.1f}%")
        if net_margin is not None:
            if net_margin > 0.10:
                positive.append(f"Net Margin แข็งแรง {net_margin * 100:.1f}%")
            elif net_margin < 0:
                negative.append(f"Net Margin ติดลบ {net_margin * 100:.1f}%")
        if roic_spread is not None:
            if roic_spread > 0:
                positive.append(f"ROIC สูงกว่า WACC {roic_spread * 100:.1f}%")
            else:
                negative.append(f"ROIC ต่ำกว่า WACC {abs(roic_spread) * 100:.1f}%")
        if cfo is not None and cfo > 0:
            positive.append("Operating Cash Flow เป็นบวก")
        elif cfo is not None:
            negative.append("Operating Cash Flow ติดลบ")
        if free_cash_flow is not None and free_cash_flow > 0:
            positive.append("Free Cash Flow เป็นบวก")
        elif free_cash_flow is not None:
            negative.append("Free Cash Flow ติดลบ")
        if current_ratio is not None and current_ratio >= 1.5:
            positive.append(f"สภาพคล่องดี Current Ratio {current_ratio:.2f}x")
        elif current_ratio is not None and current_ratio < 1:
            negative.append(f"Current Ratio ต่ำกว่า 1 ({current_ratio:.2f}x)")
        if net_debt is not None and net_debt < 0:
            positive.append("บริษัทมี Net Cash")
        if net_debt_to_ebitda is not None:
            if net_debt_to_ebitda < 2:
                positive.append(f"Net Debt/EBITDA ต่ำ {net_debt_to_ebitda:.2f}x")
            elif net_debt_to_ebitda > 4:
                negative.append(f"Net Debt/EBITDA สูง {net_debt_to_ebitda:.2f}x")
        if interest_coverage is not None:
            if interest_coverage > 5:
                positive.append(f"Interest Coverage สูง {interest_coverage:.1f}x")
            elif interest_coverage < 2:
                negative.append(f"Interest Coverage ต่ำ {interest_coverage:.1f}x")
        if f_score is not None and f_score >= 7:
            positive.append(f"Piotroski F-Score แข็งแรง {f_score}/9")
        elif f_score is not None and f_score <= 3:
            negative.append(f"Piotroski F-Score อ่อนแอ {f_score}/9")
        if altman_status == "SAFE":
            positive.append(f"Altman Z-Score Safe Zone ({altman_z:.2f})")
        elif altman_status == "DISTRESS":
            negative.append(f"Altman Z-Score Distress Zone ({altman_z:.2f})")
        if pe is not None:
            if 0 < pe < 20:
                positive.append(f"P/E ไม่สูง {pe:.2f}x")
            elif pe > 50:
                negative.append(f"P/E สูง {pe:.2f}x")
        if fcf_yield is not None:
            if fcf_yield > 0.05:
                positive.append(f"FCF Yield สูง {fcf_yield * 100:.1f}%")
            elif fcf_yield < 0:
                negative.append("FCF Yield ติดลบ")
        if target_upside is not None:
            if target_upside > 0.15:
                positive.append(f"Analyst Target Upside {target_upside * 100:.1f}%")
            elif target_upside < -0.10:
                negative.append(f"Analyst Target ต่ำกว่าราคาปัจจุบัน {abs(target_upside) * 100:.1f}%")

        # -----------------------------
        # SCORES — continuous-ish check framework
        # -----------------------------
        growth_score = score_from_checks([
            check(revenue_growth, lambda x: x > 0),
            check(earnings_growth, lambda x: x > 0),
            check(revenue_cagr_3y, lambda x: x > 0),
            check(eps_cagr_3y, lambda x: x > 0),
            check(revenue_cagr_5y, lambda x: x > 0),
        ])

        profitability_score = score_from_checks([
            check(gross_margin, lambda x: x > 0),
            check(operating_margin, lambda x: x > 0),
            check(net_margin, lambda x: x > 0),
            check(roa, lambda x: x > 0),
            check(roe, lambda x: x > 0),
            check(roic, lambda x: x > 0),
            check(roic_spread, lambda x: x > 0),
        ])

        # Banking/insurance leverage, current ratios and cash-flow patterns are not scored like industrials.
        if profile["sector_category"] == "Financial Services":
            financial_score = score_from_checks([
                check(net_income, lambda x: x > 0),
                check(roe, lambda x: x > 0.08),
                check(net_margin, lambda x: x > 0),
                check(f_score, lambda x: x >= 5),
            ])
        elif profile["sector_category"] in {"Real Estate", "Utilities"}:
            financial_score = score_from_checks([
                check(net_income, lambda x: x > 0),
                check(cfo, lambda x: x > 0),
                check(current_ratio, lambda x: x > 1) if current_ratio is not None else None,
                check(net_debt_to_ebitda, lambda x: x < 5) if net_debt_to_ebitda is not None else None,
                check(interest_coverage, lambda x: x > 2) if interest_coverage is not None else None,
                check(f_score, lambda x: x >= 5),
            ])
        else:
            financial_score = score_from_checks([
                check(cfo, lambda x: x > 0),
                check(free_cash_flow, lambda x: x > 0),
                check(current_ratio, lambda x: x > 1),
                check(net_debt_to_ebitda, lambda x: x < 3),
                check(interest_coverage, lambda x: x > 3),
                check(f_score, lambda x: x >= 5),
                check(altman_z, lambda x: x > 1.81),
            ])

        valuation_checks = []
        if pe is not None:
            valuation_checks.append(0 < pe < profile["pe_max"])
        if forward_pe is not None:
            valuation_checks.append(0 < forward_pe < profile["forward_pe_max"])
        if profile["sector_category"] == "Financial Services":
            if pb is not None:
                valuation_checks.append(0 < pb < profile["pb_max"])
            if roe is not None:
                valuation_checks.append(roe > 0.08)
        else:
            if peg is not None:
                valuation_checks.append(0 < peg < 1.5)
            if profile["use_fcf_yield"] and fcf_yield is not None:
                valuation_checks.append(fcf_yield > 0.03)
            if ev_ebitda is not None and profile["ev_ebitda_max"] is not None:
                valuation_checks.append(0 < ev_ebitda < profile["ev_ebitda_max"])
            if dcf_base_upside is not None:
                valuation_checks.append(dcf_base_upside > 0.10)
            elif target_upside is not None:
                valuation_checks.append(target_upside > 0)
        valuation_score = score_from_checks(valuation_checks, default=5.0)

        # Keep company quality separate from price attractiveness. Total_Score is the blended rank score.
        company_quality_score, investment_score = combine_investment_score(
            growth_score, profitability_score, financial_score, valuation_score
        )
        total_score = investment_score if investment_score is not None else company_quality_score

        # -----------------------------
        # DATA QUALITY / CONFIDENCE
        # -----------------------------
        metric_map = {
            "price": current_price,
            "market_cap": market_cap,
            "revenue": revenue,
            "net_income": net_income,
            "equity": equity,
            "debt": total_debt,
            "cash": cash,
            "fcf": free_cash_flow,
            "roic": roic,
            "wacc": wacc,
            "pe": pe,
            "forward_pe": forward_pe,
            "target_upside": target_upside,
            "beta": beta,
            "piotroski_f_score": f_score,
        }
        data_issues = quality_checks({**metric_map,
            "gross_margin": gross_margin,
            "operating_margin": operating_margin,
            "net_margin": net_margin,
            "roa": roa,
            "roe": roe,
            "current_ratio": current_ratio,
            "debt_to_equity": debt_to_equity,
            "debt_to_assets": debt_to_assets,
            "net_debt_to_ebitda": net_debt_to_ebitda,
        })
        if data_age_days > MAX_QUOTE_AGE_DAYS:
            data_issues.append(f"price data age {data_age_days:.1f} days exceeds {MAX_QUOTE_AGE_DAYS:.0f}-day freshness rule")
        if statement_age_days is None:
            data_issues.append("financial statement date unavailable")
        elif statement_age_days > MAX_STATEMENT_AGE_DAYS:
            data_issues.append(f"annual financial statement age {statement_age_days:.0f} days exceeds {MAX_STATEMENT_AGE_DAYS:.0f}-day rule")
        freshness_status = data_freshness_status(data_age_days, statement_age_days)
        confidence = confidence_score(metric_map, data_issues)
        decision_upside = dcf_base_upside if dcf_base_upside is not None else target_upside
        action = determine_action(total_score, confidence, decision_upside, roic_spread)

        # -----------------------------
        # OUTPUT CONSOLE
        # -----------------------------
        print(f"\n{company_name}")
        print("-" * 100)
        print("[ สรุปสำคัญ / QUICK READ ]")
        action_th = {"BUY": "ผ่านเกณฑ์ซื้อของโมเดล", "HOLD": "ถือ/ติดตาม", "REDUCE": "พิจารณาลดความเสี่ยง", "AVOID": "หลีกเลี่ยงตามเกณฑ์", "DATA_REVIEW": "ข้อมูลไม่พอ ต้องตรวจเพิ่ม"}.get(action, action)
        print(f"Ticker: {ticker.upper()} | ราคา: {fmt_money(current_price)} | ผลประเมิน: {action} — {action_th}")
        print(f"คะแนนลงทุน: {total_score:.2f}/10 | คะแนนคุณภาพบริษัท: {fmt(company_quality_score)} | คะแนนความคุ้มค่าราคา: {fmt(valuation_score)} | ความครบถ้วนข้อมูล: {confidence:.1f}%")
        print(f"รายได้ YoY: {fmt(revenue_growth, 100, True)} | ROIC − WACC: {fmt(roic_spread, 100, True)} | FCF Yield: {fmt(fcf_yield, 100, True)}")
        if positive:
            print("จุดเด่น: " + "; ".join(positive[:3]))
        if negative:
            print("ข้อควรระวัง: " + "; ".join(negative[:3]))
        if data_issues:
            print("คำเตือนข้อมูล: " + "; ".join(data_issues[:3]))
        print("-" * 100)
        print(f"Ticker:                    {ticker.upper()}")
        print(f"Sector / Industry:         {sector} / {industry}")
        print(f"Current / Latest Price:    {fmt_money(current_price)}")
        print(f"Price source:              {quote_source}")
        print(f"Quote timestamp:           {quote_ts_naive}")
        print(f"Data age:                  {data_age_days:.2f} days")
        print(f"Market Cap:                {fmt(market_cap, 1e-9)}B")
        print(f"Enterprise Value:          {fmt(enterprise_value, 1e-9)}B")
        print()
        print("[ GROWTH ]")
        print(f"Revenue Growth:            {fmt(revenue_growth, 100, True)}")
        print(f"Revenue CAGR 3Y:           {fmt(revenue_cagr_3y, 100, True)}")
        print(f"Revenue CAGR 5Y:           {fmt(revenue_cagr_5y, 100, True)}")
        print(f"Earnings Growth:           {fmt(earnings_growth, 100, True)}")
        print(f"EPS CAGR 3Y:               {fmt(eps_cagr_3y, 100, True)}")
        print(f"EPS CAGR 5Y:               {fmt(eps_cagr_5y, 100, True)}")
        print()
        print("[ PROFITABILITY ]")
        print(f"Gross Margin:              {fmt(gross_margin, 100, True)}")
        print(f"Operating Margin:          {fmt(operating_margin, 100, True)}")
        print(f"Net Margin:                {fmt(net_margin, 100, True)}")
        print(f"ROA:                       {fmt(roa, 100, True)}")
        print(f"ROE:                       {fmt(roe, 100, True)}")
        print(f"ROIC:                      {fmt(roic, 100, True)}")
        print(f"WACC:                      {fmt(wacc, 100, True)}")
        print(f"ROIC - WACC:               {fmt(roic_spread, 100, True)}")
        print()
        print("[ FINANCIAL HEALTH ]")
        print(f"Cash:                      {fmt(cash, 1e-6)}M")
        print(f"Total Debt:                {fmt(total_debt, 1e-6)}M")
        print(f"Net Debt:                  {fmt(net_debt, 1e-6)}M")
        print(f"Current Ratio:             {fmt_ratio(current_ratio)}")
        print(f"Debt / Equity:             {fmt_ratio(debt_to_equity)}")
        print(f"Debt / Assets:             {fmt_ratio(debt_to_assets)}")
        print(f"Net Debt / EBITDA:         {fmt_ratio(net_debt_to_ebitda)}")
        print(f"Interest Coverage:         {fmt_ratio(interest_coverage)}")
        print(f"CFO / Net Income:          {fmt_ratio(cfo_to_net_income)}")
        print(f"FCF Yield:                 {fmt(fcf_yield, 100, True)}")
        f_score_text = f"{f_score}/9" if f_score is not None else f"N/A ({f_score_coverage}/9 criteria available)"
        print(f"Piotroski F-Score:         {f_score_text}")
        print(f"Altman Z-Score:            {fmt(altman_z)} {altman_status}")
        print()
        print("[ VALUATION ]")
        print(f"P/E TTM:                   {fmt_ratio(pe)}")
        print(f"Forward P/E:               {fmt_ratio(forward_pe)}")
        print(f"PEG:                       {fmt_ratio(peg)}")
        print(f"P/S:                       {fmt_ratio(ps)}")
        print(f"P/BV:                      {fmt_ratio(pb)}")
        print(f"EV/EBITDA:                 {fmt_ratio(ev_ebitda)}")
        print(f"P/FCF:                     {fmt_ratio(p_fcf)}")
        print(f"Dividend Yield:            {fmt(dividend_yield, 100, True)}")
        print(f"Graham Number:             {fmt_money(graham_number)}")
        print(f"Graham Revised:            {fmt_money(graham_revised)}")
        print()
        print("[ ANALYST EXPECTATIONS ]")
        print(f"Recommendation:            {str(recommendation).upper()}")
        print(f"Analyst Count:             {analyst_count if analyst_count else 'N/A'}")
        print(f"Target Low / Mean / High:  {fmt_money(target_low)} / {fmt_money(target_mean)} / {fmt_money(target_high)}")
        print(f"Target Upside:             {fmt(target_upside, 100, True)}")
        print()
        print("[ RISK ]")
        print(f"Beta:                      {fmt(beta)} ({beta_source})")
        print(f"Annualized Volatility:     {fmt(volatility_annual, 100, True)}")
        print(f"Max Drawdown:              {fmt(mdd, 100, True)}")
        print(f"Risk-free:                 {risk_free_rate * 100:.2f}%")
        print(f"Market Return Proxy:       {market_return * 100:.2f}%")
        print()
        print("[ MODEL SCORE ]")
        print(f"Growth Score:              {growth_score:.2f}/10")
        print(f"Profitability Score:       {profitability_score:.2f}/10")
        print(f"Financial Health Score:    {financial_score:.2f}/10")
        print(f"Company Quality Score:     {company_quality_score:.2f}/10" if company_quality_score is not None else "Company Quality Score:     N/A")
        print(f"Valuation Score:           {valuation_score:.2f}/10")
        print(f"Investment Score:          {total_score:.2f}/10 (quality 70% + valuation 30%)")
        print(f"Ownership Context Score:   {ownership_score:.2f}/10 (ข้อมูลประกอบ ไม่รวม Total Score)")
        print(f"DCF Bear / Base / Bull:    {fmt_money(dcf.get('DCF_Bear_Fair_Value'))} / {fmt_money(dcf.get('DCF_Base_Fair_Value'))} / {fmt_money(dcf.get('DCF_Bull_Fair_Value'))}")
        print(f"DCF Base Upside / MOS:     {fmt(dcf_base_upside, 100, True)} / {fmt(dcf_margin_of_safety, 100, True)}")
        print(f"Freshness Status:          {freshness_status}")
        print(f"TOTAL SCORE:               {total_score:.2f}/10")
        print(f"DATA CONFIDENCE:           {confidence:.1f}%")
        print(f"ACTION:                    {action}")

        print("\n[ POSITIVE FACTORS ]")
        if positive:
            for factor in positive:
                if factor:
                    print(f"  + {factor}")
        else:
            print("  ไม่มี Positive Factor ที่ตรวจพบ")

        print("\n[ NEGATIVE FACTORS ]")
        if negative:
            for factor in negative:
                if factor:
                    print(f"  - {factor}")
        else:
            print("  ไม่มี Negative Factor ที่ตรวจพบ")

        if data_issues:
            print("\n[ DATA QUALITY WARNINGS ]")
            for issue in data_issues:
                print(f"  ! {issue}")

        # -----------------------------
        # HISTORICAL FINANCIALS
        # -----------------------------
        historical = pd.DataFrame()
        if annual_financials is not None and not annual_financials.empty:
            years = list(clean_statement(annual_financials).columns[:5])
            year_labels = [y.strftime("%Y") if hasattr(y, "strftime") else str(y) for y in years]

            def hist_row(source, candidates, scale=1e6):
                vals = []
                source = clean_statement(source)
                for year in years:
                    value = None
                    if source is not None and not source.empty:
                        for candidate in candidates:
                            if candidate in source.index:
                                try:
                                    value = source.loc[candidate, year]
                                    break
                                except Exception:
                                    pass
                    value = safe_float(value)
                    vals.append(np.nan if value is None else value / scale)
                return vals

            historical = pd.DataFrame(
                {
                    "Revenue": hist_row(annual_financials, ["Total Revenue", "Operating Revenue"]),
                    "Gross Profit": hist_row(annual_financials, ["Gross Profit"]),
                    "Operating Income": hist_row(annual_financials, ["Operating Income", "EBIT"]),
                    "Net Income": hist_row(annual_financials, ["Net Income", "Net Income Common Stockholders"]),
                    "Assets": hist_row(balance_sheet, ["Total Assets"]),
                    "Debt": hist_row(balance_sheet, ["Total Debt"]),
                    "Equity": hist_row(balance_sheet, ["Stockholders Equity", "Common Stock Equity"]),
                    "Operating Cash Flow": hist_row(annual_cashflow, ["Operating Cash Flow"]),
                    "Free Cash Flow": hist_row(annual_cashflow, ["Free Cash Flow"]),
                },
                index=year_labels,
            ).T
            print("\n[ HISTORICAL FINANCIALS — USD MILLION ]")
            print(historical.round(2).to_string())

        # -----------------------------
        # INSIDER
        # -----------------------------
        insider = pd.DataFrame()
        institutional = pd.DataFrame()
        if INCLUDE_OWNERSHIP_DETAILS:
            try:
                insider = stock.get_insider_transactions() if hasattr(stock, "get_insider_transactions") else stock.insider_transactions
                if insider is not None and not insider.empty:
                    insider = insider.copy()
                    date_columns = [c for c in insider.columns if "date" in str(c).lower()]
                    date_col = date_columns[0] if date_columns else None
                    if date_col:
                        insider[date_col] = pd.to_datetime(insider[date_col], errors="coerce", utc=True).dt.tz_convert(None)
                        cutoff = pd.Timestamp.now() - pd.DateOffset(months=6)
                        insider = insider[insider[date_col] >= cutoff]
            except Exception as exc:
                run_issues.append({"Ticker": ticker.upper(), "Stage": "INSIDER_DATA", "Issue": f"{type(exc).__name__}: {exc}"})
                insider = pd.DataFrame()

            try:
                institutional = stock.get_institutional_holders() if hasattr(stock, "get_institutional_holders") else stock.institutional_holders
                if institutional is None:
                    institutional = pd.DataFrame()
            except Exception as exc:
                run_issues.append({"Ticker": ticker.upper(), "Stage": "INSTITUTIONAL_DATA", "Issue": f"{type(exc).__name__}: {exc}"})
                institutional = pd.DataFrame()

        # -----------------------------
        # RESULT ROW
        # -----------------------------
        result = {
            "Rank": None,
            "Ticker": ticker.upper(),
            "Company": company_name,
            "Sector": sector,
            "Industry": industry,
            "Current_Price": current_price,
            "Quote_Source": quote_source,
            "Quote_Timestamp": quote_ts_naive,
            "Data_Age_Days": data_age_days,
            "Financial_Statement_Date": statement_date,
            "Statement_Age_Days": statement_age_days,
            "Data_Confidence": confidence,
            "Data_Freshness_Status": freshness_status,
            "Info_Data_Source": "Yahoo Finance via yfinance" if info else "Unavailable",
            "Price_History_Source": "Yahoo Finance via yfinance.history",
            "Income_Statement_Source": statement_sources.get("INCOME_STATEMENT_TTM_PREFERRED", "Unavailable"),
            "Annual_Income_Statement_Source": statement_sources.get("ANNUAL_INCOME_STATEMENT", "Unavailable"),
            "Balance_Sheet_Source": statement_sources.get("BALANCE_SHEET", "Unavailable"),
            "Cash_Flow_Source": statement_sources.get("CASH_FLOW_TTM_PREFERRED", "Unavailable"),
            "Annual_Cash_Flow_Source": statement_sources.get("ANNUAL_CASH_FLOW", "Unavailable"),
            "Free_Cash_Flow_Source": free_cash_flow_source or "Unavailable",
            "Sector_Scoring_Profile": profile["profile"],
            "Sector_Scoring_Rules": str(profile),
            "Action": action,
            "Total_Score": total_score,
            "Investment_Score": total_score,
            "Company_Quality_Score": company_quality_score,
            "Growth_Score": growth_score,
            "Profitability_Score": profitability_score,
            "Financial_Score": financial_score,
            "Valuation_Score": valuation_score,
            **dcf,
            "Ownership_Context_Score": ownership_score,
            "Revenue_Growth": revenue_growth,
            "Revenue_CAGR_3Y": revenue_cagr_3y,
            "Revenue_CAGR_5Y": revenue_cagr_5y,
            "Earnings_Growth": earnings_growth,
            "EPS_CAGR_3Y": eps_cagr_3y,
            "EPS_CAGR_5Y": eps_cagr_5y,
            "Gross_Margin": gross_margin,
            "Operating_Margin": operating_margin,
            "Net_Margin": net_margin,
            "ROA": roa,
            "ROE": roe,
            "ROIC": roic,
            "WACC": wacc,
            "ROIC_WACC_Spread": roic_spread,
            "CFO": cfo,
            "FCF": free_cash_flow,
            "FCF_Yield": fcf_yield,
            "Current_Ratio": current_ratio,
            "Debt_Equity": debt_to_equity,
            "Debt_Assets": debt_to_assets,
            "Net_Debt_EBITDA": net_debt_to_ebitda,
            "Interest_Coverage": interest_coverage,
            "Piotroski_F": f_score,
            "Piotroski_Criteria_Available": f_score_coverage,
            "Altman_Z": altman_z,
            "Altman_Status": altman_status,
            "PE": pe,
            "Forward_PE": forward_pe,
            "PEG": peg,
            "PS": ps,
            "PB": pb,
            "EV_EBITDA": ev_ebitda,
            "P_FCF": p_fcf,
            "Target_Mean": target_mean,
            "Target_Upside": target_upside,
            "Analyst_Count": analyst_count,
            "Institutional_Ownership": institutional_ownership,
            "Insider_Ownership": insider_ownership,
            "Beta": beta,
            "Annualized_Volatility": volatility_annual,
            "Max_Drawdown": mdd,

            # Options context — แยกจาก Fundamental Total Score
            "Options_Signal": options_primary.get("Options_Signal"),
            "Options_Score": options_primary.get("Options_Score"),
            "Options_Data_Confidence": options_primary.get("Options_Data_Confidence"),
            "Options_Near_Expiration": options_primary.get("Options_Near_Expiration"),
            "Options_Near_DTE": options_primary.get("Options_Near_DTE"),
            "Options_Near_ATM_IV": options_primary.get("Options_Near_ATM_IV"),
            "Options_Near_25D_Skew": options_primary.get("Options_Near_25D_Skew"),
            "Options_Near_PCR_OI": options_primary.get("Options_Near_PCR_OI"),
            "Options_Near_PCR_Volume": options_primary.get("Options_Near_PCR_Volume"),
            "Options_Near_Expected_Move_Pct": options_primary.get("Options_Near_Expected_Move_Pct"),
            "Options_Near_Max_Pain": options_primary.get("Options_Near_Max_Pain"),
            "Options_Near_IV_RV_Spread": options_primary.get("Options_Near_IV_RV_Spread"),
            "Options_Near_IV_RV_Ratio": options_primary.get("Options_Near_IV_RV_Ratio"),
            "Options_30D_Expiration": options_primary.get("Options_30D_Expiration"),
            "Options_30D_DTE": options_primary.get("Options_30D_DTE"),
            "Options_30D_ATM_IV": options_primary.get("Options_30D_ATM_IV"),
            "Options_30D_PCR_OI": options_primary.get("Options_30D_PCR_OI"),
            "Options_30D_25D_Skew": options_primary.get("Options_30D_25D_Skew"),
            "Options_30D_Expected_Move_Pct": options_primary.get("Options_30D_Expected_Move_Pct"),
            "Options_30D_Max_Pain": options_primary.get("Options_30D_Max_Pain"),
            # เก็บปัจจัย/คำเตือนลงไฟล์ด้วย ไม่ใช่แสดงบนหน้าจออย่างเดียว
            "Positive_Factors": " | ".join(positive) if positive else "",
            "Negative_Factors": " | ".join(negative) if negative else "",
            "Data_Quality_Warnings": " | ".join(data_issues) if data_issues else "",
        }
        results.append(result)

        if not historical.empty:
            hist_long = historical.reset_index().rename(columns={"index": "Metric"})
            hist_long.insert(0, "Ticker", ticker.upper())
            historical_tables.append(hist_long)

        if insider is not None and not insider.empty:
            insider2 = insider.copy()
            insider2.insert(0, "Ticker", ticker.upper())
            insider_tables.append(insider2)

        if institutional is not None and not institutional.empty:
            institutional2 = institutional.copy()
            institutional2.insert(0, "Ticker", ticker.upper())
            institutional_tables.append(institutional2)

    except Exception as exc:
        run_issues.append({
            "Ticker": ticker.upper(),
            "Stage": "ANALYSIS_ERROR",
            "Issue": f"{type(exc).__name__}: {exc}",
        })
        print(f"\nERROR: {ticker.upper()}")
        print(f"{type(exc).__name__}: {exc}")
        print("ข้ามหุ้นนี้และวิเคราะห์ตัวถัดไป...")


# =========================================================
# RANKING + READABLE EXCEL REPORT
# =========================================================

def _safe_sheet_name(name):
    """Return an Excel-safe sheet name (max 31 chars)."""
    bad = ['\\', '/', '*', '?', ':', '[', ']']
    for char in bad:
        name = name.replace(char, '_')
    return name[:31]


def _write_df(writer, df, sheet_name):
    """Write a dataframe with predictable blank-sheet behavior."""
    if df is None:
        df = pd.DataFrame()
    df.to_excel(writer, sheet_name=_safe_sheet_name(sheet_name), index=False)


def _build_readme():
    rows = [
        ("เริ่มต้น", "เปิดชีต SUMMARY เพื่อดูภาพรวมที่อ่านง่ายก่อน จากนั้นค่อยเปิดชีตข้อมูลละเอียด"),
        ("SUMMARY", "เปิดชีตนี้ก่อน: คะแนนพื้นฐาน, ความครบถ้วน/ความสดของข้อมูล, มูลค่า, ความเสี่ยง และสัญญาณ Options"),
        ("FINAL_RANKING", "ตารางจัดอันดับแบบย่อ ใช้ Investment Score ซึ่งถ่วงคุณภาพบริษัท 70% และความคุ้มค่าราคา 30%"),
        ("PEER_COMPARISON", "เปรียบเทียบตัวชี้วัดกับมัธยฐานของ peer; peer แบบ fallback เป็นกลุ่ม sector กว้างและไม่รับประกันว่าเป็นคู่แข่งตรง"),
        ("PEER_SNAPSHOTS", "ข้อมูลที่ดึงจาก Yahoo Finance สำหรับหุ้น peer ณ เวลารัน ไม่ใช่ข้อมูลย้อนหลังแบบ point-in-time"),
        ("BACKTEST_SUMMARY", "ผล backtest เฉพาะเมื่อกำหนดไฟล์ CSV Date,Ticker,Signal ที่สร้างจาก point-in-time signals; ไม่มีค่าธรรมเนียมหรือ slippage"),
        ("BACKTEST_DAILY", "เส้น equity และผลตอบแทนรายวันของกลยุทธ์เทียบ buy-and-hold; signal ที่วัน t ใช้ตั้งแต่แท่งซื้อขายถัดไป"),
        ("FUNDAMENTAL_DETAILS", "ตัวแปรพื้นฐานทั้งหมดที่ใช้สร้างคะแนน ตรวจดูข้อมูลดิบและค่าที่ขาดหายได้ที่นี่"),
        ("POSITIVE_FACTORS", "ปัจจัยพื้นฐานด้านบวกที่โมเดลตรวจพบ ไม่ใช่การรับประกันผลตอบแทน"),
        ("NEGATIVE_FACTORS", "ปัจจัยพื้นฐานด้านลบที่โมเดลตรวจพบ ควรอ่านร่วมกับข้อมูลต้นทาง"),
        ("DATA_QUALITY", "คำเตือนเรื่องข้อมูลที่ขาดหาย ค่าที่น่าสงสัย หรือราคาที่เก่าเกินไป"),
        ("OPTIONS_*", "ข้อมูล Call/Put, IV, Greeks, Spread และ scenario เป็นข้อมูลจำลอง/เชิงเปรียบเทียบ ไม่ใช่คำสั่งซื้อขาย"),
        ("HISTORICAL_FINANCIALS", "ประวัติรายได้/สินทรัพย์/หนี้/เงินสดจากข้อมูลที่ Yahoo Finance คืนให้"),
        ("INSIDER_6M", "ธุรกรรม insider ที่ดึงได้ในช่วงประมาณ 6 เดือน หากมีข้อมูล"),
        ("INSTITUTIONAL", "ข้อมูลผู้ถือหุ้นสถาบัน หาก Yahoo Finance ส่งข้อมูลกลับมา"),
        ("SETTINGS", "ค่าตั้งต้นและข้อจำกัดสำคัญของการคำนวณในรอบนี้ รวมถึงตัวเลือกเร่งความเร็ว"),
        ("ERROR_LOG", "หุ้นหรือขั้นตอนที่ดึงข้อมูล/วิเคราะห์ไม่สำเร็จ พร้อมสาเหตุที่จับได้"),
        ("ข้อจำกัด", "คะแนนและ DCF เป็น heuristic/สมมติฐาน ไม่รับประกันกำไร; DCF เป็นแบบจำลอง FCF อย่างง่ายที่ใช้การเติบโตรายได้เป็น proxy ของ FCF; DCF ไม่แสดงมูลค่าเมื่อ FCF เป็นลบ/หายไป; backtest ต้องใช้ point-in-time signals"),
        ("การอ่านเปอร์เซ็นต์", "ชีตสรุปและชีตพื้นฐานแสดงเปอร์เซ็นต์แบบ Excel; ชีต Options บางชีตเก็บเปอร์เซ็นต์เป็นหน่วย 0–100 ตามชื่อคอลัมน์ โปรดดู SETTINGS"),
        ("หมายเหตุ BUY", "BUY ต้องมีข้อมูล Target Upside และ ROIC-WACC Spread ครบและผ่านเกณฑ์; ถ้าข้อมูลสองตัวนี้หาย จะไม่ให้ BUY อัตโนมัติ"),
    ]
    return pd.DataFrame(rows, columns=["หัวข้อ", "คำอธิบาย"])


def _build_summary(results_df):
    mapping = {
        "Rank": "อันดับ",
        "Ticker": "Ticker",
        "Company": "บริษัท",
        "Sector": "กลุ่มธุรกิจ",
        "Current_Price": "ราคาล่าสุด ($)",
        "Total_Score": "คะแนนลงทุน (/10)",
        "Company_Quality_Score": "คะแนนคุณภาพบริษัท (/10)",
        "Valuation_Score": "คะแนนความคุ้มค่าราคา (/10)",
        "DCF_Base_Fair_Value": "DCF มูลค่าเหมาะสม Base",
        "DCF_Bear_Fair_Value": "DCF มูลค่าเหมาะสม Bear",
        "DCF_Bull_Fair_Value": "DCF มูลค่าเหมาะสม Bull",
        "DCF_Base_Upside": "DCF Upside Base (%)",
        "DCF_Base_Margin_of_Safety": "Margin of Safety Base (%)",
        "Data_Freshness_Status": "สถานะความสดข้อมูล",
        "Data_Confidence": "ความครบถ้วนข้อมูล (%)",
        "Financial_Statement_Date": "วันที่งบการเงินล่าสุด",
        "Statement_Age_Days": "อายุงบ (วัน)",
        "Action": "ผลประเมินโมเดล",
        "Revenue_Growth": "รายได้เติบโต YoY (%)",
        "ROIC_WACC_Spread": "ROIC − WACC (%)",
        "FCF_Yield": "FCF Yield (%)",
        "PE": "P/E TTM (x)",
        "Forward_PE": "Forward P/E (x)",
        "Target_Upside": "Upside ราคาเป้าหมาย (%)",
        "Beta": "Beta",
        "Annualized_Volatility": "ความผันผวนต่อปี (%)",
        "Max_Drawdown": "ขาดทุนจากจุดสูงสุด (%)",
        "Options_Signal": "สัญญาณ Options",
        "Options_Score": "คะแนน Options (/10)",
        "Options_Data_Confidence": "ความครบถ้วน Options (%)",
        "Options_Near_Expiration": "วันหมดอายุ Options ใกล้สุด",
        "Options_Near_DTE": "วันถึงหมดอายุ (DTE)",
        "Options_Near_PCR_OI": "Put/Call Open Interest (x)",
        "Options_Near_Expected_Move_Pct": "Expected Move จาก Options (%)",
    }
    available = [col for col in mapping if col in results_df.columns]
    summary = results_df[available].rename(columns={c: mapping[c] for c in available}).copy()
    return summary


def _format_workbook(writer):
    """Format every worksheet for readability without changing stored values."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(name="Aptos", bold=True, color="FFFFFF", size=10)
    body_font = Font(name="Aptos", size=10, color="222222")
    thin_gray = Side(style="thin", color="D9E2F3")

    # Fields storing decimal ratios that should display as percentages.
    pct_decimal_exact = {
        "Revenue_Growth", "Revenue_CAGR_3Y", "Revenue_CAGR_5Y", "Earnings_Growth",
        "EPS_CAGR_3Y", "EPS_CAGR_5Y", "Gross_Margin", "Operating_Margin", "Net_Margin",
        "ROA", "ROE", "ROIC", "WACC", "ROIC_WACC_Spread", "FCF_Yield", "Target_Upside",
        "Institutional_Ownership", "Insider_Ownership", "Annualized_Volatility", "Max_Drawdown",
        "DCF_Bear_Upside", "DCF_Base_Upside", "DCF_Bull_Upside", "DCF_Base_Margin_of_Safety",
        "Difference_vs_Peer_Median_Pct", "Strategy_Total_Return", "Strategy_CAGR",
        "Strategy_Annualized_Volatility", "Strategy_Max_Drawdown", "BuyHold_Total_Return",
        "BuyHold_CAGR", "BuyHold_Annualized_Volatility", "BuyHold_Max_Drawdown", "Excess_Total_Return",
        "Strategy_Return", "Benchmark_Return", "Strategy_Drawdown", "Benchmark_Drawdown",
        "Options_Near_ATM_IV", "Options_Near_25D_Skew", "Options_Near_Expected_Move_Pct",
        "Options_Near_IV_RV_Spread", "Options_30D_ATM_IV", "Options_30D_25D_Skew",
        "Options_30D_Expected_Move_Pct", "ATM_Call_IV", "ATM_Put_IV", "ATM_IV", "IV_Min", "IV_Max",
        "25D_Call_IV", "25D_Put_IV", "25D_Skew_PutMinusCall", "Expected_Move_%",
        "IV_Weighted_OI", "IV_Weighted_Volume", "Realized_Volatility_Annual", "IV_minus_Realized_Vol",
        "Max_Pain_Distance_%", "Liquidity_Coverage", "Yahoo_IV", "IV_Used", "Spread_Pct",
        "Distance_From_Spot_Pct", "Prob_ITM", "Model_Profit_Probability_RiskNeutral",
        "Probability", "Value_Data_Confidence_%_Decimal",
        "รายได้เติบโต YoY (%)", "ROIC − WACC (%)", "FCF Yield (%)",
        "Upside ราคาเป้าหมาย (%)", "ความผันผวนต่อปี (%)",
        "ขาดทุนจากจุดสูงสุด (%)", "Expected Move จาก Options (%)",
    }
    pct_point_columns = {
        "Data_Confidence", "Options_Data_Confidence", "ความครบถ้วนข้อมูล (%)", "ความครบถ้วน Options (%)",
        "Required_Move_%", "ATM_Straddle_Move_Proxy_%", "Max_Return_on_Risk_%",
        "Value_Data_Confidence_%", "Return_Down2xMove_%", "Return_Down1xMove_%",
        "Return_at_Spot_%", "Return_Up1xMove_%", "Return_Up2xMove_%",
        "PnL_Return_%", "Model_Profit_Probability_RiskNeutral_Points",
        "ATM_Straddle_Move_Proxy_%",
    }
    # Specific fields in options sheets are percentages already stored in 0..100 units.
    options_point_sheets = {
        "OPTIONS_VALUE_RANKING", "OPTIONS_CALL_RANKING", "OPTIONS_PUT_RANKING",
        "OPTIONS_DEBIT_SPREADS", "OPTIONS_CALL_SPREADS", "OPTIONS_PUT_SPREADS",
    }

    used_table_names = set()
    for ws in writer.book.worksheets:
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A2" if ws.max_row >= 1 else None
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5

        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.row_dimensions[1].height = 32
            headers = [str(c.value) if c.value is not None else "" for c in ws[1]]
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = Border(bottom=thin_gray)

            # Add Excel table styling, filter, and banded rows when the sheet has data.
            if ws.max_row >= 2:
                safe_base = ''.join(ch if ch.isalnum() else '_' for ch in ws.title)
                table_name = ("Tbl_" + safe_base)[:240]
                if table_name in used_table_names:
                    table_name = (table_name + "_2")[:240]
                used_table_names.add(table_name)
                try:
                    tab = Table(displayName=table_name, ref=ws.dimensions)
                    tab.tableStyleInfo = TableStyleInfo(
                        name="TableStyleMedium2", showFirstColumn=False,
                        showLastColumn=False, showRowStripes=True, showColumnStripes=False,
                    )
                    ws.add_table(tab)
                except Exception:
                    ws.auto_filter.ref = ws.dimensions

            # Default body styles and sensible column widths.
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = body_font
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if cell.value is not None:
                        cell.border = Border(bottom=Side(style="hair", color="E7E6E6"))

            for col_idx, header in enumerate(headers, start=1):
                letter = get_column_letter(col_idx)
                values = [str(ws.cell(row=r, column=col_idx).value) for r in range(2, min(ws.max_row, 150) + 1)
                          if ws.cell(row=r, column=col_idx).value is not None]
                base_width = max([len(header)] + [min(len(v), 45) for v in values] + [10])
                width = min(max(base_width + 2, 12), 38)
                if any(word in header.lower() for word in ["factor", "warning", "issue", "concern", "คำอธิบาย", "interpretation"]):
                    width = 42
                if header in {"Ticker", "อันดับ", "Rank", "DTE", "Options_Near_DTE"}:
                    width = 12
                if "Timestamp" in header or "หมดอายุ" in header or "Expiration" in header or "Statement_Date" in header or "วันที่งบการเงิน" in header:
                    width = 22
                if "Statement_Age_Days" in header:
                    width = 15
                ws.column_dimensions[letter].width = width

                # Percent formatting: ratios as Excel percent, score/confidence already in 0..100 units.
                if header in pct_decimal_exact or "_Pct" in header or header.endswith("_pct"):
                    if ws.title in options_point_sheets and (
                        header.endswith("_%") or header.endswith("_Move_%") or header.startswith("Return_")
                        or header in {"Required_Move_%", "Max_Return_on_Risk_%", "Value_Data_Confidence_%"}
                    ):
                        fmt_string = '0.00"%"'
                    elif header in pct_point_columns or header in {"Data_Confidence", "Options_Data_Confidence"}:
                        fmt_string = '0.0"%"'
                    elif header == "Value_Data_Confidence_%" and ws.title in options_point_sheets:
                        fmt_string = '0.0"%"'
                    else:
                        fmt_string = "0.00%"
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(row=r, column=col_idx)
                        if isinstance(cell.value, (int, float, np.number)):
                            cell.number_format = fmt_string
                elif header in pct_point_columns:
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(row=r, column=col_idx)
                        if isinstance(cell.value, (int, float, np.number)):
                            cell.number_format = '0.0"%"'
                elif header == "ราคาล่าสุด ($)" or any(k in header.lower() for k in ["price", "premium", "debit", "credit", "breakeven", "pnl_", "max_loss", "max_profit", "cash", "debt", "revenue", "income", "assets", "equity", "market_cap", "enterprise_value", "notional", "pain", "expected_move_$", "move_proxy_$"]):
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(row=r, column=col_idx)
                        if isinstance(cell.value, (int, float, np.number)):
                            cell.number_format = '#,##0.00;[Red](#,##0.00);-'
                elif header in {"คะแนนพื้นฐาน (/10)", "คะแนน Options (/10)", "Beta", "Put/Call Open Interest (x)", "Put/Call OI (x)"} or any(k in header.lower() for k in ["score", "beta", "ratio", "_x", "delta", "gamma", "theta", "vega", "rho", "iv_to_realized", "reward_risk", "moneyness", "_pe", "_ps", "_pb", "_ebitda", "peg"]):
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(row=r, column=col_idx)
                        if isinstance(cell.value, (int, float, np.number)):
                            cell.number_format = "0.00"

        # Highlight model decisions and score columns.
        if ws.title in {"SUMMARY", "FINAL_RANKING"} and ws.max_row >= 2:
            headers = {str(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1)}
            action_col = headers.get("ผลประเมินโมเดล") or headers.get("Action")
            if action_col:
                letter = get_column_letter(action_col)
                data_range = f"{letter}2:{letter}{ws.max_row}"
                ws.conditional_formatting.add(data_range, FormulaRule(
                    formula=[f'{letter}2="BUY"'], fill=PatternFill("solid", fgColor="C6EFCE"),
                    font=Font(color="006100", bold=True)))
                ws.conditional_formatting.add(data_range, FormulaRule(
                    formula=[f'{letter}2="HOLD"'], fill=PatternFill("solid", fgColor="FFEB9C"),
                    font=Font(color="9C6500", bold=True)))
                ws.conditional_formatting.add(data_range, FormulaRule(
                    formula=[f'OR({letter}2="REDUCE",{letter}2="AVOID")'],
                    fill=PatternFill("solid", fgColor="FFC7CE"), font=Font(color="9C0006", bold=True)))
            score_col = headers.get("คะแนนลงทุน (/10)") or headers.get("คะแนนพื้นฐาน (/10)") or headers.get("Total_Score")
            if score_col:
                letter = get_column_letter(score_col)
                ws.conditional_formatting.add(f"{letter}2:{letter}{ws.max_row}", ColorScaleRule(
                    start_type="num", start_value=0, start_color="F8696B",
                    mid_type="num", mid_value=5, mid_color="FFEB84",
                    end_type="num", end_value=10, end_color="63BE7B"))

    # Open the actionable summary first; keep the guide immediately after it.
    for preferred in ["START_HERE", "SUMMARY"]:
        if preferred in writer.book.sheetnames:
            writer.book._sheets.insert(0, writer.book._sheets.pop(writer.book.sheetnames.index(preferred)))
    if "SUMMARY" in writer.book.sheetnames:
        writer.book._sheets.insert(0, writer.book._sheets.pop(writer.book.sheetnames.index("SUMMARY")))


# Output directory is created inside the guarded export block so path/permission errors are logged.
if results:
    results_df = pd.DataFrame(results)
    results_df = results_df.sort_values(
        ["Total_Score", "Data_Confidence"], ascending=[False, False]
    ).reset_index(drop=True)
    results_df["Rank"] = np.arange(1, len(results_df) + 1)
    # Keep ranking order explicit and deterministic.
    results_df = results_df.sort_values(["Rank"]).reset_index(drop=True)
else:
    results_df = pd.DataFrame()

# v7.3 peer comparison uses lightweight snapshots; failures are appended to ERROR_LOG, not fatal.
peer_comparison_df, peer_snapshot_df = build_peer_comparison(results_df, diagnostics=run_issues)

# v7.4 backtesting is opt-in and requires date-stamped user-supplied signals.
backtest_summary_df, backtest_daily_df = prepare_backtest_outputs(price_histories, diagnostics=run_issues)

# Brief console ranking.
if not results_df.empty:
    print("\n" + "=" * 100)
    print("FINAL RANKING")
    print("=" * 100)
    readable_ranking = pd.DataFrame({
        "อันดับ": results_df["Rank"],
        "Ticker": results_df["Ticker"],
        "ราคา ($)": results_df["Current_Price"].map(lambda x: fmt_money(x)),
        "คะแนน (/10)": results_df["Total_Score"].map(lambda x: fmt(x)),
        "ข้อมูลครบ (%)": results_df["Data_Confidence"].map(lambda x: fmt(x, 1, True)),
        "รายได้ YoY (%)": results_df["Revenue_Growth"].map(lambda x: fmt(x, 100, True)),
        "ROIC-WACC (pp)": results_df["ROIC_WACC_Spread"].map(lambda x: fmt(x, 100, True)),
        "FCF Yield (%)": results_df["FCF_Yield"].map(lambda x: fmt(x, 100, True)),
        "Upside เป้าหมาย (%)": results_df["Target_Upside"].map(lambda x: fmt(x, 100, True)),
        "Options": results_df["Options_Signal"].fillna("N/A"),
        "ผลประเมิน": results_df["Action"],
    })
    print(readable_ranking.to_string(index=False))
else:
    print("\nไม่มีหุ้นที่วิเคราะห์สำเร็จ จะบันทึก ERROR_LOG เพื่อให้ตรวจสาเหตุได้")

if OUTPUT_EXCEL:
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        from openpyxl import Workbook  # noqa: F401 - verifies Excel dependency availability
        with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
            _write_df(writer, _build_readme(), "START_HERE")

            if not results_df.empty:
                summary_df = _build_summary(results_df)
                _write_df(writer, summary_df, "SUMMARY")

                compact_cols = [
                    "Rank", "Ticker", "Company", "Sector", "Current_Price", "Total_Score",
                    "Company_Quality_Score", "Valuation_Score", "Data_Confidence", "Data_Freshness_Status", "Action",
                    "Revenue_Growth", "ROIC_WACC_Spread", "FCF_Yield", "DCF_Bear_Fair_Value", "DCF_Base_Fair_Value",
                    "DCF_Bull_Fair_Value", "DCF_Base_Upside", "DCF_Base_Margin_of_Safety",
                    "PE", "Forward_PE", "Target_Upside", "Beta", "Annualized_Volatility",
                    "Max_Drawdown", "Options_Signal", "Options_Score", "Options_Data_Confidence",
                    "Options_Near_Expiration", "Options_Near_DTE", "Options_Near_PCR_OI",
                    "Options_Near_Expected_Move_Pct"
                ]
                compact_cols = [c for c in compact_cols if c in results_df.columns]
                _write_df(writer, results_df[compact_cols].copy(), "FINAL_RANKING")
                _write_df(writer, results_df.copy(), "FUNDAMENTAL_DETAILS")

                # Store one factor per row so Excel filtering is practical.
                positive_rows, negative_rows, quality_rows = [], [], []
                for _, row in results_df.iterrows():
                    ticker_value = row.get("Ticker", "")
                    for factor in str(row.get("Positive_Factors", "") or "").split(" | "):
                        if factor.strip():
                            positive_rows.append({"Ticker": ticker_value, "Positive_Factor": factor.strip()})
                    for factor in str(row.get("Negative_Factors", "") or "").split(" | "):
                        if factor.strip():
                            negative_rows.append({"Ticker": ticker_value, "Negative_Factor": factor.strip()})
                    for warning in str(row.get("Data_Quality_Warnings", "") or "").split(" | "):
                        if warning.strip():
                            quality_rows.append({"Ticker": ticker_value, "Data_Quality_Warning": warning.strip()})
                _write_df(writer, pd.DataFrame(positive_rows, columns=["Ticker", "Positive_Factor"]), "POSITIVE_FACTORS")
                _write_df(writer, pd.DataFrame(negative_rows, columns=["Ticker", "Negative_Factor"]), "NEGATIVE_FACTORS")
                _write_df(writer, pd.DataFrame(quality_rows, columns=["Ticker", "Data_Quality_Warning"]), "DATA_QUALITY")

                if historical_tables:
                    _write_df(writer, pd.concat(historical_tables, ignore_index=True), "HISTORICAL_FINANCIALS")
                if insider_tables:
                    _write_df(writer, pd.concat(insider_tables, ignore_index=True), "INSIDER_6M")
                if institutional_tables:
                    _write_df(writer, pd.concat(institutional_tables, ignore_index=True), "INSTITUTIONAL")
                if options_summary_tables:
                    _write_df(writer, pd.concat(options_summary_tables, ignore_index=True), "OPTIONS_SUMMARY")
                if options_expiry_tables:
                    _write_df(writer, pd.concat(options_expiry_tables, ignore_index=True), "OPTIONS_BY_EXPIRY")
                if options_chain_tables:
                    _write_df(writer, pd.concat(options_chain_tables, ignore_index=True), "OPTIONS_CHAIN")
                if options_value_tables:
                    all_options_value_df = pd.concat(options_value_tables, ignore_index=True)
                    _write_df(writer, all_options_value_df, "OPTIONS_VALUE_RANKING")
                    call_ranking_df = all_options_value_df[all_options_value_df["Option_Type"].astype(str).str.upper() == "CALL"].copy()
                    put_ranking_df = all_options_value_df[all_options_value_df["Option_Type"].astype(str).str.upper() == "PUT"].copy()
                    if not call_ranking_df.empty:
                        _write_df(writer, call_ranking_df, "OPTIONS_CALL_RANKING")
                    if not put_ranking_df.empty:
                        _write_df(writer, put_ranking_df, "OPTIONS_PUT_RANKING")
                if options_spread_tables:
                    all_options_spread_df = pd.concat(options_spread_tables, ignore_index=True)
                    _write_df(writer, all_options_spread_df, "OPTIONS_DEBIT_SPREADS")
                    call_spreads_df = all_options_spread_df[all_options_spread_df["Strategy"].astype(str) == "CALL_DEBIT_SPREAD"].copy()
                    put_spreads_df = all_options_spread_df[all_options_spread_df["Strategy"].astype(str) == "PUT_DEBIT_SPREAD"].copy()
                    if not call_spreads_df.empty:
                        _write_df(writer, call_spreads_df, "OPTIONS_CALL_SPREADS")
                    if not put_spreads_df.empty:
                        _write_df(writer, put_spreads_df, "OPTIONS_PUT_SPREADS")
                if options_call_put_comparison_tables:
                    _write_df(writer, pd.concat(options_call_put_comparison_tables, ignore_index=True), "OPTIONS_CALL_PUT_COMPARE")
            else:
                _write_df(writer, pd.DataFrame(columns=["Ticker", "Company", "Total_Score", "Data_Confidence", "Action"]), "SUMMARY")
                _write_df(writer, pd.DataFrame(columns=["Ticker", "Company", "Total_Score", "Data_Confidence", "Action"]), "FINAL_RANKING")

            if options_warning_tables:
                _write_df(writer, pd.concat(options_warning_tables, ignore_index=True), "OPTIONS_WARNINGS")

            if peer_comparison_df is not None and not peer_comparison_df.empty:
                _write_df(writer, peer_comparison_df, "PEER_COMPARISON")
            if peer_snapshot_df is not None and not peer_snapshot_df.empty:
                _write_df(writer, peer_snapshot_df, "PEER_SNAPSHOTS")
            if backtest_summary_df is not None and not backtest_summary_df.empty:
                _write_df(writer, backtest_summary_df, "BACKTEST_SUMMARY")
            if backtest_daily_df is not None and not backtest_daily_df.empty:
                _write_df(writer, backtest_daily_df, "BACKTEST_DAILY")

            errors_df = pd.DataFrame(run_issues, columns=["Ticker", "Stage", "Issue"])
            if errors_df.empty:
                errors_df = pd.DataFrame([{"Ticker": "", "Stage": "INFO", "Issue": "ไม่มีข้อผิดพลาดระดับหุ้นที่บันทึกได้"}])
            _write_df(writer, errors_df, "ERROR_LOG")

            settings = pd.DataFrame([
                ["Run_Time_Local", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
                ["Engine_Version", ENGINE_VERSION],
                ["Code_Fix_Note", "v7.1 retry/backoff + provenance/freshness; v7.2 DCF; v7.3 sector scores and peers; v7.4 tests/backtest"],
                ["Output_Directory", str(OUTPUT_DIR)],
                ["Output_File", str(OUTPUT_FILE)],
                ["Include_Ownership_Details", INCLUDE_OWNERSHIP_DETAILS],
                ["Tickers", ", ".join(TICKERS)],
                ["yfinance_Version", getattr(yf, "__version__", "unknown")],
                ["Risk_Free_Rate", risk_free_rate],
                ["Risk_Free_Source", rf_source],
                ["Market_Return_Proxy", market_return],
                ["Market_Return_Source", market_source],
                ["Market_Ticker", MARKET_TICKER],
                ["Try_Intraday", TRY_INTRADAY],
                ["Price_History_Period", PRICE_HISTORY_PERIOD],
                ["Enable_Options_Analysis", ENABLE_OPTIONS_ANALYSIS],
                ["Options_Max_Expirations", OPTIONS_MAX_EXPIRATIONS],
                ["Options_Max_DTE", OPTIONS_MAX_DTE],
                ["Options_Target_DTEs", ",".join(map(str, OPTIONS_TARGET_DTES))],
                ["Options_Contract_Multiplier", OPTIONS_CONTRACT_MULTIPLIER],
                ["Fundamental_Score_Weights", str(WEIGHTS)],
                ["Buy_Score_Threshold", BUY_SCORE],
                ["Hold_Score_Threshold", HOLD_SCORE],
                ["Reduce_Score_Threshold", REDUCE_SCORE],
                ["Min_Target_Upside_For_Buy", MIN_TARGET_UPSIDE_FOR_BUY],
                ["Min_ROIC_Spread_For_Buy", MIN_ROIC_SPREAD_FOR_BUY],
                ["Min_Data_Confidence", MIN_DATA_CONFIDENCE],
                ["Options_IV_Model", "Black-Scholes; Yahoo IV preferred, implied volatility inversion fallback"],
                ["Options_Max_Pain_Note", "Descriptive statistic based on open interest; not a reliable standalone price forecast."],
                ["Options_Gamma_Note", "OI-based exposure proxy; does not identify dealer net gamma because position side is unknown."],
                ["Options_Signal_Note", "Options signal is context only and is not added to Fundamental Total Score."],
                ["Options_Value_Score_Note", "Heuristic relative-value ranking; not expected return, backtest, or automatic trade recommendation."],
                ["Options_Probability_Note", "Profit probability is a Black-Scholes risk-neutral estimate, not a real-world forecast."],
                ["Options_Entry_Price_Note", "Uses Ask for long legs and Bid for short legs where possible; fallbacks may not be executable."],
                ["Options_Return_Units_Note", "In OPTIONS_VALUE_RANKING and OPTIONS_DEBIT_SPREADS, columns ending in _% often store percentage points (25 means 25%)."],
                ["Options_Percent_Units_Note", "Some OPTIONS_BY_EXPIRY / OPTIONS_SUMMARY percent-like fields store decimal ratios (0.25 means 25%)."],
                ["Growth_Rate_Note", "Growth rate returns N/A if prior-period value is zero or negative to avoid misleading percentage changes."],
                ["BUY_Gate_Note", "BUY requires sufficient confidence, target upside >= threshold, and ROIC-WACC spread >= threshold; missing gate data does not pass."],
                ["Backtest_Limitation", "Historical backtest runs only with user-supplied Date,Ticker,Signal CSV; signals must be based on point-in-time data. Yahoo current fundamentals are not historical point-in-time snapshots."],
                ["Backtest_Signals_CSV", BACKTEST_SIGNALS_CSV or "Disabled"],
                ["Backtest_Signal_Timing", "Signal at date t close is applied starting next trading bar; no same-close look-ahead"],
                ["Backtest_Costs", "No fees, slippage, taxes, borrowing costs, or market impact included"],
                ["Data_Retry_Attempts", DATA_RETRY_ATTEMPTS],
                ["Data_Retry_Base_Seconds", DATA_RETRY_BASE_SECONDS],
                ["Max_Quote_Age_Days", MAX_QUOTE_AGE_DAYS],
                ["Max_Statement_Age_Days", MAX_STATEMENT_AGE_DAYS],
                ["Peer_Comparison_Enabled", ENABLE_PEER_COMPARISON],
                ["Peer_Comparison_Note", "Explicit mappings preferred; sector fallback peers are broad and may not be direct competitors."],
                ["DCF_Note", "Simplified FCF-based five-year DCF discounted at WACC; revenue growth is used as an FCF-growth proxy. Values unavailable for non-positive/missing FCF or missing shares/debt/cash; scenarios are heuristics, not forecasts."],
                ["Score_Split_Note", "Company_Quality_Score is growth/profitability/financial health. Total_Score/Investment_Score blends quality 70% and valuation 30%."],
                ["F_Score_Note", "Piotroski F-Score is shown only when all 9 criteria are available; missing criteria are not treated as failures."],
                ["Statement_Freshness_Note", "Statement age is based on the newest annual income-statement column Yahoo Finance returns; >500 days adds a data-quality warning."],
                ["Output_Path_Note", "Default output directory is the ผลลัพธ์ folder beside this script; override with FUNDAMENTAL_OUTPUT_DIR."],
            ], columns=["Setting", "Value"])
            _write_df(writer, settings, "SETTINGS")
            _format_workbook(writer)

        print(f"\nสร้าง Excel แล้ว: {OUTPUT_FILE}")
    except Exception as exc:
        print(f"\nไม่สามารถสร้าง Excel: {type(exc).__name__}: {exc}")

else:
    print("\nOUTPUT_EXCEL=False จึงข้ามการสร้างไฟล์ Excel")
print(f"\nโฟลเดอร์ผลลัพธ์: {OUTPUT_DIR}")
print("จบการวิเคราะห์")
