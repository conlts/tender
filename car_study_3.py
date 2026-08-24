#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
國統（8936）政府採購事件研究 v10
- 大盤市場模型 / Peer EW 模型（逐日 skipna 平均，改善樣本損耗）
- 成交量：self_ATV + market-adjusted AV（Volume Market Model）
- v8 新增：
  1) 事件日限定為「決標日」「開標日」兩種（不再跑公開招標/無法決標）
  2) 決標金額分組：a.不分組 b.三分位數 c.佔年營收>5% 一組 / 其餘一組
  3) 年營收另建快取，避免重複抓取 FinMind 月營收
  4) 事件窗口修正為 [-1,+1] 與 [-30,+30]（原版本 label/tuple 對不上）
- v9 新增：
  5) 開標日期缺漏（PCC 未揭露或當場開標即決標）時，直接以決標日期補值，
     不再因開標日期空白而使該筆標案從「開標日」事件研究中消失
  6) 事件窗口改為 [-1,+1] 與 [-5,+5]，聚焦短窗口比較決標日 vs 開標日效果
- v10 新增：
  7) FinMind 日資料與月營收採邊界增量更新；已有日期不重複請求，並保留快取 metadata
  8) 標案金額改用目標公司實際得標金額，無法辨識時不拿總決標金額冒充
  9) 新增履約年數、年化得標額、前一年度營收占比、歷史三年得標強度等可解釋因子
- 無 matplotlib/PNG 輸出（純 Excel + CSV）

FinMind 快取：
  finmind_price_cache.csv   收盤價（含 TAIEX）
  finmind_volume_cache.csv  成交股數（Trading_Volume，單位：股）
  finmind_mktVol_cache.csv  TAIEX 市場成交股數加總（另外抓）
  finmind_revenue_cache.csv 年營收（月營收加總，避免重複抓取）
  finmind_cache_metadata.json 請求區間、最後更新時間與 schema 版本
"""

import json
import logging
import os
import re
import requests
import pandas as pd
import numpy as np
from scipy import stats
from pathlib import Path
import time
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import warnings
warnings.filterwarnings("ignore")

# ==================================================================
# 使用者設定
# ==================================================================
FINMIND_TOKEN = os.getenv("FINMIND_TOKEN", "")  # finmindtrade.com 免費註冊取得

TARGET_CODE = "8936"
MARKET_CODE = "TAIEX"

PEER_GROUP = {
    "6624": "萬年清",
    "8473": "山林水",
    "1535": "中宇",
    "1516": "川飛",
    "1517": "利奇",
    "8940": "新連",
}

assert isinstance(PEER_GROUP, dict), "PEER_GROUP 型別錯誤"
assert isinstance(PEER_GROUP, dict) and len(PEER_GROUP) >= 2, "至少需要 2 支 peer"

EST_START = -130
EST_END = -11
BETA_MIN = -3.0
BETA_MAX = 5.0
MIN_EST_DAYS = 60

assert isinstance(EST_START, int), f"EST_START 型別錯誤：{type(EST_START)}"
assert isinstance(EST_END, int), f"EST_END 型別錯誤：{type(EST_END)}"

# v8：修正原本標籤與 tuple 對不上的問題（原本 "[-5,+5]" 卻是 (-30,30)）
EVENT_WINDOWS = {
    "[-1,+1]":   (-1, 1),
    "[-5,+5]": (-5, 5),
}

# v8：只分析「決標日」「開標日」兩種事件（不跑公開招標公告 / 無法決標公告）
TARGET_EVENT_BASE = ["決標日", "開標日"]

# 輸入：v7 決標 Excel（含開標日期欄位）
CSV_PATH = Path("./pcc_output/國統國際_採購記錄_v8.xlsx")
CSV_SHEET = "決標公告"

OUT_DIR = Path("./car_output")
OUT_DIR.mkdir(exist_ok=True)

PRICE_START = "2002-01-01"
PRICE_END = "2026-12-31"

PRICE_CACHE = OUT_DIR / "finmind_price_cache.csv"
VOLUME_CACHE = OUT_DIR / "finmind_volume_cache.csv"
MKTVOL_CACHE = OUT_DIR / "finmind_mktVol_cache.csv"
REVENUE_CACHE = OUT_DIR / "finmind_revenue_cache.csv"
CACHE_META_PATH = OUT_DIR / "finmind_cache_metadata.json"
USE_CACHE = True

# 金額分組門檻（目標公司實際得標金額／決標前一年度營收）
REVENUE_PCT_THRESHOLD = 0.05

# 只使用事件日前已知的完整年度，避免將同年度尚未公告的營收帶入事件研究。
HISTORICAL_AWARD_YEARS = 3

# 使用者指定的履約期間口徑。36 個月依指定採 2.5 年，不自行改成 3 年。
CONTRACT_MONTHS_TO_YEARS = {18: 1.5, 36: 2.5}
DEFAULT_CONTRACT_YEARS = 1.0

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
LOGGER = logging.getLogger("car_study_3")

# ==================================================================
# Excel 樣式常數
# ==================================================================
YELLOW_FILL = PatternFill(start_color="FFFDE7", end_color="FFFDE7", fill_type="solid")
GREEN_FILL = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
BLUE_FILL = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
RED_FILL = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
PURPLE_FILL = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")
HEADER_GREEN = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
HEADER_AMBER = PatternFill(start_color="F57F17", end_color="F57F17", fill_type="solid")
HEADER_BLUE = PatternFill(start_color="0D47A1", end_color="0D47A1", fill_type="solid")
HEADER_RED = PatternFill(start_color="B71C1C", end_color="B71C1C", fill_type="solid")
HEADER_TEAL = PatternFill(start_color="004D40", end_color="004D40", fill_type="solid")
HEADER_PURPLE = PatternFill(start_color="6A1B9A", end_color="6A1B9A", fill_type="solid")

# ==================================================================
# FinMind 資料抓取
# ==================================================================
FINMIND_URL = "https://api.finmindtrade.com/api/v4/data"


def _fm_get_raw(stock_id, start, end, dataset="TaiwanStockPrice", retries=3):
    """取得 FinMind 原始資料；失敗時回傳空表並保留可追蹤訊息。"""

    params = {
        "dataset": dataset,
        "data_id": stock_id,
        "start_date": start,
        "end_date": end,
    }
    if FINMIND_TOKEN:
        params["token"] = FINMIND_TOKEN

    for attempt in range(retries + 1):
        try:
            response = requests.get(FINMIND_URL, params=params, timeout=30)
            response.raise_for_status()
            payload = response.json()
            if payload.get("status") != 200:
                message = str(payload.get("msg", "未知 API 錯誤"))
                limited = "超過" in message or "limit" in message.lower() or response.status_code == 429
                if limited and attempt < retries:
                    wait = min(120, 5 * (2 ** attempt))
                    LOGGER.warning("%s %s 限流，%s 秒後重試（%s/%s）", dataset, stock_id, wait, attempt + 1, retries)
                    time.sleep(wait)
                    continue
                LOGGER.error("FinMind %s %s 錯誤：%s", dataset, stock_id, message)
                return pd.DataFrame()

            rows = payload.get("data", [])
            if not rows:
                LOGGER.warning("FinMind %s %s 無資料（%s~%s）", dataset, stock_id, start, end)
                return pd.DataFrame()
            frame = pd.DataFrame(rows)
            if "date" not in frame.columns:
                LOGGER.error("FinMind %s %s 缺少 date 欄位", dataset, stock_id)
                return pd.DataFrame()
            frame["date"] = pd.to_datetime(frame["date"], errors="coerce")
            frame = frame.dropna(subset=["date"]).set_index("date").sort_index()
            _save_raw_cache(frame, dataset, stock_id)
            return frame
        except (requests.RequestException, ValueError) as exc:
            status_code = getattr(getattr(exc, "response", None), "status_code", None)
            if attempt < retries:
                retry_after = getattr(getattr(exc, "response", None), "headers", {}).get("Retry-After")
                try:
                    wait = int(retry_after) if retry_after else min(300, 10 * (2 ** attempt))
                except (TypeError, ValueError):
                    wait = min(300, 10 * (2 ** attempt))
                LOGGER.warning("FinMind %s %s 請求失敗（HTTP %s），%s 秒後重試：%s", dataset, stock_id, status_code or "?", wait, exc)
                time.sleep(wait)
            else:
                LOGGER.error("FinMind %s %s 失敗：%s", dataset, stock_id, exc)
                return pd.DataFrame()

    return pd.DataFrame()


RAW_FINMIND_DIR = OUT_DIR / "finmind_raw"
RAW_FINMIND_DIR.mkdir(parents=True, exist_ok=True)
CACHE_SCHEMA_VERSION = 2


def _safe_cache_name(value):
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(value))


def _update_cache_metadata(path, label, dataset, start, end, rows, status="ok"):
    metadata = {}
    if CACHE_META_PATH.exists():
        try:
            metadata = json.loads(CACHE_META_PATH.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            metadata = {}
    metadata.setdefault("schema_version", CACHE_SCHEMA_VERSION)
    metadata.setdefault("caches", {})
    metadata["caches"][path.name] = {
        "label": label,
        "dataset": dataset,
        "requested_start": str(start),
        "requested_end": str(end),
        "last_updated": datetime.now().isoformat(timespec="seconds"),
        "rows_received": int(rows),
        "status": status,
    }
    CACHE_META_PATH.write_text(
        json.dumps(metadata, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _save_csv_cache(df, path, label="", dataset=""):
    """以暫存檔原子寫入，避免中斷造成快取半檔。"""

    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    df.sort_index().to_csv(temporary, encoding="utf-8-sig")
    temporary.replace(path)
    _update_cache_metadata(path, label, dataset, df.index.min(), df.index.max(), len(df))
    print(f"    💾 {label}快取：{path.name} ({df.shape[0]} 列 x {df.shape[1]} 欄)")


def _load_csv_cache(path, label=""):
    if not path.exists():
        return pd.DataFrame()
    try:
        df = pd.read_csv(path, index_col=0, encoding="utf-8-sig")
        df.index = pd.to_datetime(df.index, errors="coerce")
        df = df[~df.index.isna()]
        df = df.apply(pd.to_numeric, errors="coerce")
        df = df[~df.index.duplicated(keep="last")].sort_index()
        if df.empty:
            return pd.DataFrame()
        print(f"    📦 {label}快取：{path.name}, {df.shape[0]} 列 x {df.shape[1]} 欄 "
              f"({df.index.min().date()}~{df.index.max().date()})")
        return df
    except (OSError, ValueError, TypeError) as exc:
        LOGGER.warning("%s 快取讀取失敗：%s", label, exc)
        return pd.DataFrame()


def _save_raw_cache(frame, dataset, stock_id):
    """保存 FinMind 原始欄位；同一日期以最新回應覆蓋，避免重複列。"""

    if frame.empty:
        return
    path = RAW_FINMIND_DIR / f"{_safe_cache_name(dataset)}_{_safe_cache_name(stock_id)}.csv"
    raw = frame.reset_index()
    raw["date"] = pd.to_datetime(raw["date"], errors="coerce")
    raw = raw.dropna(subset=["date"])
    if path.exists():
        try:
            old = pd.read_csv(path, encoding="utf-8-sig")
            old["date"] = pd.to_datetime(old["date"], errors="coerce")
            raw = pd.concat([old, raw], ignore_index=True, sort=False)
        except (OSError, ValueError):
            pass
    raw = raw.dropna(subset=["date"]).drop_duplicates(subset=["date"], keep="last").sort_values("date")
    temporary = path.with_suffix(path.suffix + ".tmp")
    raw.to_csv(temporary, index=False, encoding="utf-8-sig")
    temporary.replace(path)
    _update_cache_metadata(path, "FinMind 原始資料", dataset, raw["date"].min(), raw["date"].max(), len(raw))


def _load_raw_cache(dataset, stock_id):
    path = RAW_FINMIND_DIR / f"{_safe_cache_name(dataset)}_{_safe_cache_name(stock_id)}.csv"
    if not path.exists() or not USE_CACHE:
        return pd.DataFrame()
    try:
        raw = pd.read_csv(path, encoding="utf-8-sig")
        raw["date"] = pd.to_datetime(raw["date"], errors="coerce")
        raw = raw.dropna(subset=["date"]).drop_duplicates("date", keep="last")
        return raw.sort_values("date")
    except (OSError, ValueError, TypeError) as exc:
        LOGGER.warning("原始快取讀取失敗（%s/%s）：%s", dataset, stock_id, exc)
        return pd.DataFrame()


def _series_from_cache(cached, code):
    if code not in cached.columns:
        return pd.Series(dtype=float, name=code)
    return pd.to_numeric(cached[code], errors="coerce").dropna().sort_index()


def _fetch_series_range(code, start, end, field, dataset, label):
    if pd.Timestamp(start) > pd.Timestamp(end):
        return pd.Series(dtype=float, name=code)
    raw = _fm_get_raw(
        code,
        pd.Timestamp(start).strftime("%Y-%m-%d"),
        pd.Timestamp(end).strftime("%Y-%m-%d"),
        dataset=dataset,
    )
    if raw.empty or field not in raw.columns:
        return pd.Series(dtype=float, name=code)
    series = pd.to_numeric(raw[field], errors="coerce").dropna().rename(code)
    LOGGER.info("FinMind %s %s：%s~%s，取得 %s 列", label, code, start, end, len(series))
    return series


def _build_or_update(codes, start, end, cache_path, field, label, dataset="TaiwanStockPrice"):
    """只請求各股票快取缺少的前段或後段日期，並以日期去重合併。"""

    start_ts, end_ts = pd.Timestamp(start), pd.Timestamp(end)
    cached = _load_csv_cache(cache_path, label) if USE_CACHE else pd.DataFrame()
    all_frames = {code: _series_from_cache(cached, code) for code in codes}
    changed = False

    for code in codes:
        series = all_frames[code]
        if series.empty:
            LOGGER.info("FinMind %s 全量：%s（%s~%s）", label, code, start_ts.date(), end_ts.date())
            fetched = _fetch_series_range(code, start_ts, end_ts, field, dataset, label)
            if not fetched.empty:
                all_frames[code] = fetched
                changed = True
            time.sleep(0.35)
            continue

        first_valid, last_valid = series.index.min(), series.index.max()
        ranges = []
        if first_valid > start_ts:
            ranges.append((start_ts, first_valid - pd.Timedelta(days=1)))
        if last_valid < end_ts:
            ranges.append((last_valid + pd.Timedelta(days=1), end_ts))
        for fetch_start, fetch_end in ranges:
            LOGGER.info("FinMind %s 增量：%s（%s~%s）", label, code, fetch_start.date(), fetch_end.date())
            fetched = _fetch_series_range(code, fetch_start, fetch_end, field, dataset, label)
            if not fetched.empty:
                series = pd.concat([series, fetched]).sort_index()
                series = series[~series.index.duplicated(keep="last")]
                all_frames[code] = series
                changed = True
            time.sleep(0.35)

    available = {code: series for code, series in all_frames.items() if not series.empty}
    if not available and cached.empty:
        raise RuntimeError(f"{label} 所有股票下載失敗，請確認 token 或網路")

    if available:
        combined = pd.concat(available.values(), axis=1).sort_index()
        if not cached.empty:
            for column in cached.columns:
                if column not in combined.columns:
                    combined[column] = cached[column]
            combined = combined.sort_index()
        if USE_CACHE and changed:
            _save_csv_cache(combined, cache_path, label, dataset)
    else:
        combined = cached

    columns = [code for code in codes if code in combined.columns]
    result = combined.loc[start_ts:end_ts, columns].sort_index()
    LOGGER.info("%s 矩陣：%s 交易日 x %s 支", label, result.shape[0], result.shape[1])
    return result


def load_prices(codes, start, end):
    return _build_or_update(codes, start, end, PRICE_CACHE, "close", "收盤價")


def load_volumes(codes, start, end):
    """
    成交量快取。
    注意：Trading_Volume 為「成交股數」（shares traded），非成交金額。
    TAIEX 在 TaiwanStockPrice 無此欄，故排除；
    市場總量請改用 load_market_volume()。
    """
    stock_codes = [c for c in codes if c != MARKET_CODE]
    return _build_or_update(stock_codes, start, end, VOLUME_CACHE, "Trading_Volume", "成交量(股)")


def load_market_volume(start, end):
    """載入 TAIEX 市場總成交股數，和個股資料使用相同的增量快取機制。"""

    # 相容舊版快取欄名 `mkt_vol`，轉成通用框架使用的 `TAIEX`。
    legacy = _load_csv_cache(MKTVOL_CACHE, "市場總量") if USE_CACHE else pd.DataFrame()
    if "mkt_vol" in legacy.columns and MARKET_CODE not in legacy.columns:
        legacy = legacy.rename(columns={"mkt_vol": MARKET_CODE})
        _save_csv_cache(legacy, MKTVOL_CACHE, "市場總量", "TaiwanStockPrice")

    try:
        frame = _build_or_update(
            [MARKET_CODE], start, end, MKTVOL_CACHE,
            "Trading_Volume", "市場總量", dataset="TaiwanStockPrice"
        )
    except RuntimeError:
        LOGGER.warning("無法取得市場總量；Volume Market Model 將降回 self_ATV")
        return pd.Series(dtype=float, name="mkt_vol")
    return frame[MARKET_CODE].rename("mkt_vol") if MARKET_CODE in frame else pd.Series(dtype=float, name="mkt_vol")


def _load_revenue_cache():
    if not REVENUE_CACHE.exists() or not USE_CACHE:
        return pd.DataFrame(columns=["year", "revenue"])
    try:
        cached = pd.read_csv(REVENUE_CACHE, encoding="utf-8-sig")
        cached["year"] = pd.to_numeric(cached["year"], errors="coerce")
        cached["revenue"] = pd.to_numeric(cached["revenue"], errors="coerce")
        cached = cached.dropna(subset=["year", "revenue"])
        cached["year"] = cached["year"].astype(int)
        return cached.drop_duplicates("year", keep="last").sort_values("year")
    except (OSError, ValueError, TypeError) as exc:
        LOGGER.warning("年營收快取讀取失敗：%s", exc)
        return pd.DataFrame(columns=["year", "revenue"])


def _consecutive_ranges(years):
    """將缺少年度整理成連續區間，避免為每一年各發一次請求。"""

    values = sorted(set(int(year) for year in years))
    if not values:
        return []
    ranges = []
    start = previous = values[0]
    for value in values[1:]:
        if value != previous + 1:
            ranges.append((start, previous))
            start = value
        previous = value
    ranges.append((start, previous))
    return ranges


def _save_revenue_cache(frame):
    frame = frame[["year", "revenue"]].copy()
    frame = frame.drop_duplicates("year", keep="last").sort_values("year")
    temporary = REVENUE_CACHE.with_suffix(REVENUE_CACHE.suffix + ".tmp")
    frame.to_csv(temporary, index=False, encoding="utf-8-sig")
    temporary.replace(REVENUE_CACHE)
    if not frame.empty:
        _update_cache_metadata(
            REVENUE_CACHE, "年營收（月營收加總）", "TaiwanStockMonthRevenue",
            frame["year"].min(), frame["year"].max(), len(frame)
        )


def load_annual_revenue(stock_id, start_year, end_year):
    """取得年營收；先重建本地原始月資料，再只抓缺少的年度。"""

    cached = _load_revenue_cache()
    raw_cached = _load_raw_cache("TaiwanStockMonthRevenue", stock_id)
    if not raw_cached.empty and "revenue" in raw_cached.columns:
        raw_cached["revenue"] = pd.to_numeric(raw_cached["revenue"], errors="coerce")
        local_annual = (
            raw_cached.dropna(subset=["revenue"])
            .assign(year=lambda frame: frame["date"].dt.year)
            .groupby("year", as_index=False)["revenue"]
            .sum()
        )
        cached = pd.concat([cached, local_annual], ignore_index=True)
        cached = cached.drop_duplicates("year", keep="last").sort_values("year")
        if USE_CACHE:
            _save_revenue_cache(cached)

    cached_years = set(cached["year"])
    missing_years = [year for year in range(start_year, end_year + 1) if year not in cached_years]

    for range_start, range_end in _consecutive_ranges(missing_years):
        LOGGER.info("FinMind 年營收增量：%s（%s~%s）", stock_id, range_start, range_end)
        raw = _fm_get_raw(
            stock_id,
            f"{range_start}-01-01",
            f"{range_end}-12-31",
            dataset="TaiwanStockMonthRevenue",
        )
        if raw.empty or "revenue" not in raw.columns:
            continue
        monthly = raw.reset_index()
        monthly["year"] = monthly["date"].dt.year
        annual = (
            monthly.groupby("year", as_index=False)["revenue"]
            .sum()
            .assign(year=lambda frame: frame["year"].astype(int))
        )
        cached = pd.concat([cached, annual], ignore_index=True)
        cached = cached.drop_duplicates("year", keep="last").sort_values("year")
        if USE_CACHE:
            _save_revenue_cache(cached)

    result = cached[cached["year"].between(start_year, end_year)].set_index("year")["revenue"]
    if result.empty:
        LOGGER.warning("沒有可用年營收資料（%s~%s）", start_year, end_year)
    else:
        LOGGER.info("年營收矩陣：%s~%s，共 %s 年", result.index.min(), result.index.max(), len(result))
    return result


# ==================================================================
# 報酬率 / 估計期
# ==================================================================
def compute_log_returns(prices):
    return np.log(prices / prices.shift(1)).dropna(how="all")


def _offset(idx, base, n):
    future = idx[idx >= base]
    if len(future) == 0:
        return None
    pos = idx.get_loc(future[0]) + n
    return idx[pos] if 0 <= pos < len(idx) else None


def _t_col(t):
    return "t" + ("+" if t >= 0 else "") + str(t)


def estimate_ols(r_stock, r_bench, event_date):
    idx = r_stock.index
    s = _offset(idx, event_date, EST_START)
    e = _offset(idx, event_date, EST_END)
    if s is None or e is None:
        return None
    mask = (idx >= s) & (idx <= e)
    rs = r_stock.loc[mask]
    rb = r_bench.reindex(rs.index).dropna()
    rs = rs.reindex(rb.index)
    if len(rs) < MIN_EST_DAYS:
        return None
    slope, intercept, *_ = stats.linregress(rb.values, rs.values)
    if not (BETA_MIN <= slope <= BETA_MAX):
        return None
    return float(intercept), float(slope)


def compute_ar_window(r_stock, r_bench, event_date, alpha, beta, window):
    idx = r_stock.index
    ws = _offset(idx, event_date, window[0])
    we = _offset(idx, event_date, window[1])
    if ws is None or we is None:
        return None
    mask = (idx >= ws) & (idx <= we)
    rs = r_stock.loc[mask]
    rb = r_bench.reindex(rs.index).dropna()
    rs = rs.reindex(rb.index)
    ar = rs - (alpha + beta * rb)
    t0 = idx[idx >= event_date]
    if len(t0) == 0:
        return None
    t0_pos = idx.get_loc(t0[0])
    ar.index = [idx.get_loc(d) - t0_pos for d in ar.index]
    return ar


def run_event_study(r_stock, r_bench, dates, window, tag):
    w_range = range(window[0], window[1] + 1)
    records = []
    for edate in dates:
        p = estimate_ols(r_stock, r_bench, edate)
        if p is None:
            print(f"    ⚠ [{tag}] {edate.date()} 估計期不足或 beta 異常，跳過")
            continue
        alpha, beta = p
        ar = compute_ar_window(r_stock, r_bench, edate, alpha, beta, window)
        if ar is None:
            print(f"    ⚠ [{tag}] {edate.date()} 事件窗口超出範圍，跳過")
            continue
        row = {"event_date": edate, "alpha": round(alpha, 6), "beta": round(beta, 4)}
        for t in w_range:
            row[_t_col(t)] = ar.get(t, np.nan)
        records.append(row)
    df = pd.DataFrame(records)
    print(f"    ✓ [{tag}] 有效 {len(df)}/{len(dates)} 筆")
    return df


def compute_summary(ar_df, window, method, wkey, group, etype):
    if ar_df is None or ar_df.empty:
        return None
    t_cols = [_t_col(t) for t in range(window[0], window[1] + 1)]
    avail = [c for c in t_cols if c in ar_df.columns]
    cars = ar_df[avail].sum(axis=1)
    mean, std, n = cars.mean(), cars.std(ddof=1), len(cars)
    t_stat = mean / (std / np.sqrt(n)) if (std > 0 and n > 1) else np.nan
    p_val = 2 * stats.t.sf(abs(t_stat), df=n - 1) if not np.isnan(t_stat) else np.nan
    sig = ("***" if p_val < 0.01 else "**" if p_val < 0.05
           else "*" if p_val < 0.10 else "")
    aar = ar_df[avail].mean(skipna=True)
    return {
        "event_type": etype, "group": group,
        "method": method, "window": wkey,
        "n_events": n,
        "CAR_mean(%)": round(mean * 100, 4),
        "CAR_std(%)": round(std * 100, 4),
        "t_stat": round(t_stat, 4) if not np.isnan(t_stat) else np.nan,
        "p_value": round(p_val, 4) if not np.isnan(p_val) else np.nan,
        "sig": sig,
        "aar": aar, "car": aar.cumsum(), "cars": cars,
    }


# ==================================================================
# 成交量異常（self_ATV + Volume Market Model AV）
# ==================================================================
def compute_volume_abnormal(vol_series, event_dates, window, mkt_vol=None, est_days=60):
    """
    同時計算兩組指標：
    self_ATV(t)  = V(t) / mean_V(估計期)                      ← 個股自身均量基準
    market_AV(t) = log1p(V(t)) - (a + b*log1p(Vm(t)))          ← Volume Market Model
                   （僅當 mkt_vol 非空時計算）

    Trading_Volume 欄位單位為「成交股數」，非成交金額。
    """
    idx = vol_series.index
    w_range = range(window[0], window[1] + 1)
    records = []
    has_mkt = mkt_vol is not None and not mkt_vol.empty

    for edate in event_dates:
        t0_arr = idx[idx >= edate]
        if len(t0_arr) == 0:
            continue
        t0_pos = idx.get_loc(t0_arr[0])

        est_s = t0_pos - est_days - abs(window[0])
        est_e = t0_pos + window[0] - 1
        if est_s < 0 or est_e < 0 or est_e <= est_s:
            continue

        est_vol = vol_series.iloc[est_s:est_e]
        mean_v = est_vol.mean()
        if mean_v == 0 or np.isnan(mean_v):
            continue

        alpha_v, beta_v = np.nan, np.nan
        if has_mkt:
            vs_est = np.log1p(vol_series.iloc[est_s:est_e])
            vm_est = np.log1p(mkt_vol.reindex(vs_est.index)).dropna()
            vs_est = vs_est.reindex(vm_est.index)
            if len(vs_est) >= MIN_EST_DAYS:
                sl, ic, *_ = stats.linregress(vm_est.values, vs_est.values)
                alpha_v, beta_v = float(ic), float(sl)

        row = {
            "event_date": edate,
            "mean_vol_est": round(mean_v, 0),
            "vol_beta": round(beta_v, 4) if not np.isnan(beta_v) else np.nan,
        }

        for t in w_range:
            pos = t0_pos + t
            if 0 <= pos < len(idx):
                v_t = vol_series.iloc[pos]
                row[_t_col(t) + "_self"] = round(v_t / mean_v, 4)

                if has_mkt and not np.isnan(alpha_v):
                    vm_t = mkt_vol.reindex([idx[pos]])
                    if not vm_t.empty and not np.isnan(vm_t.iloc[0]):
                        av = (np.log1p(v_t)
                              - (alpha_v + beta_v * np.log1p(vm_t.iloc[0])))
                        row[_t_col(t) + "_mktAV"] = round(float(av), 6)
                    else:
                        row[_t_col(t) + "_mktAV"] = np.nan
                else:
                    row[_t_col(t) + "_mktAV"] = np.nan
            else:
                row[_t_col(t) + "_self"] = np.nan
                row[_t_col(t) + "_mktAV"] = np.nan

        records.append(row)

    return pd.DataFrame(records)


def summarize_volume(vol_df, window, wkey, etype, group):
    """
    對 self_ATV 與 market_AV 各別彙總每個 t 的均值與 t 統計量。
    self_ATV  H0: ATV=1（正常量）
    market_AV H0: AV=0（無異常）
    """
    if vol_df is None or vol_df.empty:
        return None
    rows = []
    for t in range(window[0], window[1] + 1):
        tc = _t_col(t)
        for suffix, h0 in [("_self", 1.0), ("_mktAV", 0.0)]:
            col = tc + suffix
            if col not in vol_df.columns:
                continue
            vals = vol_df[col].dropna()
            n = len(vals)
            if n < 2:
                continue
            mean = vals.mean()
            std = vals.std(ddof=1)
            t_s = (mean - h0) / (std / np.sqrt(n)) if std > 0 else np.nan
            p_v = (2 * stats.t.sf(abs(t_s), df=n - 1)
                   if not np.isnan(t_s) else np.nan)
            sig = ("***" if p_v < 0.01 else "**" if p_v < 0.05
                   else "*" if p_v < 0.10 else "")
            rows.append({
                "event_type": etype, "group": group, "window": wkey,
                "t": t, "metric": suffix.lstrip("_"),
                "mean": round(mean, 6), "std": round(std, 6) if not np.isnan(std) else np.nan,
                "t_stat": round(t_s, 4) if not np.isnan(t_s) else np.nan,
                "p_value": round(p_v, 4) if not np.isnan(p_v) else np.nan,
                "sig": sig, "n": n,
            })
    return pd.DataFrame(rows) if rows else None


# ==================================================================
# Beta 比較（peer betas 逐事件日）
# ==================================================================
def compute_peer_betas(ret_target, ret_market, ret_peers, event_dates):
    records = []
    for edate in event_dates:
        row = {"事件日": edate.date()}
        p8 = estimate_ols(ret_target, ret_market, edate)
        row["8936_alpha"] = round(p8[0], 6) if p8 else np.nan
        row["8936_beta"] = round(p8[1], 4) if p8 else np.nan
        for code, name in PEER_GROUP.items():
            col = f"{code}_{name}_beta"
            if code not in ret_peers:
                row[col] = np.nan
                continue
            rp = ret_peers[code]
            pp = estimate_ols(rp, ret_market, edate)
            row[col] = round(pp[1], 4) if pp else np.nan
        records.append(row)
    return pd.DataFrame(records)


# ==================================================================
# v10：目標公司得標金額與營收影響因子
# ==================================================================
TARGET_NAME_HINTS = ("國統國際", "國統")


def _amount_in_vendor_summary(summary, name_hints=TARGET_NAME_HINTS):
    """從「各廠商決標金額」文字中只取目標公司的金額。"""

    text = str(summary or "")
    for hint in name_hints:
        pattern = rf"{re.escape(hint)}[^；;]*?[：:]\s*([\d,]+(?:\.\d+)?)\s*元?"
        match = re.search(pattern, text)
        if match:
            return float(match.group(1).replace(",", "")), "各廠商決標金額"
    return np.nan, "無法從廠商明細拆分"


def _target_award_amount(row, col_map):
    """只回傳目標公司實際得標金額，不把總決標金額默認當成目標公司金額。"""

    status_col = col_map.get("國統得標")
    status = str(row.get(status_col, "")) if status_col else ""
    winner_col = col_map.get("得標廠商")
    vendor_amount_col = col_map.get("各廠商決標金額")
    target_appears = any(
        hint in str(row.get(column, ""))
        for hint in TARGET_NAME_HINTS
        for column in [winner_col, vendor_amount_col]
        if column
    )
    if status_col and status not in {"是", "Y", "1", "True", "true"}:
        return np.nan, "未得標"
    if not status_col and not target_appears:
        return np.nan, "無法確認目標公司得標"

    target_amount_col = col_map.get("目標公司實際得標金額")
    if target_amount_col:
        existing = pd.to_numeric(row.get(target_amount_col), errors="coerce")
        if pd.notna(existing) and existing > 0:
            return float(existing), "來源檔目標公司實際得標金額"

    if vendor_amount_col:
        amount, basis = _amount_in_vendor_summary(row.get(vendor_amount_col, ""))
        if not np.isnan(amount):
            return amount, basis

    total_col = col_map.get("總決標金額")
    winner_names = str(row.get(winner_col, "")) if winner_col else ""
    total = pd.to_numeric(row.get(total_col, np.nan), errors="coerce") if total_col else np.nan
    if any(hint in winner_names for hint in TARGET_NAME_HINTS) and winner_names.count("；") == 0 and pd.notna(total) and total > 0:
        return float(total), "總決標金額（唯一得標廠商）"
    return np.nan, "得標但缺少目標公司分攤金額"


def _contract_years(row, col_map):
    """依履約起迄日期換算年數；18 個月與 36 個月採使用者指定口徑。"""

    start_col, end_col = col_map.get("履約開始"), col_map.get("履約結束")
    if not start_col or not end_col:
        return DEFAULT_CONTRACT_YEARS, "預設"
    start = pd.to_datetime(row.get(start_col), errors="coerce")
    end = pd.to_datetime(row.get(end_col), errors="coerce")
    if pd.isna(start) or pd.isna(end) or end <= start:
        return DEFAULT_CONTRACT_YEARS, "預設"

    months = (end - start).days / 30.4375
    for target_months, years in CONTRACT_MONTHS_TO_YEARS.items():
        if abs(months - target_months) <= 1.0:
            return years, f"{target_months}個月規則"
    return max(round(months / 12.0, 2), 0.25), "實際起迄日期"


def _recognized_amount_for_year(row, col_map, target_year, amount):
    """以直線履約情境估算指定曆年的收入分攤金額。"""

    if pd.isna(amount) or amount <= 0:
        return np.nan
    date_col = col_map.get("決標日期")
    award_date = pd.to_datetime(row.get(date_col), errors="coerce") if date_col else pd.NaT
    start_col, end_col = col_map.get("履約開始"), col_map.get("履約結束")
    start = pd.to_datetime(row.get(start_col), errors="coerce") if start_col else pd.NaT
    end = pd.to_datetime(row.get(end_col), errors="coerce") if end_col else pd.NaT
    if pd.isna(start):
        start = award_date
    if pd.isna(start):
        return np.nan
    if pd.isna(end) or end <= start:
        duration_years, _ = _contract_years(row, col_map)
        end = start + pd.DateOffset(months=max(int(round(duration_years * 12)), 1))
    total_days = max((end - start).days + 1, 1)
    year_start = pd.Timestamp(year=target_year, month=1, day=1)
    year_end = pd.Timestamp(year=target_year + 1, month=1, day=1) - pd.Timedelta(days=1)
    overlap_start = max(start.normalize(), year_start)
    overlap_end = min(end.normalize(), year_end)
    if overlap_end < overlap_start:
        return 0.0
    return float(amount) * ((overlap_end - overlap_start).days + 1) / total_days


def _historical_award_context(year, annual_awards, annual_revenue):
    """只使用事件日前已完成的年份，建立歷史得標強度及描述性結果。"""

    prior_years = list(range(year - HISTORICAL_AWARD_YEARS, year))
    prior_awards = [float(annual_awards.get(y, 0.0)) for y in prior_years]
    valid_revenue = [float(annual_revenue[y]) for y in prior_years if y in annual_revenue and annual_revenue[y] > 0]
    prior_award_total = sum(prior_awards)
    prior_revenue_total = sum(valid_revenue)
    prior_average_award = prior_award_total / HISTORICAL_AWARD_YEARS
    intensity = prior_award_total / prior_revenue_total if prior_revenue_total > 0 else np.nan

    # 只用 y-3、y-2 的「下一年度」結果，避免 y-1 的下一年度就是事件當年而造成前視。
    historical_growth = []
    for historical_year in range(year - HISTORICAL_AWARD_YEARS, year - 1):
        current = annual_revenue.get(historical_year, np.nan)
        following = annual_revenue.get(historical_year + 1, np.nan)
        had_award = annual_awards.get(historical_year, 0.0) > 0
        if had_award and pd.notna(current) and pd.notna(following) and current > 0:
            historical_growth.append(float(following / current - 1.0))

    return {
        "過去3年得標總額": prior_award_total,
        "過去3年平均年度得標額": prior_average_award,
        "過去3年得標/營收": intensity,
        "過去3年有得標年度數": sum(value > 0 for value in prior_awards),
        "歷史得標後一年營收成長中位數": np.median(historical_growth) if historical_growth else np.nan,
        "歷史得標後一年樣本數": len(historical_growth),
    }


def enrich_award_factors(df_award, col_map, annual_revenue):
    """為每筆決標資料加入目標公司金額、履約期間與歷史營收情境因子。"""

    df = df_award.copy()
    date_col = col_map.get("決標日期")
    if not date_col:
        return df
    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df["_決標年份"] = df[date_col].dt.year
    df["決標年份"] = df["_決標年份"]

    extracted = df.apply(lambda row: _target_award_amount(row, col_map), axis=1)
    df["目標公司實際得標金額"] = extracted.map(lambda value: value[0])
    df["得標金額依據"] = extracted.map(lambda value: value[1])
    duration = df.apply(lambda row: _contract_years(row, col_map), axis=1)
    df["履約年數"] = duration.map(lambda value: value[0])
    df["履約年數依據"] = duration.map(lambda value: value[1])
    df["年化目標公司得標金額"] = df["目標公司實際得標金額"] / df["履約年數"]
    df["預估決標年度認列金額（直線情境）"] = df.apply(
        lambda row: _recognized_amount_for_year(
            row, col_map, int(row["_決標年份"]), row["目標公司實際得標金額"]
        ) if pd.notna(row["_決標年份"]) else np.nan,
        axis=1,
    )
    df["預估次年度認列金額（直線情境）"] = df.apply(
        lambda row: _recognized_amount_for_year(
            row, col_map, int(row["_決標年份"]) + 1, row["目標公司實際得標金額"]
        ) if pd.notna(row["_決標年份"]) else np.nan,
        axis=1,
    )
    df["預估第三年度認列金額（直線情境）"] = df.apply(
        lambda row: _recognized_amount_for_year(
            row, col_map, int(row["_決標年份"]) + 2, row["目標公司實際得標金額"]
        ) if pd.notna(row["_決標年份"]) else np.nan,
        axis=1,
    )
    df["前一年度營收"] = df["_決標年份"].map(
        lambda year: annual_revenue.get(int(year) - 1, np.nan) if pd.notna(year) else np.nan
    )
    df["目標公司得標金額/前一年度營收"] = df["目標公司實際得標金額"] / df["前一年度營收"]
    df["年化得標金額/前一年度營收"] = df["年化目標公司得標金額"] / df["前一年度營收"]

    annual_awards = (
        df.groupby("_決標年份")["目標公司實際得標金額"]
        .sum(min_count=1)
        .fillna(0.0)
        .to_dict()
    )
    contexts = {
        year: _historical_award_context(int(year), annual_awards, annual_revenue)
        for year in df["_決標年份"].dropna().unique()
    }
    for column in [
        "過去3年得標總額", "過去3年平均年度得標額", "過去3年得標/營收",
        "過去3年有得標年度數", "歷史得標後一年營收成長中位數", "歷史得標後一年樣本數",
    ]:
        df[column] = df["_決標年份"].map(
            lambda year: contexts.get(year, {}).get(column, np.nan)
        )
    df["本案得標/過去3年平均年度得標"] = (
        df["目標公司實際得標金額"] / df["過去3年平均年度得標額"]
    )
    df["預估第一年認列金額（情境）"] = df["年化目標公司得標金額"]
    df["預估第一年認列/前一年度營收（情境）"] = df["年化得標金額/前一年度營收"]
    return df


def classify_amount_groups(df_award, col_map, annual_revenue):
    """以目標公司實際得標金額與前一年度營收比例建立分組日期。"""

    date_col = col_map.get("決標日期")
    amount_col = "目標公司實際得標金額"
    if not date_col or amount_col not in df_award.columns:
        LOGGER.warning("找不到目標公司得標金額或決標日期，略過金額分組")
        return {}

    df = df_award.copy()
    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df[amount_col] = pd.to_numeric(df[amount_col], errors="coerce")
    df = df.dropna(subset=[date_col, amount_col])
    df = df[df[amount_col] > 0]
    if df.empty:
        LOGGER.warning("目標公司實際得標金額資料為空，略過金額分組")
        return {}

    results = {}
    q1, q2 = df[amount_col].quantile([1 / 3, 2 / 3])

    def tertile_label(value):
        if value <= q1:
            return "低金額"
        if value <= q2:
            return "中金額"
        return "高金額"

    df["_tertile"] = df[amount_col].map(tertile_label)
    results["三分位數"] = {
        label: sorted(df.loc[df["_tertile"] == label, date_col].unique())
        for label in ["低金額", "中金額", "高金額"]
    }
    LOGGER.info("目標公司得標金額三分位數：Q1=%.0f，Q2=%.0f", q1, q2)

    revenue_ratio_col = "目標公司得標金額/前一年度營收"
    if revenue_ratio_col in df.columns:
        ratio = pd.to_numeric(df[revenue_ratio_col], errors="coerce")
        valid = df[ratio.notna() & np.isfinite(ratio) & (ratio > 0)].copy()
        if not valid.empty:
            big_label = f"重大案(>{int(REVENUE_PCT_THRESHOLD * 100)}%前一年營收)"
            small_label = "一般案"
            valid["_pct_group"] = np.where(ratio.loc[valid.index] > REVENUE_PCT_THRESHOLD, big_label, small_label)
            results["佔營收比例"] = {
                label: sorted(valid.loc[valid["_pct_group"] == label, date_col].unique())
                for label in [big_label, small_label]
            }
    return results


def build_factor_summary(df_award, col_map):
    """建立年度層級摘要，供檢查標案對營收成長的潛在影響。"""

    date_col = col_map.get("決標日期")
    if not date_col or df_award.empty:
        return pd.DataFrame()
    frame = df_award.copy()
    frame[date_col] = pd.to_datetime(frame[date_col], errors="coerce")
    frame["決標年份"] = frame[date_col].dt.year
    frame = frame.dropna(subset=["決標年份"])
    if frame.empty:
        return pd.DataFrame()

    amount = pd.to_numeric(frame.get("目標公司實際得標金額"), errors="coerce")
    annualized = pd.to_numeric(frame.get("年化目標公司得標金額"), errors="coerce")
    summary = frame.assign(
        目標公司實際得標金額=amount,
        年化目標公司得標金額=annualized,
    ).groupby("決標年份", as_index=False).agg(
        標案數=(date_col, "count"),
        有效得標金額筆數=("目標公司實際得標金額", lambda values: values.notna().sum()),
        目標公司年度得標總額=("目標公司實際得標金額", "sum"),
        年化得標總額=("年化目標公司得標金額", "sum"),
        履約年數中位數=("履約年數", "median"),
        決標年度直線認列金額=("預估決標年度認列金額（直線情境）", "sum"),
        次年度直線認列金額=("預估次年度認列金額（直線情境）", "sum"),
        第三年度直線認列金額=("預估第三年度認列金額（直線情境）", "sum"),
        過去3年得標營收強度=("過去3年得標/營收", "first"),
        歷史得標後一年營收成長中位數=("歷史得標後一年營收成長中位數", "first"),
        歷史得標後一年樣本數=("歷史得標後一年樣本數", "first"),
    )
    prior_revenue = frame.groupby("決標年份")["前一年度營收"].first()
    summary["前一年度營收"] = summary["決標年份"].map(prior_revenue)
    summary["年度得標/前一年度營收"] = summary["目標公司年度得標總額"] / summary["前一年度營收"]
    summary["年化得標/前一年度營收"] = summary["年化得標總額"] / summary["前一年度營收"]
    summary["決標年度認列/前一年度營收"] = summary["決標年度直線認列金額"] / summary["前一年度營收"]
    summary["次年度認列/前一年度營收"] = summary["次年度直線認列金額"] / summary["前一年度營收"]
    summary["第三年度認列/前一年度營收"] = summary["第三年度直線認列金額"] / summary["前一年度營收"]
    return summary.sort_values("決標年份").reset_index(drop=True)


def factor_detail_columns(df):
    preferred = [
        "決標年份", "決標日期", "標案案號", "標案名稱", "國統得標", "得標廠商",
        "總決標金額", "各廠商決標金額", "目標公司實際得標金額", "得標金額依據",
        "履約開始", "履約結束", "履約年數", "履約年數依據", "年化目標公司得標金額",
        "前一年度營收", "目標公司得標金額/前一年度營收",
        "年化得標金額/前一年度營收", "預估決標年度認列金額（直線情境）",
        "預估次年度認列金額（直線情境）", "預估第三年度認列金額（直線情境）",
        "本案得標/過去3年平均年度得標",
        "過去3年得標總額", "過去3年平均年度得標額", "過去3年得標/營收",
        "過去3年有得標年度數", "歷史得標後一年營收成長中位數", "歷史得標後一年樣本數",
    ]
    columns = [column for column in preferred if column in df.columns]
    return df[columns].copy() if columns else pd.DataFrame()


# ==================================================================
# Excel 樣式
# ==================================================================
def _border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)


def _style_ws(ws, hfill, rfill, lost_col=None):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = hfill
        cell.border = _border()
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    col_map = {cell.value: cell.column for cell in ws[1]}
    lost_idx = col_map.get(lost_col)
    for row in ws.iter_rows(min_row=2):
        is_lost = lost_idx and row[lost_idx - 1].value == "否"
        fill = YELLOW_FILL if is_lost else rfill
        for cell in row:
            cell.fill = fill
            cell.border = _border()
            cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 28
    for col in ws.columns:
        max_w = max((len(str(c.value)) if c.value else 0 for c in col), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(max_w + 4, 40)


# ==================================================================
# CSV/Excel 讀取（相容 v6/v7 欄位，含開標日期）
# ==================================================================
def load_events_from_source():
    """
    回傳：
      events   : { (event_label, group): [dates] }
                 event_label ∈ {"決標日", "開標日"}；group ∈ {"得標", "未得標"}
      df       : 原始決標公告 DataFrame（供金額分組使用）
      col_map  : 欄位名稱對應表
    """
    if CSV_PATH.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(CSV_PATH, sheet_name=CSV_SHEET, dtype=str)
    else:
        df = pd.read_csv(CSV_PATH, dtype=str, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()

    col_map = {}
    for col in df.columns:
        c = col.strip()
        if c in ("決標日期", "決標日"):
            col_map["決標日期"] = col
        elif c in ("開標日期",):
            col_map["開標日期"] = col
        elif c in ("國統得標", "得標", "是否得標", "目標公司是否得標"):
            col_map["國統得標"] = col
        elif c == "標案案號":
            col_map["標案案號"] = col
        elif c == "標案名稱":
            col_map["標案名稱"] = col
        elif c == "總決標金額":
            col_map["總決標金額"] = col
        elif c == "目標公司實際得標金額":
            col_map["目標公司實際得標金額"] = col
        elif c == "各廠商決標金額":
            col_map["各廠商決標金額"] = col
        elif c == "得標廠商":
            col_map["得標廠商"] = col
        elif c in ("履約開始", "履約起日", "履約起始日", "履約開始日期", "履約期間開始"):
            col_map["履約開始"] = col
        elif c in ("履約結束", "履約迄日", "履約終止日", "履約結束日期", "履約期間結束"):
            col_map["履約結束"] = col

    # v9：開標日期若缺漏，視為與決標日期同一天（PCC 對「當場開標即決標」案件常見）
    award_col = col_map.get("決標日期")
    bid_col = col_map.get("開標日期")
    if award_col and bid_col:
        award_dt = pd.to_datetime(df[award_col], errors="coerce")
        bid_dt = pd.to_datetime(df[bid_col], errors="coerce")
        n_missing = bid_dt.isna().sum()
        df["_開標日期_filled"] = bid_dt.fillna(award_dt)
        col_map["開標日期_filled"] = "_開標日期_filled"
        print(f"    ℹ 開標日期缺漏 {n_missing}/{len(df)} 筆，"
              f"已補值為決標日期（視為同日開標決標）")
    elif award_col and not bid_col:
        print("    ⚠ 找不到欄位「開標日期」，將直接以決標日期取代")
        df["_開標日期_filled"] = pd.to_datetime(df[award_col], errors="coerce")
        col_map["開標日期_filled"] = "_開標日期_filled"

    events = {}
    for src_col, label in [("決標日期", "決標日"), ("開標日期_filled", "開標日")]:
        if src_col not in col_map:
            print(f"    ⚠ 找不到欄位「{src_col}」，略過「{label}」事件")
            continue
        for won, grp in [("是", "得標"), ("否", "未得標")]:
            if col_map.get("國統得標") and col_map["國統得標"] in df.columns:
                sub = df[df[col_map["國統得標"]] == won]
            else:
                sub = df
            dates = sorted(
                pd.to_datetime(sub[col_map[src_col]], errors="coerce").dropna().unique()
            )
            events[(label, grp)] = dates

    print()
    for (label, grp), dates in events.items():
        print(f"    [{label}][{grp}]：{len(dates)} 個事件日")

    return events, df, col_map


# ==================================================================
# 工具
# ==================================================================
def _safe_name(s):
    return (s.replace("[", "").replace("]", "").replace(",", "_")
            .replace("+", "p").replace("-", "m"))[:31]


# ==================================================================
# 主流程
# ==================================================================
def main():
    print("=" * 65)
    print(" 國統（8936）政府採購事件研究 v10 CAR + 成交量異常 + 營收因子")
    print("=" * 65)
    print(" 🔑 Token：" + ("已設定" if FINMIND_TOKEN else "未設定（免費額度）"))

    # 1. 讀事件日（決標日 + 開標日）
    if not CSV_PATH.exists():
        raise FileNotFoundError(f"找不到資料來源：{CSV_PATH}")
    print(f"\n📂 讀取事件資料：{CSV_PATH.name}")
    all_events, df_award_raw, col_map = load_events_from_source()

    all_dates_flat = [d for v in all_events.values() for d in v]
    if not all_dates_flat:
        raise RuntimeError("所有事件日期為空，請確認欄位名稱")

    earliest_event = min(all_dates_flat)
    price_start_safe = (earliest_event - pd.DateOffset(years=2)).strftime("%Y-%m-%d")
    effective_start = min(PRICE_START, price_start_safe)
    print(f"\n    最早事件日：{earliest_event.date()}")
    print(f"    使用 PRICE_START：{effective_start}")

    # 2. 年營收 + 目標公司得標金額 + 履約期間因子
    print("\n📊 建立得標金額／營收影響因子")
    amount_groups = {}
    annual_revenue = pd.Series(dtype=float)
    df_factor_detail = pd.DataFrame()
    df_factor_summary = pd.DataFrame()
    date_col = col_map.get("決標日期")
    if date_col:
        years = pd.to_datetime(df_award_raw[date_col], errors="coerce").dt.year.dropna()
        if not years.empty:
            min_year, max_year = int(years.min()), int(years.max())
            # 事件年只使用前一完整年度營收；歷史強度另需前 3 個完整年度。
            revenue_start = max(2002, min_year - HISTORICAL_AWARD_YEARS)
            revenue_end = max(2002, max_year - 1)
            annual_revenue = load_annual_revenue(TARGET_CODE, revenue_start, revenue_end)
            df_award_raw = enrich_award_factors(df_award_raw, col_map, annual_revenue)
            df_factor_detail = factor_detail_columns(df_award_raw)
            df_factor_summary = build_factor_summary(df_award_raw, col_map)
            amount_groups = classify_amount_groups(df_award_raw, col_map, annual_revenue)
        else:
            LOGGER.warning("無法解析決標日期年份，略過營收因子")
    else:
        LOGGER.warning("找不到決標日期欄位，略過營收因子")

    # 將金額分組展開到 all_events：對「決標日」與「開標日」都套用相同的分組日期集合
    # （分組本身以「決標日期」判定金額，但同一標案的開標日也一併套用同組標籤）
    df_for_join = df_award_raw.copy()
    if date_col:
        df_for_join[date_col] = pd.to_datetime(df_for_join[date_col], errors="coerce")
    # v9：開標日缺漏時以決標日補值，與 load_events_from_source() 邏輯一致
    open_col = col_map.get("開標日期_filled") or col_map.get("開標日期")
    if open_col and open_col in df_for_join.columns:
        df_for_join[open_col] = pd.to_datetime(df_for_join[open_col], errors="coerce")
        if date_col and col_map.get("開標日期_filled") is None:
            df_for_join[open_col] = df_for_join[open_col].fillna(df_for_join[date_col])

    for mode, groups in amount_groups.items():
        for glabel, dates in groups.items():
            if not dates:
                continue
            # 決標日：直接用分組日期
            all_events[(f"決標日_{mode}", glabel)] = dates
            # 開標日：透過同一批標案列，找出對應的開標日期（缺漏已補為決標日）
            if open_col and date_col:
                mask = df_for_join[date_col].isin(dates)
                open_dates = sorted(
                    pd.to_datetime(df_for_join.loc[mask, open_col], errors="coerce").dropna().unique()
                )
                if open_dates:
                    all_events[(f"開標日_{mode}", glabel)] = open_dates

    # 3. 載入收盤價 & 成交量
    all_codes = [TARGET_CODE, MARKET_CODE] + list(PEER_GROUP.keys())
    print(f"\n📥 載入收盤價 ({effective_start}~{PRICE_END})")
    df_prices = load_prices(all_codes, effective_start, PRICE_END)

    print(f"\n📥 載入成交量（成交股數，{effective_start}~{PRICE_END}）")
    df_volumes = load_volumes(all_codes, effective_start, PRICE_END)

    print("\n📥 載入市場總成交量（供 Volume Market Model）")
    mkt_vol = load_market_volume(effective_start, PRICE_END)

    # 4. 報酬率
    returns = compute_log_returns(df_prices)
    ret_target = returns[TARGET_CODE].dropna()
    ret_market = returns[MARKET_CODE].dropna()
    common_mkt = ret_target.index.intersection(ret_market.index)
    ret_t_mkt = ret_target.loc[common_mkt]
    ret_m_c = ret_market.loc[common_mkt]
    print(f"\n    🎯 8936 x TAIEX：{len(ret_t_mkt)} 交易日 "
          f"({ret_t_mkt.index[0].date()}~{ret_t_mkt.index[-1].date()})")

    # 5. Peer EW（逐日 skipna 平均，不強制全交集）
    ret_peers = {}
    for code in PEER_GROUP:
        if code in returns.columns:
            s = returns[code].dropna()
            if len(s) >= MIN_EST_DAYS + 20:
                ret_peers[code] = s
                print(f"    ✓ Peer {code} ({PEER_GROUP[code]})：{len(s)} 天")
            else:
                print(f"    ⚠ Peer {code} 不足（{len(s)} 天）")

    ret_peer_ew = None
    ret_t_peer = ret_t_mkt
    if len(ret_peers) >= 2:
        peer_mat = pd.DataFrame({c: ret_peers[c] for c in ret_peers}).sort_index()
        peer_mat = peer_mat.reindex(ret_target.index)
        peer_n = peer_mat.notna().sum(axis=1)
        peer_ew_raw = peer_mat.mean(axis=1, skipna=True)
        valid = peer_n >= 2
        ret_peer_ew = peer_ew_raw[valid]
        ret_t_peer = ret_target.reindex(ret_peer_ew.index).dropna()
        ret_peer_ew = ret_peer_ew.reindex(ret_t_peer.index)
        print(f"\n    📊 Peer EW（skipna）：{len(ret_peers)} 支，"
              f"{len(ret_peer_ew)} 天可用 "
              f"(每日平均 {peer_n[valid].mean():.1f} 支 peer)")
        print(f"       peer_n 分布：min={peer_n[valid].min()} "
              f"median={int(peer_n[valid].median())} "
              f"max={peer_n[valid].max()}")
    else:
        print("\n    ⚠ Peer 不足 2 支，略過 Peer EW 模型")

    # 6. 成交量序列
    vol_target = (df_volumes[TARGET_CODE].dropna()
                  if TARGET_CODE in df_volumes.columns else pd.Series(dtype=float))

    # 7. 事件研究主迴圈（只跑決標日 / 開標日及其金額分組）
    all_summary = []
    detail_store = {}
    vol_detail = {}
    vol_summaries = []

    def is_target_event(etype):
        return any(etype.startswith(base) for base in TARGET_EVENT_BASE)

    for wkey, window in EVENT_WINDOWS.items():
        print(f"\n── 窗口 {wkey} {'─'*40}")
        for (etype, grp), dates_grp in all_events.items():
            if not is_target_event(etype):
                continue
            if not dates_grp:
                continue
            tag = f"{etype}_{grp}" if grp else etype
            print(f"    [{etype}][{grp or '全部'}]")

            # AR / CAR — 大盤市場模型
            ar_mkt = run_event_study(ret_t_mkt, ret_m_c, dates_grp, window,
                                      tag + "_大盤")
            s_mkt = compute_summary(ar_mkt, window, "大盤市場模型", wkey, grp, etype)
            if s_mkt:
                all_summary.append(s_mkt)
            detail_store[(etype, grp, "大盤", wkey)] = ar_mkt

            # AR / CAR — Peer EW 模型
            if ret_peer_ew is not None:
                ar_peer = run_event_study(ret_t_peer, ret_peer_ew, dates_grp, window,
                                           tag + "_Peer")
                s_peer = compute_summary(ar_peer, window, "Peer EW 模型", wkey, grp, etype)
                if s_peer:
                    all_summary.append(s_peer)
                detail_store[(etype, grp, "Peer", wkey)] = ar_peer

            # 成交量異常（self_ATV + market_AV）
            if not vol_target.empty:
                vol_df = compute_volume_abnormal(
                    vol_target, dates_grp, window,
                    mkt_vol=mkt_vol if not mkt_vol.empty else None
                )
                vol_detail[(etype, grp, wkey)] = vol_df
                vs = summarize_volume(vol_df, window, wkey, etype, grp)
                if vs is not None and not vs.empty:
                    vol_summaries.append(vs)
                print(f"    📊 成交量 ATV 有效 {len(vol_df)} 筆")

    # 8. Beta 比較
    all_edates = sorted({d for (etype, grp), v in all_events.items()
                          if is_target_event(etype) for d in v})
    df_betas = compute_peer_betas(ret_t_mkt, ret_m_c, ret_peers, all_edates)

    # 9. 整理輸出 DataFrame
    print("\n" + "=" * 65)
    car_rows = []
    for s in all_summary:
        car_rows.append({
            "事件類型": s["event_type"],
            "分組": s["group"],
            "方法": s["method"],
            "事件窗口": s["window"],
            "有效事件數": s["n_events"],
            "平均CAR(%)": s["CAR_mean(%)"],
            "CAR標準差(%)": s["CAR_std(%)"],
            "t統計量": s["t_stat"],
            "p值": s["p_value"],
            "顯著性": s["sig"],
        })
        icon = "✅" if s["group"] == "得標" else "❌" if s["group"] == "未得標" else "🔵"
        sig_str = s["sig"] if s["sig"] else "（不顯著）"
        print(f"    [{s['event_type']}][{icon}{s['group']}][{s['method']}]"
              f" {s['window']} CAR={s['CAR_mean(%)']}%"
              f" t={s['t_stat']} p={s['p_value']} {sig_str}")

    df_car_sum = pd.DataFrame(car_rows)
    df_vol_sum = (pd.concat(vol_summaries, ignore_index=True)
                  if vol_summaries else pd.DataFrame())

    # 10. 輸出 CSV
    df_car_sum.to_csv(OUT_DIR / "CAR_摘要_v10.csv", index=False, encoding="utf-8-sig")
    df_betas.to_csv(OUT_DIR / "Beta_比較_v10.csv", index=False, encoding="utf-8-sig")
    if not df_vol_sum.empty:
        df_vol_sum.to_csv(OUT_DIR / "ATV_摘要_v10.csv", index=False, encoding="utf-8-sig")
    if not df_factor_detail.empty:
        df_factor_detail.to_csv(OUT_DIR / "標案營收因子明細_v10.csv", index=False, encoding="utf-8-sig")
    if not df_factor_summary.empty:
        df_factor_summary.to_csv(OUT_DIR / "標案營收因子年度摘要_v10.csv", index=False, encoding="utf-8-sig")
    print(f"\n    📄 CAR 摘要：{OUT_DIR}/CAR_摘要_v10.csv")
    print(f"    📄 Beta 比較：{OUT_DIR}/Beta_比較_v10.csv")

    # 11. 輸出 Excel
    xlsx = OUT_DIR / "CAR_詳細_v10.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as writer:
        df_car_sum.to_excel(writer, sheet_name="CAR摘要", index=False)
        df_betas.to_excel(writer, sheet_name="Beta比較", index=False)
        if not df_vol_sum.empty:
            df_vol_sum.to_excel(writer, sheet_name="ATV成交量摘要", index=False)
        if not df_factor_detail.empty:
            df_factor_detail.to_excel(writer, sheet_name="標案營收因子明細", index=False)
        if not df_factor_summary.empty:
            df_factor_summary.to_excel(writer, sheet_name="標案營收因子年度", index=False)

        for (etype, grp, model, wkey), ar_df in detail_store.items():
            if ar_df is None or ar_df.empty:
                continue
            sname = _safe_name(f"{etype[:6]}_{grp[:2]}_{model[:2]}_{wkey}")
            t_cols = [c for c in ar_df.columns if c.startswith("t")]
            out = ar_df[["event_date", "alpha", "beta"] + t_cols].copy()
            out["event_date"] = out["event_date"].dt.date
            out["CAR(%)"] = out[t_cols].sum(axis=1) * 100
            out[t_cols] = out[t_cols] * 100
            out.rename(columns={"event_date": "事件日",
                                 "alpha": "alpha(估計期)",
                                 "beta": "beta(估計期)"}, inplace=True)
            out.to_excel(writer, sheet_name=sname, index=False)

        for (etype, grp, wkey), vol_df in vol_detail.items():
            if vol_df is None or vol_df.empty:
                continue
            sname = _safe_name(f"ATV_{etype[:6]}_{grp[:2]}_{wkey}")
            out = vol_df.copy()
            out["event_date"] = out["event_date"].dt.date
            out.rename(columns={"event_date": "事件日"}, inplace=True)
            out.to_excel(writer, sheet_name=sname, index=False)

    # 套樣式
    wb = load_workbook(xlsx)
    _style_ws(wb["CAR摘要"], HEADER_BLUE, GREEN_FILL, lost_col="分組")
    _style_ws(wb["Beta比較"], HEADER_TEAL, BLUE_FILL)
    if "ATV成交量摘要" in wb.sheetnames:
        _style_ws(wb["ATV成交量摘要"], HEADER_TEAL, ORANGE_FILL)
    if "標案營收因子明細" in wb.sheetnames:
        _style_ws(wb["標案營收因子明細"], HEADER_PURPLE, PURPLE_FILL)
    if "標案營收因子年度" in wb.sheetnames:
        _style_ws(wb["標案營收因子年度"], HEADER_PURPLE, PURPLE_FILL)

    ETYPE_HEADER = {
        "決標日": HEADER_GREEN,
        "開標日": HEADER_BLUE,
    }

    def header_for(etype, grp):
        if grp == "得標":
            return HEADER_GREEN
        if grp == "未得標":
            return HEADER_AMBER
        for base, fill in ETYPE_HEADER.items():
            if etype.startswith(base):
                return HEADER_PURPLE if "金額" in etype or "營收" in etype or "分位" in etype else fill
        return HEADER_BLUE

    def rowfill_for(etype, grp):
        if grp == "得標":
            return GREEN_FILL
        if grp == "未得標":
            return YELLOW_FILL
        return PURPLE_FILL if ("金額" in etype or "營收" in etype or "分位" in etype) else BLUE_FILL

    for (etype, grp, model, wkey) in detail_store:
        sname = _safe_name(f"{etype[:6]}_{grp[:2]}_{model[:2]}_{wkey}")
        if sname not in wb.sheetnames:
            continue
        _style_ws(wb[sname], header_for(etype, grp), rowfill_for(etype, grp))

    for (etype, grp, wkey) in vol_detail:
        sname = _safe_name(f"ATV_{etype[:6]}_{grp[:2]}_{wkey}")
        if sname in wb.sheetnames:
            _style_ws(wb[sname], HEADER_TEAL, ORANGE_FILL)

    wb.save(xlsx)
    print(f"    📊 Excel：{xlsx}")

    print(f"\n✅ 完成！輸出目錄：{OUT_DIR.resolve()}")
    for f in sorted(OUT_DIR.iterdir()):
        if not f.name.startswith("."):
            print(f"    {f.name} ({f.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
