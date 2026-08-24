#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""抓取指定上市櫃資訊服務公司的政府標案資料。

資料來源：pcc-api.openfun.app（資料源自中華民國政府電子採購網）。
本程式以清楚的設定、可測試的純函式及顯式錯誤紀錄取代隱含狀態，
並將搜尋、明細解析、去重與 Excel 輸出分成獨立責任。

範例：
    python pcc_tenders_zen.py --limit-per-type 3
    python pcc_tenders_zen.py --company-code 2480 --limit-per-type 3
    python pcc_tenders_zen.py --skip-details --output pcc_output/search_only.xlsx
"""

from __future__ import annotations

import argparse
import logging
import os
import re
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


LOGGER = logging.getLogger("pcc_tenders")
API_BASE = "https://pcc-api.openfun.app/api"
API_SOURCE = "https://pcc-api.openfun.app/skill.md"
GOVERNMENT_SOURCE = "https://web.pcc.gov.tw"
DEFAULT_START_DATE = "20200102"
DEFAULT_OUTPUT = Path("pcc_output/資訊服務公司_政府標案.xlsx")


@dataclass(frozen=True)
class Company:
    """一家公司及其搜尋設定。

    `code` 是使用者提供的股票代號，僅作為輸出識別；PCC API 的
    `searchbycompanyname` 使用 `name` 查詢，不把股票代號誤當成統編。
    """

    code: str
    name: str
    search_terms: tuple[str, ...] = ()

    @property
    def queries(self) -> tuple[str, ...]:
        return (self.name, *self.search_terms)


COMPANIES: tuple[Company, ...] = (
    Company("2480", "敦陽科", ("敦陽科技",)),
    Company("2468", "華經科技", ("華經資訊",)),
    Company("6614", "資拓宏宇", ("資拓宏宇國際",)),
    Company("6140", "訊達電腦"),
    Company("6214", "精誠資訊"),
    Company("6148", "驊宏資通股份"),
    Company("5410", "國眾電腦股份"),
    Company("2453", "凌群電腦股份"),
    Company("6163", "華電聯網"),
    Company("6175", "立敦科技"),
    Company("6938", "藍新資訊股份"),
    Company("6218", "豪勉科技"),
    Company("6183", "關貿網路股份"),
    Company("7765", "中華資安國際"),
    Company("6811", "宏碁資訊", ("宏碁資訊服務",)),
    Company("6690", "安碁資訊", ("安碁資訊服務",)),
    Company("3147", "大綜電腦", ("大綜電腦系統",)),
    Company("8099", "大同世界科技"),
    Company("7767", "仁大資訊"),
)


@dataclass(frozen=True)
class Settings:
    """執行時設定；所有會影響網路行為的值都集中在此處。"""

    api_base: str = API_BASE
    start_date: str = DEFAULT_START_DATE
    delay_seconds: float = 1.0
    timeout_seconds: int = 30
    retries: int = 3
    output_path: Path = DEFAULT_OUTPUT
    limit_per_type: int = 0
    max_records_per_company: int = 0
    skip_details: bool = False
    scan_all_pages: bool = False
    debug: bool = False
    api_token: str = ""


class PccApiError(RuntimeError):
    """表示 PCC API 請求或回應格式失敗。"""


# ---------------------------------------------------------------------------
# 純工具函式
# ---------------------------------------------------------------------------


def text(value: Any) -> str:
    """將 API 值安全地轉成去除首尾空白的字串。"""

    return "" if value is None else str(value).strip()


def normalized(value: Any) -> str:
    """移除空白與常見標點，讓公司名稱比對不受格式影響。"""

    return re.sub(r"[\s　、，,。．.()（）\[\]【】\-—_]+", "", text(value)).casefold()


def parse_number(value: Any) -> float:
    """解析金額或數量；無法判讀時回傳 0，而非讓單筆資料中斷。"""

    raw = text(value).replace(",", "")
    if not raw:
        return 0.0
    match = re.search(r"-?\d+(?:\.\d+)?", raw)
    return float(match.group()) if match else 0.0


def parse_count(value: Any) -> int:
    """解析整數欄位。"""

    return int(parse_number(value))


def date_to_iso(value: Any) -> str:
    """將 YYYYMMDD、民國年月日或西元斜線日期轉成 ISO 日期。"""

    raw = text(value)
    if not raw:
        return ""

    compact = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", raw)
    if compact:
        return f"{compact.group(1)}-{compact.group(2)}-{compact.group(3)}"
    iso = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", raw)
    if iso:
        try:
            return datetime.strptime(raw, "%Y-%m-%d").date().isoformat()
        except ValueError:
            return ""

    cleaned = (
        raw.replace("年", "/")
        .replace("月", "/")
        .replace("日", " ")
        .replace("／", "/")
        .split("(", 1)[0]
        .split("（", 1)[0]
        .strip()
    )
    match = re.search(r"(\d{2,4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})", cleaned)
    if not match:
        return ""

    year = int(match.group(1))
    if year < 1911:
        year += 1911
    month = int(match.group(2))
    day = int(match.group(3))
    try:
        return datetime(year, month, day).date().isoformat()
    except ValueError:
        return ""


def datetime_to_iso(value: Any) -> tuple[str, str]:
    """將可能含時間的民國日期拆成 `(日期, 時間)`。"""

    raw = text(value)
    if not raw:
        return "", ""

    cleaned = (
        raw.replace("年", "/")
        .replace("月", "/")
        .replace("日", " ")
        .replace("時", ":")
        .replace("分", "")
        .replace("／", "/")
        .replace("（預估）", "")
        .replace("(預估)", "")
    )
    date_match = re.search(r"(\d{2,4})\s*/\s*(\d{1,2})\s*/\s*(\d{1,2})", cleaned)
    if not date_match:
        return "", ""

    date_iso = date_to_iso("/".join(date_match.groups()))
    time_match = re.search(r"(\d{1,2})\s*:\s*(\d{1,2})", cleaned[date_match.end() :])
    if not time_match:
        return date_iso, ""

    hour, minute = int(time_match.group(1)), int(time_match.group(2))
    if hour > 23 or minute > 59:
        return date_iso, ""
    return date_iso, f"{hour:02d}:{minute:02d}"


def split_period(value: Any) -> tuple[str, str]:
    """拆解履約起迄日期。"""

    raw = text(value).replace("（預估）", "").replace("(預估)", "")
    if not raw:
        return "", ""
    parts = re.split(r"\s*[－-]\s*", raw, maxsplit=1)
    return date_to_iso(parts[0]), date_to_iso(parts[1]) if len(parts) == 2 else ""


def notice_type(record: Mapping[str, Any]) -> str:
    return text(record.get("brief", {}).get("type", ""))


def notice_kind(record: Mapping[str, Any]) -> str:
    """將公告類型歸一為 award、tender、failed 或 other。"""

    kind = notice_type(record)
    if any(word in kind for word in ("無法決標", "廢標", "流標")):
        return "failed"
    if "決標" in kind:
        return "award"
    if "招標" in kind:
        return "tender"
    return "other"


def record_date(record: Mapping[str, Any]) -> str:
    detail = record.get("detail", {}) or {}
    candidates = (
        "公告日期",
        "招標公告日期",
        "決標資料:決標公告日期",
        "已公告資料:公告日期",
        "無法決標資料:公告日期",
        "廢標資料:公告日期",
    )
    for field in candidates:
        value = date_to_iso(detail.get(field, ""))
        if value:
            return value
    return date_to_iso(record.get("date", ""))


def record_key(record: Mapping[str, Any]) -> tuple[str, ...]:
    """建立公告去重鍵；資料缺欄時以 filename 補足，不猜測標案身份。"""

    return (
        text(record.get("unit_id")),
        text(record.get("job_number")),
        text(record.get("date")),
        notice_type(record),
        text(record.get("filename")),
    )


def tender_key(record: Mapping[str, Any]) -> tuple[str, ...]:
    return (text(record.get("unit_id")), text(record.get("job_number")))


def source_url(record: Mapping[str, Any], api_base: str) -> str:
    """保留 API 明細連結，並將相對公告路徑轉成可點擊網址。"""

    api_url = text(record.get("tender_api_url"))
    if api_url:
        return api_url
    relative = text(record.get("url"))
    return urljoin(api_base.rstrip("/") + "/", relative.lstrip("/")) if relative else ""


def company_matches(name: Any, company: Company, aliases: Iterable[str] = ()) -> bool:
    """以已知查詢詞或 API 回傳別名比對公司名稱。"""

    actual = normalized(name)
    if not actual:
        return False
    candidates = (company.name, *company.search_terms, *aliases)
    return any(
        candidate and (
            normalized(candidate) in actual or actual in normalized(candidate)
        )
        for candidate in candidates
    )


def first_value(detail: Mapping[str, Any], fields: Sequence[str]) -> str:
    for field in fields:
        value = text(detail.get(field, ""))
        if value:
            return value
    return ""


OPEN_BID_FIELDS = (
    "招標資料:開標時間",
    "招標資料:開標日期",
    "招標資料:開標時間(以現場為準)",
    "招標資料:開標地點及時間",
    "已公告資料:開標時間",
    "已公告資料:開標日期",
    "已公告資料:開標時間(以現場為準)",
    "投標廠商:開標時間",
    "開標時間",
    "開標日期",
    "開標資料:開標時間",
    "開標資料:開標日期",
)


def extract_history_dates(history: Sequence[Mapping[str, Any]]) -> tuple[list[str], list[str]]:
    """從同一標案歷史公告擷取招標日期與無法決標日期。"""

    tender_dates: set[str] = set()
    failed_dates: set[str] = set()
    for record in history:
        date = record_date(record)
        if not date:
            continue
        if notice_kind(record) == "tender":
            tender_dates.add(date)
        elif notice_kind(record) == "failed":
            failed_dates.add(date)
    return sorted(tender_dates), sorted(failed_dates)


def extract_open_bid_dates(history: Sequence[Mapping[str, Any]], debug: bool = False) -> tuple[list[str], list[str]]:
    """從招標公告取得開標日期與時間；同日期保留第一個非空時間。"""

    pairs: list[tuple[str, str]] = []
    for record in history:
        if notice_kind(record) != "tender":
            continue
        detail = record.get("detail", {}) or {}
        raw = first_value(detail, OPEN_BID_FIELDS)
        if not raw and debug:
            unknown = [key for key in detail if "開標" in text(key)]
            if unknown:
                LOGGER.debug("未列入開標候選欄位：%s", unknown)
        date, clock = datetime_to_iso(raw)
        if date:
            pairs.append((date, clock))

    merged: dict[str, str] = {}
    for date, clock in pairs:
        if date not in merged or (not merged[date] and clock):
            merged[date] = clock
    dates = sorted(merged)
    return dates, [merged[date] for date in dates]


# ---------------------------------------------------------------------------
# API 客戶端
# ---------------------------------------------------------------------------


class PccClient:
    """PCC API 的薄封裝，集中處理逾時、重試、認證、快取與格式驗證。"""

    def __init__(self, settings: Settings):
        self.settings = settings
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Accept": "application/json",
                "User-Agent": "pcc-tender-collector/1.0",
            }
        )
        if settings.api_token:
            self.session.headers["Authorization"] = f"Bearer {settings.api_token}"

        # 連線層交給 requests 重試；HTTP 429/5xx 在 get_json 中手動處理，
        # 才能記錄 Retry-After 並控制退避上限。
        retry = Retry(
            total=0,
            connect=0,
            read=0,
            status=0,
            allowed_methods=frozenset({"GET"}),
        )
        self.session.mount("https://", HTTPAdapter(max_retries=retry))
        self._history_cache: dict[str, list[dict[str, Any]]] = {}

    def _url(self, path_or_url: str) -> str:
        if path_or_url.startswith(("http://", "https://")):
            parsed = urlparse(path_or_url)
            if parsed.scheme == "http" and parsed.netloc == urlparse(self.settings.api_base).netloc:
                return "https://" + parsed.netloc + parsed.path + (f"?{parsed.query}" if parsed.query else "")
            return path_or_url
        return f"{self.settings.api_base.rstrip('/')}/{path_or_url.lstrip('/')}"

    def get_json(self, path_or_url: str, params: Mapping[str, Any] | None = None) -> dict[str, Any]:
        url = self._url(path_or_url)
        response: requests.Response | None = None
        attempts = max(self.settings.retries, 0) + 1
        try:
            for attempt in range(attempts):
                try:
                    response = self.session.get(
                        url,
                        params=params,
                        timeout=self.settings.timeout_seconds,
                    )
                except requests.RequestException as exc:
                    if attempt + 1 >= attempts:
                        raise PccApiError(f"請求失敗：{url}；{exc}") from exc
                    wait = min(60.0, 2.0 ** attempt)
                    LOGGER.warning("網路錯誤，%.1f 秒後重試（%s/%s）：%s", wait, attempt + 1, self.settings.retries, exc)
                    time.sleep(wait)
                    continue

                if response.status_code not in {429, 500, 502, 503, 504}:
                    break
                if attempt + 1 >= attempts:
                    body = response.text[:200].replace("\n", " ")
                    raise PccApiError(
                        f"HTTP {response.status_code}：{response.url}；回應：{body}"
                    )
                retry_after = response.headers.get("Retry-After", "")
                try:
                    wait = min(60.0, max(1.0, float(retry_after)))
                except ValueError:
                    wait = min(60.0, 2.0 ** (attempt + 1))
                LOGGER.warning(
                    "HTTP %s，%.1f 秒後重試（%s/%s）：%s",
                    response.status_code,
                    wait,
                    attempt + 1,
                    self.settings.retries,
                    url,
                )
                time.sleep(wait)

            if response is None:
                raise PccApiError(f"沒有取得 API 回應：{url}")
            if response.status_code >= 400:
                body = response.text[:200].replace("\n", " ")
                raise PccApiError(f"HTTP {response.status_code}：{response.url}；回應：{body}")
            try:
                payload = response.json()
            except ValueError as exc:
                body = response.text[:200].replace("\n", " ")
                raise PccApiError(
                    f"回應不是 JSON，可能遭到 Cloudflare 或其他中介阻擋：{body}"
                ) from exc
            if not isinstance(payload, dict):
                raise PccApiError(f"回應格式不是 JSON object：{response.url}")
            return payload
        finally:
            if self.settings.delay_seconds > 0:
                time.sleep(self.settings.delay_seconds)

    def search_company(self, query: str, start_date: str) -> list[dict[str, Any]]:
        """走訪公司名稱搜尋分頁；預設依 API 的日期排序在截止日短路。"""

        start_iso = date_to_iso(start_date)
        if not start_iso:
            raise ValueError(f"無效的起始日期：{start_date}")
        records: list[dict[str, Any]] = []
        page = 1
        total_pages: int | None = None
        while total_pages is None or page <= total_pages:
            payload = self.get_json(
                "/searchbycompanyname",
                params={"query": query, "page": page},
            )
            total_pages = max(int(payload.get("total_pages") or 1), 1)
            page_records = payload.get("records") or []
            if not isinstance(page_records, list):
                raise PccApiError(f"searchbycompanyname records 不是陣列：query={query}, page={page}")

            page_dates: list[str] = []
            for raw in page_records:
                if not isinstance(raw, dict):
                    continue
                current_date = date_to_iso(raw.get("date", ""))
                if current_date:
                    page_dates.append(current_date)
                if current_date >= start_iso:
                    record = dict(raw)
                    record["_matched_query"] = query
                    records.append(record)
            LOGGER.info("搜尋 %-12s 第 %s/%s 頁，保留 %s 筆", query, page, total_pages, len(records))
            if not self.settings.scan_all_pages and page_dates and min(page_dates) < start_iso:
                LOGGER.info("搜尋 %-12s 已抵達起始日期，停止後續分頁", query)
                break
            page += 1
        return records

    def tender_history(self, record: Mapping[str, Any]) -> list[dict[str, Any]]:
        url = text(record.get("tender_api_url"))
        if not url:
            return [dict(record)]
        if url in self._history_cache:
            return self._history_cache[url]

        payload = self.get_json(url)
        raw_records = payload.get("records") or []
        history = [dict(item) for item in raw_records if isinstance(item, dict)]
        if not history:
            history = [dict(record)]
        self._history_cache[url] = history
        return history


# ---------------------------------------------------------------------------
# 去重與明細選擇
# ---------------------------------------------------------------------------


def unique_records(records: Iterable[Mapping[str, Any]]) -> list[dict[str, Any]]:
    result: dict[tuple[str, ...], dict[str, Any]] = {}
    for raw in records:
        key = record_key(raw)
        result.setdefault(key, dict(raw))
    return list(result.values())


def latest_awards(records: Iterable[Mapping[str, Any]]) -> list[dict[str, Any]]:
    groups: dict[tuple[str, ...], list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        groups[tender_key(record)].append(dict(record))

    chosen: list[dict[str, Any]] = []
    for group in groups.values():
        corrected = [record for record in group if "更正決標" in notice_type(record)]
        candidates = corrected or group
        chosen.append(max(candidates, key=lambda item: (record_date(item), text(item.get("date")))))
    return chosen


def unique_tender_records(records: Iterable[Mapping[str, Any]]) -> list[dict[str, Any]]:
    return unique_records(records)


def select_notice(history: Sequence[Mapping[str, Any]], expected_type: str, kind: str) -> dict[str, Any]:
    exact = [record for record in history if notice_type(record) == expected_type]
    if exact:
        return max(exact, key=lambda item: (record_date(item), text(item.get("date"))))
    same_kind = [record for record in history if notice_kind(record) == kind]
    if same_kind:
        return max(same_kind, key=lambda item: (record_date(item), text(item.get("date"))))
    return dict(history[-1]) if history else {}


# ---------------------------------------------------------------------------
# 公告解析
# ---------------------------------------------------------------------------


def common_row(company: Company, search_record: Mapping[str, Any], record: Mapping[str, Any]) -> dict[str, Any]:
    detail = record.get("detail", {}) or {}
    brief = record.get("brief", {}) or {}
    return {
        "公司代號": company.code,
        "公司名稱": company.name,
        "查詢關鍵字": text(search_record.get("_matched_query")) or company.name,
        "公告類型": notice_type(record) or notice_type(search_record),
        "標案名稱": (
            text(brief.get("title"))
            or text(detail.get("已公告資料:標案名稱"))
            or text(search_record.get("brief", {}).get("title"))
        ),
        "業主機關": text(record.get("unit_name")) or text(search_record.get("unit_name")),
        "標案案號": text(record.get("job_number")) or text(search_record.get("job_number")),
        "PCC API 連結": source_url(record or search_record, API_BASE),
        "公告相對路徑": text(record.get("url")) or text(search_record.get("url")),
    }


def bidder_rows(detail: Mapping[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """擷取投標廠商區塊中的得標與未得標廠商。"""

    awarded: list[dict[str, Any]] = []
    not_awarded: list[dict[str, Any]] = []
    index = 1
    while True:
        prefix = f"投標廠商:投標廠商{index}"
        name = text(detail.get(f"{prefix}:廠商名稱"))
        if not name:
            break
        item = {
            "name": name,
            "id": text(detail.get(f"{prefix}:廠商代碼")),
            "amount": parse_number(detail.get(f"{prefix}:決標金額")),
            "bid_amount": parse_number(detail.get(f"{prefix}:投標金額")),
            "period": text(detail.get(f"{prefix}:履約起迄日期")),
        }
        if text(detail.get(f"{prefix}:是否得標")) == "是":
            awarded.append(item)
        else:
            not_awarded.append(item)
        index += 1
    return awarded, not_awarded


def item_rows(detail: Mapping[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """擷取分項決標資料，支援共同投標及分項未得標廠商。"""

    awarded: list[dict[str, Any]] = []
    not_awarded: list[dict[str, Any]] = []
    item_index = 1
    while True:
        prefix = f"決標品項:第{item_index}品項"
        has_item = (
            f"{prefix}:品項名稱" in detail
            or f"{prefix}:得標廠商1:得標廠商" in detail
        )
        if not has_item:
            break

        winner_index = 1
        while True:
            if winner_index == 1:
                name_key = f"{prefix}:得標廠商1:得標廠商"
                amount_key = f"{prefix}:得標廠商1:決標金額"
                joint = False
            else:
                name_key = f"{prefix}:得標廠商{winner_index}(共同投標廠商):得標廠商"
                amount_key = f"{prefix}:得標廠商{winner_index}(共同投標廠商):決標金額"
                joint = True
            name = text(detail.get(name_key))
            if not name:
                break
            awarded.append(
                {
                    "name": name,
                    "id": "",
                    "amount": parse_number(detail.get(amount_key)),
                    "bid_amount": 0.0,
                    "period": "",
                    "joint": joint,
                }
            )
            winner_index += 1

        not_awarded_index = 1
        while True:
            name_key = f"{prefix}:未得標廠商{not_awarded_index}:未得標廠商"
            name = text(detail.get(name_key))
            if not name:
                break
            not_awarded.append(
                {
                    "name": name,
                    "id": "",
                    "amount": 0.0,
                    "bid_amount": parse_number(
                        detail.get(f"{prefix}:未得標廠商{not_awarded_index}:標價金額")
                    ),
                }
            )
            not_awarded_index += 1
        item_index += 1
    return awarded, not_awarded


def format_amount(amount: float) -> str:
    return f"{amount:,.0f} 元" if amount else ""


def vendor_text(entries: Sequence[Mapping[str, Any]], include_bid: bool = False) -> str:
    values: list[str] = []
    for entry in entries:
        name = text(entry.get("name"))
        if not name:
            continue
        if include_bid and parse_number(entry.get("bid_amount")):
            name = f"{name}（標價 {format_amount(parse_number(entry.get('bid_amount')))}）"
        values.append(name)
    return "；".join(dict.fromkeys(values))


def match_status(
    company: Company,
    awarded: Sequence[Mapping[str, Any]],
    not_awarded: Sequence[Mapping[str, Any]],
    aliases: Iterable[str],
) -> tuple[str, str, str]:
    won = [entry for entry in awarded if company_matches(entry.get("name"), company, aliases)]
    lost = [entry for entry in not_awarded if company_matches(entry.get("name"), company, aliases)]
    if won:
        return "得標", "是", vendor_text(won)
    if lost:
        return "未得標", "否", vendor_text(lost, include_bid=True)
    return "查詢命中但明細未辨識", "未知", ""


def parse_award(
    company: Company,
    search_record: Mapping[str, Any],
    record: Mapping[str, Any],
    history: Sequence[Mapping[str, Any]],
    aliases: Iterable[str],
) -> dict[str, Any]:
    detail = record.get("detail", {}) or {}
    row = common_row(company, search_record, record)
    open_tender_dates, failed_dates = extract_history_dates(history)
    open_bid_dates, open_bid_times = extract_open_bid_dates(history)

    awarded, not_awarded = bidder_rows(detail)
    item_awarded, item_not_awarded = item_rows(detail)
    all_awarded = item_awarded or awarded
    all_not_awarded = item_not_awarded or not_awarded
    status, is_winner, target_amount = match_status(
        company, all_awarded, all_not_awarded, aliases
    )

    award_date = date_to_iso(detail.get("決標資料:決標日期"))
    announce_date = date_to_iso(detail.get("決標資料:決標公告日期")) or record_date(search_record)
    period = next((entry.get("period", "") for entry in awarded if entry.get("period")), "")
    period_start, period_end = split_period(period)
    total_award = parse_number(
        detail.get("決標資料:總決標金額") or detail.get("已公告資料:決標金額")
    )
    if not total_award:
        total_award = sum(parse_number(entry.get("amount")) for entry in all_awarded)

    tender_first = open_tender_dates[0] if open_tender_dates else ""
    tender_extra = "；".join(open_tender_dates[1:])
    bid_first = open_bid_dates[0] if open_bid_dates else ""
    bid_time = open_bid_times[0] if open_bid_times else ""
    bid_extra = "；".join(
        f"{date} {clock}".strip()
        for date, clock in zip(open_bid_dates[1:], open_bid_times[1:])
    )

    row.update(
        {
            "公開招標公告日期": tender_first,
            "公開招標公告日期（若有多個）": tender_extra,
            "開標日期": bid_first,
            "開標時間": bid_time,
            "開標日期（若有多個）": bid_extra,
            "無法決標公告日期": "；".join(failed_dates),
            "決標日期": award_date,
            "決標公告日": announce_date,
            "目標公司狀態": status,
            "目標公司是否得標": is_winner,
            "目標公司金額資訊": target_amount,
            "預算金額": parse_number(
                detail.get("已公告資料:預算金額") or detail.get("採購資料:預算金額")
            ),
            "總決標金額": total_award,
            "各廠商決標金額": "；".join(
                f"{text(entry.get('name'))}{'（共同）' if entry.get('joint') else ''}：{format_amount(parse_number(entry.get('amount')))}"
                for entry in all_awarded
                if text(entry.get("name"))
            ),
            "投標廠商數": parse_count(detail.get("投標廠商:投標廠商家數")),
            "得標廠商": vendor_text(all_awarded),
            "得標廠商統編": "；".join(
                text(entry.get("id")) for entry in awarded if text(entry.get("id"))
            ),
            "未得標廠商": vendor_text(all_not_awarded, include_bid=True),
            "共同投標成員": vendor_text(
                [entry for entry in item_awarded if entry.get("joint")]
            ),
            "履約開始": period_start,
            "履約結束": period_end,
            "歷史公告筆數": len(history),
        }
    )
    return row


def parse_tender(
    company: Company,
    search_record: Mapping[str, Any],
    record: Mapping[str, Any],
) -> dict[str, Any]:
    detail = record.get("detail", {}) or {}
    row = common_row(company, search_record, record)
    bid_date, bid_time = datetime_to_iso(first_value(detail, OPEN_BID_FIELDS))
    row.update(
        {
            "公告日期": record_date(record) or record_date(search_record),
            "截止投標日": date_to_iso(
                first_value(detail, ("招標資料:截止投標", "截止投標日期"))
            ),
            "開標日期": bid_date,
            "開標時間": bid_time,
            "預算金額": parse_number(
                detail.get("已公告資料:預算金額") or detail.get("採購資料:預算金額")
            ),
            "採購性質": first_value(detail, ("已公告資料:採購性質", "採購資料:採購性質")),
        }
    )
    return row


def parse_failed(
    company: Company,
    search_record: Mapping[str, Any],
    record: Mapping[str, Any],
    aliases: Iterable[str],
) -> dict[str, Any]:
    detail = record.get("detail", {}) or {}
    row = common_row(company, search_record, record)
    names: list[str] = []
    target_found = False
    index = 1
    while True:
        name = text(detail.get(f"投標廠商:投標廠商{index}:廠商名稱"))
        if not name:
            break
        names.append(name)
        target_found = target_found or company_matches(name, company, aliases)
        index += 1

    row.update(
        {
            "無法決標日期": date_to_iso(
                first_value(detail, ("無法決標資料:無法決標日期", "廢標資料:廢標日期", "已公告資料:公告日期"))
            )
            or record_date(record),
            "公告日期": date_to_iso(
                first_value(detail, ("無法決標資料:公告日期", "廢標資料:公告日期"))
            )
            or record_date(search_record),
            "無法決標原因": first_value(
                detail,
                ("無法決標資料:無法決標原因", "廢標資料:廢標原因", "流標原因"),
            ),
            "預算金額": parse_number(
                detail.get("已公告資料:預算金額") or detail.get("採購資料:預算金額")
            ),
            "投標廠商清單": "；".join(dict.fromkeys(names)),
            "目標公司有投標": "是" if target_found else "查詢命中但明細未辨識",
        }
    )
    return row


# ---------------------------------------------------------------------------
# 收集流程
# ---------------------------------------------------------------------------


@dataclass
class CollectionResult:
    awards: list[dict[str, Any]]
    tenders: list[dict[str, Any]]
    failed: list[dict[str, Any]]
    errors: list[dict[str, Any]]
    summary: dict[str, Any]


class Collector:
    """一家公司一家公司處理，保留單筆錯誤而不中斷整批作業。"""

    def __init__(self, client: PccClient, settings: Settings):
        self.client = client
        self.settings = settings

    def _aliases(self, records: Sequence[Mapping[str, Any]], company: Company) -> set[str]:
        aliases = {company.name, *company.search_terms}
        for record in records:
            names = record.get("brief", {}).get("companies", {}).get("names", [])
            if not isinstance(names, list):
                continue
            for name in names:
                if any(normalized(query) in normalized(name) for query in company.queries):
                    aliases.add(text(name))
        return {alias for alias in aliases if alias}

    def _error(
        self,
        company: Company,
        stage: str,
        record: Mapping[str, Any] | None,
        exc: Exception,
    ) -> dict[str, Any]:
        return {
            "公司代號": company.code,
            "公司名稱": company.name,
            "階段": stage,
            "標案名稱": text((record or {}).get("brief", {}).get("title")),
            "標案案號": text((record or {}).get("job_number")),
            "錯誤": str(exc),
            "時間": datetime.now().isoformat(timespec="seconds"),
        }

    def collect_company(self, company: Company) -> CollectionResult:
        LOGGER.info("開始處理 %s %s", company.code, company.name)
        search_records: list[dict[str, Any]] = []
        errors: list[dict[str, Any]] = []

        for query in company.queries:
            try:
                search_records.extend(self.client.search_company(query, self.settings.start_date))
            except PccApiError as exc:
                LOGGER.error("%s 搜尋失敗：%s", query, exc)
                errors.append(self._error(company, f"搜尋：{query}", None, exc))

        unique = unique_records(search_records)
        aliases = self._aliases(unique, company)
        by_kind = {
            "award": latest_awards(record for record in unique if notice_kind(record) == "award"),
            "tender": unique_tender_records(record for record in unique if notice_kind(record) == "tender"),
            "failed": unique_tender_records(record for record in unique if notice_kind(record) == "failed"),
        }
        for kind in by_kind:
            by_kind[kind].sort(key=lambda item: (record_date(item), text(item.get("date"))), reverse=True)
            if self.settings.limit_per_type:
                by_kind[kind] = by_kind[kind][: self.settings.limit_per_type]
        if self.settings.max_records_per_company:
            for kind in by_kind:
                by_kind[kind] = by_kind[kind][: self.settings.max_records_per_company]

        output: dict[str, list[dict[str, Any]]] = {"award": [], "tender": [], "failed": []}
        for kind, records in by_kind.items():
            for index, search_record in enumerate(records, 1):
                title = text(search_record.get("brief", {}).get("title"))[:50]
                LOGGER.info("%s %s [%s/%s] %s", company.name, kind, index, len(records), title)
                try:
                    history = (
                        [dict(search_record)]
                        if self.settings.skip_details
                        else self.client.tender_history(search_record)
                    )
                    detail_record = select_notice(
                        history,
                        notice_type(search_record),
                        kind,
                    )
                    if kind == "award":
                        row = parse_award(company, search_record, detail_record, history, aliases)
                    elif kind == "tender":
                        row = parse_tender(company, search_record, detail_record)
                    else:
                        row = parse_failed(company, search_record, detail_record, aliases)
                    output[kind].append(row)
                except (PccApiError, KeyError, TypeError, ValueError) as exc:
                    LOGGER.error("明細處理失敗：%s", exc)
                    errors.append(self._error(company, f"明細：{kind}", search_record, exc))

        summary = {
            "公司代號": company.code,
            "公司名稱": company.name,
            "搜尋後不重複公告數": len(unique),
            "決標公告": len(output["award"]),
            "公開招標公告": len(output["tender"]),
            "無法決標公告": len(output["failed"]),
            "錯誤數": len(errors),
        }
        return CollectionResult(
            awards=output["award"],
            tenders=output["tender"],
            failed=output["failed"],
            errors=errors,
            summary=summary,
        )


# ---------------------------------------------------------------------------
# Excel 輸出
# ---------------------------------------------------------------------------


AWARD_COLUMNS = [
    "公司代號", "公司名稱", "查詢關鍵字", "公開招標公告日期", "公開招標公告日期（若有多個）",
    "開標日期", "開標時間", "開標日期（若有多個）", "無法決標公告日期", "決標日期", "決標公告日",
    "公告類型", "目標公司狀態", "目標公司是否得標", "目標公司金額資訊", "標案名稱", "業主機關",
    "標案案號", "預算金額", "總決標金額", "各廠商決標金額", "投標廠商數", "得標廠商", "得標廠商統編",
    "未得標廠商", "共同投標成員", "履約開始", "履約結束", "歷史公告筆數", "PCC API 連結", "公告相對路徑",
]
TENDER_COLUMNS = [
    "公司代號", "公司名稱", "查詢關鍵字", "公告日期", "公告類型", "標案名稱", "業主機關", "標案案號",
    "截止投標日", "開標日期", "開標時間", "預算金額", "採購性質", "PCC API 連結", "公告相對路徑",
]
FAILED_COLUMNS = [
    "公司代號", "公司名稱", "查詢關鍵字", "無法決標日期", "公告日期", "公告類型", "標案名稱", "業主機關",
    "標案案號", "無法決標原因", "預算金額", "投標廠商清單", "目標公司有投標", "PCC API 連結", "公告相對路徑",
]
ERROR_COLUMNS = ["公司代號", "公司名稱", "階段", "標案名稱", "標案案號", "錯誤", "時間"]
SUMMARY_COLUMNS = ["公司代號", "公司名稱", "搜尋後不重複公告數", "決標公告", "公開招標公告", "無法決標公告", "錯誤數"]


def dataframe(rows: Sequence[Mapping[str, Any]], columns: Sequence[str]) -> pd.DataFrame:
    if not rows:
        return pd.DataFrame(columns=columns)
    frame = pd.DataFrame(rows)
    for column in columns:
        if column not in frame:
            frame[column] = ""
    return frame.loc[:, list(columns)]


def style_sheet(sheet: Any, header_color: str = "37474F") -> None:
    header_fill = PatternFill("solid", fgColor=header_color)
    lost_fill = PatternFill("solid", fgColor="FFF8E1")
    border_side = Side(style="thin", color="D9D9D9")
    border = Border(
        left=border_side, right=border_side, top=border_side, bottom=border_side
    )
    columns = {cell.value: cell.column for cell in sheet[1]}
    status_column = columns.get("目標公司狀態")
    winner_column = columns.get("目標公司是否得標")

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    sheet.freeze_panes = "A2"
    sheet.row_dimensions[1].height = 34

    for row in sheet.iter_rows(min_row=2):
        is_lost = False
        if status_column:
            is_lost = row[status_column - 1].value == "未得標"
        elif winner_column:
            is_lost = row[winner_column - 1].value == "否"
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=False)
            if is_lost:
                cell.fill = lost_fill

    for column_cells in sheet.columns:
        values = [len(text(cell.value)) for cell in column_cells if cell.value is not None]
        width = min(max(max(values, default=8) + 2, 10), 52)
        sheet.column_dimensions[column_cells[0].column_letter].width = width


def write_excel(
    output_path: Path,
    results: Sequence[CollectionResult],
    settings: Settings,
) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    all_awards = [row for result in results for row in result.awards]
    all_tenders = [row for result in results for row in result.tenders]
    all_failed = [row for result in results for row in result.failed]
    all_errors = [row for result in results for row in result.errors]
    summaries = [result.summary for result in results]

    frames = {
        "摘要": dataframe(summaries, SUMMARY_COLUMNS),
        "決標公告": dataframe(all_awards, AWARD_COLUMNS),
        "公開招標公告": dataframe(all_tenders, TENDER_COLUMNS),
        "無法決標公告": dataframe(all_failed, FAILED_COLUMNS),
        "錯誤紀錄": dataframe(all_errors, ERROR_COLUMNS),
        "資料說明": pd.DataFrame(
            [
                {"項目": "資料來源", "內容": GOVERNMENT_SOURCE},
                {"項目": "API 使用說明", "內容": API_SOURCE},
                {"項目": "API Base URL", "內容": settings.api_base},
                {"項目": "抓取時間", "內容": datetime.now().isoformat(timespec="seconds")},
                {"項目": "起始日期", "內容": settings.start_date},
                {"項目": "明細抓取", "內容": "否（僅搜尋結果）" if settings.skip_details else "是（含同標案歷史公告）"},
                {"項目": "分頁策略", "內容": "完整掃描" if settings.scan_all_pages else "依起始日期短路（API 以日期排序時）"},
                {"項目": "公司代號說明", "內容": "使用者提供的股票代號；API 公司名稱搜尋不把股票代號當統編。"},
            ]
        ),
    }

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, frame in frames.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)

    workbook = load_workbook(output_path)
    style_sheet(workbook["摘要"], "455A64")
    style_sheet(workbook["決標公告"], "1B5E20")
    style_sheet(workbook["公開招標公告"], "0D47A1")
    style_sheet(workbook["無法決標公告"], "B71C1C")
    style_sheet(workbook["錯誤紀錄"], "6D4C41")
    style_sheet(workbook["資料說明"], "37474F")
    workbook.save(output_path)
    return output_path


# ---------------------------------------------------------------------------
# 命令列介面
# ---------------------------------------------------------------------------


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="抓取 19 家指定公司的政府標案資料並輸出 Excel。"
    )
    parser.add_argument(
        "--company-code",
        nargs="+",
        choices=[company.code for company in COMPANIES],
        help="只處理指定股票代號；未指定時處理全部 19 家。",
    )
    parser.add_argument(
        "--start-date",
        default=DEFAULT_START_DATE,
        help="資料起始日，格式 YYYYMMDD；預設為 API 可用範圍的 20100102。",
    )
    parser.add_argument(
        "--limit-per-type",
        type=int,
        default=0,
        help="每家公司每類公告最多處理幾筆；0 表示不限制。",
    )
    parser.add_argument(
        "--max-records-per-company",
        type=int,
        default=0,
        help="每家公司每類最多處理幾筆；適合先做小批量測試。",
    )
    parser.add_argument("--delay", type=float, default=1.0, help="每次 API 請求間隔秒數。")
    parser.add_argument("--timeout", type=int, default=30, help="單次 API 請求逾時秒數。")
    parser.add_argument("--retries", type=int, default=3, help="可重試的網路錯誤次數。")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="輸出 Excel 路徑。")
    parser.add_argument(
        "--skip-details",
        action="store_true",
        help="只抓搜尋列表，不再請求每個標案的歷史明細；適合測試 API。",
    )
    parser.add_argument(
        "--scan-all-pages",
        action="store_true",
        help="不因起始日期提前停止，完整掃描 API 回傳的所有分頁；會增加流量與時間。",
    )
    parser.add_argument("--debug", action="store_true", help="顯示未列入候選欄位的除錯訊息。")
    return parser.parse_args(argv)


def validate_args(args: argparse.Namespace) -> None:
    if args.limit_per_type < 0 or args.max_records_per_company < 0:
        raise ValueError("筆數限制不可小於 0。")
    if args.delay < 0:
        raise ValueError("--delay 不可小於 0。")
    if not re.fullmatch(r"\d{8}", args.start_date):
        raise ValueError("--start-date 必須是 YYYYMMDD。")
    if date_to_iso(args.start_date) == "":
        raise ValueError("--start-date 不是有效日期。")


def run(args: argparse.Namespace) -> Path:
    validate_args(args)
    settings = Settings(
        start_date=args.start_date,
        delay_seconds=args.delay,
        timeout_seconds=args.timeout,
        retries=args.retries,
        output_path=args.output,
        limit_per_type=args.limit_per_type,
        max_records_per_company=args.max_records_per_company,
        skip_details=args.skip_details,
        scan_all_pages=args.scan_all_pages,
        debug=args.debug,
        api_token=os.getenv("PCC_API_TOKEN", ""),
    )
    logging.basicConfig(
        level=logging.DEBUG if settings.debug else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
    )
    selected = tuple(
        company
        for company in COMPANIES
        if not args.company_code or company.code in args.company_code
    )
    client = PccClient(settings)
    collector = Collector(client, settings)
    results = [collector.collect_company(company) for company in selected]
    output_path = write_excel(settings.output_path, results, settings)

    totals = {
        "決標公告": sum(len(result.awards) for result in results),
        "公開招標公告": sum(len(result.tenders) for result in results),
        "無法決標公告": sum(len(result.failed) for result in results),
        "錯誤": sum(len(result.errors) for result in results),
    }
    LOGGER.info(
        "完成：決標 %s、招標 %s、無法決標 %s、錯誤 %s；輸出 %s",
        totals["決標公告"],
        totals["公開招標公告"],
        totals["無法決標公告"],
        totals["錯誤"],
        output_path,
    )
    return output_path


def main(argv: Sequence[str] | None = None) -> int:
    try:
        args = parse_args(argv)
        run(args)
    except (ValueError, PccApiError) as exc:
        LOGGER.error("執行失敗：%s", exc)
        return 1
    except KeyboardInterrupt:
        LOGGER.error("使用者中止執行。")
        return 130
    return 0


if __name__ == "__main__":
    sys.exit(main())
