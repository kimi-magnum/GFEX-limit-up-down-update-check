#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Download GFEX daily trading parameters and compare with the previous file."""

from __future__ import annotations

import argparse
import ctypes
import json
import logging
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

import pandas as pd
import requests
from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
LOG_DIR = BASE_DIR / "logs"

PAGE_URL = "http://www.gfex.com.cn/gfex/rjycs/ywcs.shtml"
CONTRACT_INFO_PAGE_URL = "http://www.gfex.com.cn/gfex/hyxx/ywcs.shtml"
API_URL = "http://www.gfex.com.cn/u/interfacesWebTtQueryTradPara/loadDayList"
CONTRACT_INFO_URL = "http://www.gfex.com.cn/u/interfacesWebTtQueryContractInfo/loadList"
HOLIDAY_URL = "http://www.gfex.com.cn/u/interfacesWebContract/isholiday"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    ),
    "Referer": PAGE_URL,
    "Origin": "http://www.gfex.com.cn",
    "X-Requested-With": "XMLHttpRequest",
}

FUTURES_COLUMNS = [
    ("contractId", "合约"),
    ("specBuyRate", "投机保证金比例"),
    ("specBuy", "投机保证金金额(元/手)"),
    ("hedgeBuyRate", "套保保证金比例"),
    ("hedgeBuy", "套保保证金金额(元/手)"),
    ("riseLimitRate", "涨跌停板比例"),
    ("riseLimit", "涨停板价位(元)"),
    ("fallLimit", "跌停板价位(元)"),
    ("agentTotBuyPosiQuota", "限仓模式"),
    ("selfTotBuySerLimit", "非期货公司会员"),
    ("clientBuySerLimit", "客户"),
]

COMPARE_SHEET = "期货"
COMPARE_FIELDS = ("合约", "涨跌停板比例")

# Official GFEX futures variety listing/delisting dates (YYYYMMDD).
# Update delist_date when the exchange announces a variety exit.
VARIETY_KEY_DATES = [
    {"variety": "工业硅", "list_date": "20221222", "delist_date": None},
    {"variety": "碳酸锂", "list_date": "20230721", "delist_date": None},
    {"variety": "多晶硅", "list_date": "20241226", "delist_date": None},
    {"variety": "铂", "list_date": "20251127", "delist_date": None},
    {"variety": "钯", "list_date": "20251127", "delist_date": None},
]


def setup_logging() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_file = LOG_DIR / f"run_{datetime.now():%Y%m%d}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )
    return logging.getLogger("gfex_update")


def create_session() -> requests.Session:
    session = requests.Session()
    session.get(PAGE_URL, headers=HEADERS, timeout=30)
    return session


def create_contract_info_session() -> requests.Session:
    session = requests.Session()
    headers = {
        **HEADERS,
        "Referer": CONTRACT_INFO_PAGE_URL,
    }
    session.get(CONTRACT_INFO_PAGE_URL, headers=headers, timeout=30)
    session.headers.update(headers)
    return session


def fetch_futures_contract_info(session: requests.Session) -> list[dict[str, Any]]:
    response = session.post(
        CONTRACT_INFO_URL,
        data={"variety": "", "trade_type": "0"},
        timeout=60,
    )
    response.raise_for_status()
    payload = response.json()
    if payload.get("code") != "0":
        raise RuntimeError(f"Contract info API error: {payload.get('msg', payload)}")
    return payload.get("data") or []


def watch_dates() -> dict[str, str]:
    today = datetime.now()
    tomorrow = today + timedelta(days=1)
    return {
        "today": today.strftime("%Y%m%d"),
        "tomorrow": tomorrow.strftime("%Y%m%d"),
    }


def normalize_trade_date(value: Any) -> str | None:
    if value in (None, ""):
        return None
    text = str(value).strip()
    if len(text) == 8 and text.isdigit():
        return text
    if len(text) == 10 and text[4] == "-" and text[7] == "-":
        return text.replace("-", "")
    return text


def format_watch_label(label: str, date_value: str) -> str:
    return f"{label} ({date_value[:4]}-{date_value[4:6]}-{date_value[6:8]})"


def collect_variety_key_events(watch: dict[str, str]) -> dict[str, list[dict[str, str]]]:
    events: dict[str, list[dict[str, str]]] = {"today": [], "tomorrow": []}

    for item in VARIETY_KEY_DATES:
        variety = item["variety"]
        for label_key, date_key in (("today", "today"), ("tomorrow", "tomorrow")):
            target_date = watch[date_key]
            if item.get("list_date") == target_date:
                events[label_key].append(
                    {"kind": "variety_list", "variety": variety, "date": target_date}
                )
            if item.get("delist_date") == target_date:
                events[label_key].append(
                    {"kind": "variety_delist", "variety": variety, "date": target_date}
                )

    return events


def collect_contract_events(
    contracts: list[dict[str, Any]], watch: dict[str, str]
) -> dict[str, list[dict[str, str]]]:
    events: dict[str, list[dict[str, str]]] = {"today": [], "tomorrow": []}
    seen: set[tuple[str, str, str, str]] = set()

    for row in contracts:
        variety = str(row.get("variety") or row.get("varietyEn") or "未知品种")
        contract_id = str(row.get("contractId") or "")
        start_date = normalize_trade_date(row.get("startTradeDate"))
        end_date = normalize_trade_date(row.get("endTradeDate"))

        for label_key, date_key in (("today", "today"), ("tomorrow", "tomorrow")):
            target_date = watch[date_key]
            if start_date == target_date:
                key = (label_key, "contract_list", variety, contract_id)
                if key not in seen:
                    seen.add(key)
                    events[label_key].append(
                        {
                            "kind": "contract_list",
                            "variety": variety,
                            "contract": contract_id,
                            "date": target_date,
                        }
                    )
            if end_date == target_date:
                key = (label_key, "contract_delist", variety, contract_id)
                if key not in seen:
                    seen.add(key)
                    events[label_key].append(
                        {
                            "kind": "contract_delist",
                            "variety": variety,
                            "contract": contract_id,
                            "date": target_date,
                        }
                    )

    return events


def collect_listing_delisting_events(session: requests.Session) -> dict[str, Any]:
    watch = watch_dates()
    contracts = fetch_futures_contract_info(session)
    events = collect_variety_key_events(watch)

    for label_key, items in collect_contract_events(contracts, watch).items():
        events[label_key].extend(items)

    for label_key in ("today", "tomorrow"):
        events[label_key].sort(
            key=lambda item: (
                item["kind"],
                item.get("variety", ""),
                item.get("contract", ""),
            )
        )

    return {
        "watch_dates": watch,
        "events": events,
        "has_events": bool(events["today"] or events["tomorrow"]),
    }


def format_event_line(item: dict[str, str]) -> str:
    if item["kind"] == "variety_list":
        return f"品种「{item['variety']}」上市日"
    if item["kind"] == "variety_delist":
        return f"品种「{item['variety']}」退市日"
    if item["kind"] == "contract_list":
        return f"品种「{item['variety']}」合约 {item['contract']} 开始交易"
    return f"品种「{item['variety']}」合约 {item['contract']} 最后交易日"


def format_listing_delisting_message(info: dict[str, Any]) -> str:
    lines = ["【上市/退市提醒】"]
    watch = info["watch_dates"]
    events = info["events"]

    for label_key, label_name in (("today", "今天"), ("tomorrow", "明天")):
        day_events = events[label_key]
        if not day_events:
            continue
        lines.append(format_watch_label(label_name, watch[label_key]) + ":")
        lines.extend(f"- {format_event_line(item)}" for item in day_events)

    return "\n".join(lines)


def get_effective_trade_date(session: requests.Session, start: datetime | None = None) -> str:
    """Return the next trading date label used by the GFEX page."""
    current = (start or datetime.now()).strftime("%Y-%m-%d")
    for _ in range(14):
        trade_date = current.replace("-", "")
        response = session.post(
            HOLIDAY_URL,
            data={"trade_date": trade_date},
            headers=HEADERS,
            timeout=30,
        )
        response.raise_for_status()
        payload = response.json()
        if payload.get("code") == "0" and str(payload.get("data")) == "0":
            return trade_date
        current = (datetime.strptime(current, "%Y-%m-%d") + timedelta(days=1)).strftime(
            "%Y-%m-%d"
        )
    raise RuntimeError("Unable to determine the effective trading date within 14 days.")


def fetch_trade_params(session: requests.Session) -> list[dict[str, Any]]:
    response = session.post(
        API_URL,
        data={"trade_type": "0", "variety": ""},
        headers=HEADERS,
        timeout=60,
    )
    response.raise_for_status()
    payload = response.json()
    if payload.get("code") != "0":
        raise RuntimeError(f"API error: {payload.get('msg', payload)}")
    data = payload.get("data") or []
    if not data:
        raise RuntimeError("API returned empty daily trading parameters.")
    return data


def format_limit_mode(_: Any) -> str:
    return "分开限仓"


def format_position_limit(value: Any) -> Any:
    if value in (None, ""):
        return ""
    return value


def rows_to_futures_dataframe(rows: list[dict[str, Any]]) -> pd.DataFrame:
    filtered = [row for row in rows if str(row.get("tradeType")) == "0"]
    records: list[dict[str, Any]] = []

    for row in filtered:
        record: dict[str, Any] = {}
        for field, title in FUTURES_COLUMNS:
            if field == "agentTotBuyPosiQuota":
                record[title] = format_limit_mode(row.get(field))
            elif field in {"selfTotBuySerLimit", "clientBuySerLimit"}:
                record[title] = format_position_limit(row.get(field))
            else:
                record[title] = row.get(field)
        records.append(record)

    return pd.DataFrame(records, columns=[title for _, title in FUTURES_COLUMNS])


def save_workbook(path: Path, futures: pd.DataFrame, trade_date: str) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        futures.to_excel(writer, sheet_name=COMPARE_SHEET, index=False)
        summary = pd.DataFrame(
            {
                "字段": ["交易日", "期货合约数", "导出时间"],
                "值": [
                    trade_date,
                    len(futures),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ],
            }
        )
        summary.to_excel(writer, sheet_name="元数据", index=False)


def normalize_rate(value: Any) -> float | None:
    if value in (None, ""):
        return None
    return float(value)


def load_compare_data(path: Path) -> dict[str, float | None]:
    """Load futures contract -> riseLimitRate mapping."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    contracts: dict[str, float | None] = {}

    if COMPARE_SHEET not in workbook.sheetnames:
        workbook.close()
        return contracts

    sheet = workbook[COMPARE_SHEET]
    rows = list(sheet.iter_rows(values_only=True))
    if rows:
        headers = [str(item) if item is not None else "" for item in rows[0]]
        contract_idx = headers.index(COMPARE_FIELDS[0])
        rate_idx = headers.index(COMPARE_FIELDS[1])

        for row in rows[1:]:
            contract = row[contract_idx]
            if contract in (None, ""):
                continue
            contracts[str(contract)] = normalize_rate(row[rate_idx])

    workbook.close()
    return contracts


def compare_key_fields(
    current_file: Path, previous_file: Path
) -> list[dict[str, Any]]:
    current_contracts = load_compare_data(current_file)
    previous_contracts = load_compare_data(previous_file)
    changes: list[dict[str, Any]] = []
    current_set = set(current_contracts)
    previous_set = set(previous_contracts)

    for contract in sorted(current_set - previous_set):
        changes.append(
            {
                "type": "added",
                "contract": contract,
                "current_rate": current_contracts[contract],
            }
        )

    for contract in sorted(previous_set - current_set):
        changes.append(
            {
                "type": "removed",
                "contract": contract,
                "previous_rate": previous_contracts[contract],
            }
        )

    for contract in sorted(current_set & previous_set):
        current_rate = current_contracts[contract]
        previous_rate = previous_contracts[contract]
        if current_rate != previous_rate:
            changes.append(
                {
                    "type": "rate_changed",
                    "contract": contract,
                    "previous_rate": previous_rate,
                    "current_rate": current_rate,
                }
            )

    return changes


def format_changes(changes: list[dict[str, Any]], limit: int = 8) -> str:
    lines: list[str] = []
    for item in changes[:limit]:
        if item["type"] == "added":
            lines.append(
                f"新增合约 {item['contract']}，涨跌停板比例 {item['current_rate']}"
            )
        elif item["type"] == "removed":
            lines.append(
                f"移除合约 {item['contract']}，原涨跌停板比例 {item['previous_rate']}"
            )
        else:
            lines.append(
                f"{item['contract']} 涨跌停板比例 "
                f"{item['previous_rate']} -> {item['current_rate']}"
            )

    if len(changes) > limit:
        lines.append(f"... 还有 {len(changes) - limit} 项变更")
    return "\n".join(lines)


def find_previous_file(current_file: Path) -> Path | None:
    files = sorted(
        [path for path in DATA_DIR.glob("日交易参数_*.xlsx") if path != current_file],
        key=lambda item: item.name,
        reverse=True,
    )
    return files[0] if files else None


def show_alert(title: str, message: str) -> None:
    try:
        ctypes.windll.user32.MessageBoxW(0, message, title, 0x30)
    except Exception:
        logging.getLogger("gfex_update").warning("Unable to show Windows popup alert.")


def compare_with_previous(current_file: Path, logger: logging.Logger) -> dict[str, Any]:
    previous_file = find_previous_file(current_file)
    result = {
        "status": "skipped",
        "message": "No previous file found; comparison skipped.",
        "current_file": str(current_file),
        "previous_file": None,
    }
    if previous_file is None:
        logger.info(result["message"])
        return result

    result["previous_file"] = str(previous_file)
    changes = compare_key_fields(current_file, previous_file)
    result["changes"] = changes
    result["compare_fields"] = list(COMPARE_FIELDS)

    if not changes:
        result["status"] = "passed"
        result["message"] = (
            f"Passed: 合约与涨跌停板比例均与上一份文件一致 ({previous_file.name})。"
        )
        logger.info(result["message"])
    else:
        result["status"] = "changed"
        result["message"] = (
            f"Alert: 合约或涨跌停板比例发生变化，共 {len(changes)} 项 "
            f"(对比文件: {previous_file.name})。"
        )
        logger.warning(result["message"])
        for line in format_changes(changes, limit=20).splitlines():
            logger.warning(line)

    return result


def format_change_alert_message(current_file: Path, previous_file: Path, changes: list[dict[str, Any]]) -> str:
    return (
        "【参数变更提醒】\n"
        "检测到合约或涨跌停板比例变化：\n\n"
        f"今日: {current_file.name}\n"
        f"对比: {previous_file.name}\n\n"
        f"{format_changes(changes)}"
    )


def build_popup_message(
    compare_result: dict[str, Any],
    listing_info: dict[str, Any],
) -> str | None:
    sections: list[str] = []

    if compare_result.get("status") == "changed":
        current_file = Path(compare_result["current_file"])
        previous_file = Path(str(compare_result["previous_file"]))
        sections.append(
            format_change_alert_message(
                current_file,
                previous_file,
                compare_result.get("changes") or [],
            )
        )

    if listing_info.get("has_events"):
        sections.append(format_listing_delisting_message(listing_info))

    if not sections:
        return None
    return "\n\n".join(sections)


def log_listing_delisting_events(logger: logging.Logger, listing_info: dict[str, Any]) -> None:
    if not listing_info.get("has_events"):
        return
    logger.info(format_listing_delisting_message(listing_info))


def write_result(result: dict[str, Any]) -> None:
    result_path = LOG_DIR / f"compare_{datetime.now():%Y%m%d_%H%M%S}.json"
    result_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    result_path = LOG_DIR / f"compare_{datetime.now():%Y%m%d_%H%M%S}.json"
    result_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")


def done_marker_path(trade_date: str) -> Path:
    return LOG_DIR / f"done_{trade_date}.json"


def is_already_completed(trade_date: str) -> bool:
    marker = done_marker_path(trade_date)
    if not marker.exists():
        return False
    try:
        payload = json.loads(marker.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return False
    return payload.get("trade_date") == trade_date


def mark_completed(trade_date: str, compare_result: dict[str, Any]) -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    payload = {
        "trade_date": trade_date,
        "completed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "compare_status": compare_result.get("status"),
        "output_file": compare_result.get("current_file"),
    }
    done_marker_path(trade_date).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def run(show_popup_on_pass: bool = False, force: bool = False) -> int:
    logger = setup_logging()
    logger.info("Starting GFEX daily parameter update.")

    try:
        session = create_session()
        trade_date = get_effective_trade_date(session)

        if not force and is_already_completed(trade_date):
            logger.info(
                "Today's task already completed for trade date %s; skipping this run.",
                trade_date,
            )
            return 0

        rows = fetch_trade_params(session)
        futures = rows_to_futures_dataframe(rows)

        contract_info_session = create_contract_info_session()
        listing_info = collect_listing_delisting_events(contract_info_session)

        output_file = DATA_DIR / f"日交易参数_{trade_date}.xlsx"
        save_workbook(output_file, futures, trade_date)
        logger.info(
            "Saved %s (futures=%s).",
            output_file.name,
            len(futures),
        )

        compare_result = compare_with_previous(output_file, logger)
        compare_result["trade_date"] = trade_date
        compare_result["futures_count"] = len(futures)
        compare_result["listing_events"] = listing_info
        log_listing_delisting_events(logger, listing_info)
        write_result(compare_result)
        mark_completed(trade_date, compare_result)

        popup_message = build_popup_message(compare_result, listing_info)
        if popup_message:
            show_alert("GFEX 日交易参数提醒", popup_message)
        elif show_popup_on_pass and compare_result["status"] == "passed":
            show_alert("GFEX 日交易参数检查", compare_result["message"])

        if compare_result["status"] == "changed":
            return 2
        if compare_result["status"] == "skipped":
            return 0
        return 0
    except Exception as exc:
        logger.exception("Task failed: %s", exc)
        show_alert("GFEX 日交易参数任务失败", str(exc))
        return 1


def main() -> None:
    parser = argparse.ArgumentParser(description="Download and compare GFEX daily trading parameters.")
    parser.add_argument(
        "--show-pass-popup",
        action="store_true",
        help="Show a popup when comparison passes.",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Run even if today's task was already completed.",
    )
    args = parser.parse_args()
    sys.exit(run(show_popup_on_pass=args.show_pass_popup, force=args.force))


if __name__ == "__main__":
    main()
