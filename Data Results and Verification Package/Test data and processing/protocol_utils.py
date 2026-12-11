from __future__ import annotations

import json
import time
from pathlib import Path
from typing import Any, Dict

try:  # only the API-calling helpers need it; the analysis scripts do not
    import requests
except ModuleNotFoundError:  # pragma: no cover
    requests = None
from openpyxl import load_workbook


def is_file_locked(path: Path) -> bool:
    if not path.exists():
        return False
    try:
        with path.open("a"):
            return False
    except PermissionError:
        return True


def ensure_file_available(path: Path) -> None:
    if is_file_locked(path):
        raise PermissionError(
            f"文件被占用，请先关闭 Excel 文件: {path}"
        )


def ensure_sheet_absent(wb, sheet_name: str, label: str) -> None:
    if sheet_name in wb.sheetnames:
        raise SystemExit(f"{label} 已存在，停止运行（请删除该 Sheet 或改用新的工作簿副本，以免覆盖原始结果）。Sheet: {sheet_name}")


def next_turn1_sheet(wb) -> str:
    for idx in range(1, 6):
        name = f"Test_{idx}"
        if name not in wb.sheetnames:
            return name
    raise SystemExit("第一轮结果已经包含 Test_1 到 Test_5，停止运行。")


def parse_number(value: Any) -> float | None:
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def compact_json_text(text: str) -> str:
    try:
        return json.dumps(json.loads(text), ensure_ascii=False, separators=(",", ":"))
    except (json.JSONDecodeError, TypeError):
        return text


def call_dify(
    query: str,
    conversation_id: str,
    api_url: str,
    api_key: str,
    user: str,
    timeout: float,
) -> Dict[str, Any]:
    if requests is None:
        raise ModuleNotFoundError(
            "The API-calling scripts need the 'requests' package (pip install requests)."
        )
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json; charset=utf-8",
    }
    body = {
        "inputs": {},
        "query": query,
        "response_mode": "blocking",
        "conversation_id": conversation_id,
        "user": user,
    }
    result = {
        "conversation_id": conversation_id,
        "answer": "",
        "prompt_tokens": None,
        "completion_tokens": None,
        "total_tokens": None,
        "llm_latency_ms": None,
        "client_elapsed_ms": None,
        "http_status": None,
        "error": "",
    }
    start = time.perf_counter()
    try:
        response = requests.post(url=api_url, json=body, headers=headers, timeout=timeout)
        result["client_elapsed_ms"] = round((time.perf_counter() - start) * 1000, 2)
        result["http_status"] = response.status_code
        if response.status_code != 200:
            result["error"] = f"HTTP {response.status_code}: {response.text[:300]}"
            return result
        payload = response.json()
        result["conversation_id"] = payload.get("conversation_id") or conversation_id
        answer = payload.get("answer", "")
        if not isinstance(answer, str):
            answer = json.dumps(answer, ensure_ascii=False, separators=(",", ":"))
        else:
            answer = compact_json_text(answer)
        metadata = payload.get("metadata") or {}
        usage = metadata.get("usage") or {}
        latency = parse_number(usage.get("latency"))
        result.update(
            {
                "answer": answer,
                "prompt_tokens": parse_number(usage.get("prompt_tokens")),
                "completion_tokens": parse_number(usage.get("completion_tokens")),
                "total_tokens": parse_number(usage.get("total_tokens")),
                "llm_latency_ms": round(latency * 1000, 2)
                if latency is not None
                else None,
            }
        )
    except Exception as exc:
        result["client_elapsed_ms"] = round((time.perf_counter() - start) * 1000, 2)
        result["error"] = f"{type(exc).__name__}: {exc}"
    return result


def write_dataframe_to_sheet(wb, sheet_name: str, df) -> None:
    import pandas as pd

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))


def append_dataframe_to_sheet(wb, sheet_name: str, df) -> None:
    if sheet_name not in wb.sheetnames:
        ws = wb.create_sheet(sheet_name)
        ws.append(list(df.columns))
    else:
        ws = wb[sheet_name]
    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))
