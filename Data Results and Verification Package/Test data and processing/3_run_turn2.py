from __future__ import annotations

import os
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from protocol_utils import append_dataframe_to_sheet, call_dify, ensure_file_available, ensure_sheet_absent


BASE_DIR = Path(__file__).resolve().parent
TEST_DIR = BASE_DIR
TURN2_PATH = TEST_DIR / "turn2_results.xlsx"

'''
My Docker Dify INLCAD (with catalog): 
	http://127.0.0.1/v1/chat-messages
	app-bP0kaAxUvLkd2Ss57C58TnIU

My Docker Dify INLCAD (with knowledgebase): 
	http://127.0.0.1/v1/chat-messages
	app-5k1eUOm1koc2PAJhKlPAGy8X

My Cloud Dify INLCAD (with knowledgebase): 
	https://api.dify.ai/v1/chat-messages
	app-BDwWjf59n4mqhCI6A0ZBaqTn
'''

API_URL = os.environ.get("INCAD_API_URL", "http://127.0.0.1/v1/chat-messages")
API_KEY = os.environ.get("INCAD_API_KEY", "app-bP0kaAxUvLkd2Ss57C58TnIU")
USER = os.environ.get("INCAD_USER", "Test001")
TIMEOUT = float(os.environ.get("INCAD_TIMEOUT", "60"))
WORKERS = int(os.environ.get("INCAD_WORKERS", "10"))
SAVE_EVERY = int(os.environ.get("INCAD_SAVE_EVERY", "50"))


def main() -> None:
    ensure_file_available(TURN2_PATH)
    if not TURN2_PATH.exists():
        raise SystemExit("turn2_results.xlsx 不存在。")

    wb = load_workbook(TURN2_PATH)
    ensure_sheet_absent(wb, "results", "第二轮 result")
    if "plan" not in wb.sheetnames:
        raise SystemExit("turn2_results.xlsx 缺少 plan Sheet。")

    plan = pd.read_excel(TURN2_PATH, sheet_name="plan")
    rows = []

    def work(row):
        has_conv = pd.notna(row.get("conversation_id")) and str(row.get("conversation_id") or "").strip()
        conversation_id = str(row.get("conversation_id") or "").strip() if has_conv else ""
        if has_conv:
            query = str(row.get("supplement_query") or "").strip()
            if not query:
                query = str(row.get("natural_language") or "").strip()
        else:
            query = str(row.get("natural_language") or "").strip()
        if not query:
            raise ValueError(
                f"empty query for case {row.get('case_id')} ({row.get('source')})"
            )
        info = call_dify(query, conversation_id, API_URL, API_KEY, USER, TIMEOUT)
        return {
            "source": row.get("source"),
            "case_id": row.get("case_id"),
            "conversation_id": conversation_id,
            "supplement_query": query,
            **info,
        }

    with ThreadPoolExecutor(max_workers=WORKERS) as executor:
        for idx, result in enumerate(executor.map(work, plan.to_dict("records")), start=1):
            print(
                f"[{idx}/{len(plan)}] case={result['case_id']} "
                f"conv={result.get('conversation_id')} "
                f"status={result.get('http_status')} "
                f"prompt_tokens={result.get('prompt_tokens')} "
                f"completion_tokens={result.get('completion_tokens')} "
                f"total_tokens={result.get('total_tokens')} "
                f"llm_ms={result.get('llm_latency_ms')} "
                f"client_ms={result.get('client_elapsed_ms')}"
            )
            rows.append(result)
            if len(rows) >= SAVE_EVERY:
                append_dataframe_to_sheet(wb, "results", pd.DataFrame(rows))
                wb.save(TURN2_PATH)
                print(f"  -> incremental save ({len(rows)} rows): {TURN2_PATH}")
                rows.clear()

    if rows:
        append_dataframe_to_sheet(wb, "results", pd.DataFrame(rows))
    wb.save(TURN2_PATH)
    print("wrote turn2 result sheet")


if __name__ == "__main__":
    main()
