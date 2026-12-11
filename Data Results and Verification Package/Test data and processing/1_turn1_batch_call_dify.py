from __future__ import annotations

import os
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

from protocol_utils import append_dataframe_to_sheet, call_dify, ensure_file_available, next_turn1_sheet


BASE_DIR = Path(__file__).resolve().parent
TEST_DIR = BASE_DIR
INPUT_PATH = TEST_DIR / "Test data.xlsx"
OUTPUT_PATH = TEST_DIR / "turn1_results.xlsx"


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
WORKERS = int(os.environ.get("INCAD_WORKERS", "16"))
SAVE_EVERY = int(os.environ.get("INCAD_SAVE_EVERY", "50"))

COLUMNS = [
    "case_id",
    "conversation_id",
    "answer",
    "prompt_tokens",
    "completion_tokens",
    "total_tokens",
    "llm_latency_ms",
    "client_elapsed_ms",
    "http_status",
    "error",
    "requested_at",
]


def call_one(query: str) -> dict:
    info = call_dify(query, "", API_URL, API_KEY, USER, TIMEOUT)
    info["requested_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return info


def main() -> None:
    ensure_file_available(OUTPUT_PATH)
    df = pd.read_excel(INPUT_PATH)

    if OUTPUT_PATH.exists():
        wb = load_workbook(OUTPUT_PATH)
    else:
        wb = Workbook()
        wb.active.title = "placeholder"

    sheet_name = next_turn1_sheet(wb)
    if "placeholder" in wb.sheetnames and len(wb.sheetnames) == 1:
        del wb["placeholder"]

    jobs = [str(v) for v in df["natural_language"].tolist()]
    rows = []
    with ThreadPoolExecutor(max_workers=WORKERS) as executor:
        for idx, info in enumerate(executor.map(call_one, jobs), start=1):
            case_id = df.iloc[idx - 1]["case_id"]
            rows.append({"case_id": case_id, **info})
            print(
                f"[{idx}/{len(jobs)}] case={case_id} "
                f"conv={info.get('conversation_id')} "
                f"status={info.get('http_status')} error={info.get('error') or 'OK'} "
                f"prompt_tokens={info.get('prompt_tokens')} "
                f"completion_tokens={info.get('completion_tokens')} "
                f"total_tokens={info.get('total_tokens')} "
                f"llm_ms={info.get('llm_latency_ms')} "
                f"client_ms={info.get('client_elapsed_ms')}"
            )
            if len(rows) >= SAVE_EVERY:
                chunk = pd.DataFrame(rows, columns=COLUMNS)
                append_dataframe_to_sheet(wb, sheet_name, chunk)
                wb.save(OUTPUT_PATH)
                print(f"  -> incremental save ({len(rows)} rows): {OUTPUT_PATH}")
                rows.clear()

    if rows:
        result_df = pd.DataFrame(rows, columns=COLUMNS)
        append_dataframe_to_sheet(wb, sheet_name, result_df)
    wb.save(OUTPUT_PATH)
    print(f"wrote sheet={sheet_name} to {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
