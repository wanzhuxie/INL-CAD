from __future__ import annotations

"""Turn-2 analysis: rebuilds the analysis sheet and the accumulated statistics.

Reads plan + results from the turn-2 workbook, scores every answer with the same rules as
turn 1 (semantic equality + the general instruction-equivalence rule) and writes a 26-column analysis in the
same layout as the reference sheets. No configuration names are used.
"""
import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR / "analysis_lib"))

import analyze_first_round as m  # noqa: E402
from protocol_utils import ensure_file_available, write_dataframe_to_sheet  # noqa: E402

ANALYSIS_COLS = [
    "source", "case_id", "source_row", "failure_type", "conversation_id",
    "expected_instruction", "first_natural_language", "first_result", "supplement_query",
    "answer", "prompt_tokens", "completion_tokens", "total_tokens", "llm_latency_ms",
    "client_elapsed_ms", "http_status", "error", "requested_at", "is_correct",
    "answer_class", "failure_type_2", "diff_detail_2", "expected_function",
    "answer_function", None, None,
]
ACC_COLS = ["run_file", "execute_total", "round1 correct", "round1 accuracy", "error count",
            "round2 correct", "round2 accumulated correct", "round2 accumulated accuracy"]
RUNS = [f"Test_{i}" for i in range(1, 6)]


def score_answer(expected_raw, answer_raw, case_id):
    expected = m.parse_json(expected_raw)
    answer = m.parse_json(answer_raw)
    answer_class = m.classify_answer(answer_raw)
    expected_fn = expected.get("Function") if isinstance(expected, dict) else None
    answer_fn = answer.get("Function") if isinstance(answer, dict) else None

    semantic = manual = correct = False
    failure_type, diff = "OK", ""

    if answer_class == "json":
        semantic, manual = m.semantic_equal_review(expected, answer)
    correct = semantic
    if not correct and answer_class == "json" and m.instructions_equivalent(expected, answer):
        correct = manual = True
        diff = "equivalence rule: equivalent instruction"

    if not correct:
        if answer_class == "warning":
            failure_type = "should_execute_but_warning"
            diff = "answer is a warning instead of a JSON call"
        elif answer_class != "json":
            failure_type = "unparseable_or_empty"
            diff = f"answer_class={answer_class}"
        elif isinstance(expected, dict) and isinstance(answer, dict):
            failure_type = ("wrong_function" if expected_fn != answer_fn
                            else "right_function_wrong_arguments")
            diff = "; ".join(m.diff_fields(expected, answer))
        elif isinstance(answer, list):
            failure_type = "right_function_wrong_arguments"
            diff = "answer is a JSON array that is not equivalent to the reference instruction"

    return {
        "is_correct": bool(correct),
        "answer_class": answer_class,
        "failure_type_2": failure_type,
        "diff_detail_2": diff,
        "expected_function": expected_fn,
        "answer_function": answer_fn,
    }


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", default=str(BASE_DIR), help="folder holding turn1/2/3 result workbooks")
    ap.add_argument("--overwrite", action="store_true", help="replace existing analysis/accumulated statistics")
    args = ap.parse_args()

    data_dir = Path(args.dir).resolve()
    turn1_path = data_dir / "turn1_results.xlsx"
    turn2_path = data_dir / "turn2_results.xlsx"
    ensure_file_available(turn2_path)
    if not turn2_path.exists():
        raise SystemExit(f"missing {turn2_path}")

    wb = load_workbook(turn2_path)
    if not args.overwrite:
        for sheet in ("analysis", "accumulated statistics"):
            if sheet in wb.sheetnames:
                raise SystemExit(f"{sheet} already exists; pass --overwrite to regenerate")
    if "plan" not in wb.sheetnames or "results" not in wb.sheetnames:
        raise SystemExit("turn2_results.xlsx needs 'plan' and 'results' sheets")

    plan = pd.read_excel(turn2_path, sheet_name="plan")
    results = pd.read_excel(turn2_path, sheet_name="results")

    plan = plan.rename(columns={"natural_language": "first_natural_language",
                                "answer": "first_result"})
    plan_cols = ["source", "source_row", "case_id", "conversation_id",
                 "first_natural_language", "expected_instruction", "first_result",
                 "failure_type", "supplement_query"]
    res_cols = ["source", "case_id", "conversation_id", "answer", "prompt_tokens",
                "completion_tokens", "total_tokens", "llm_latency_ms", "client_elapsed_ms",
                "http_status", "error"]
    if "requested_at" in results.columns:
        res_cols.append("requested_at")

    merged = results[res_cols].merge(
        plan[plan_cols], on=["source", "case_id", "conversation_id"], how="left"
    )
    if len(merged) != len(results):
        print(
            f"WARNING: plan/results merge changed the row count ({len(results)} -> {len(merged)}); "
            "check duplicate (source, case_id, conversation_id) keys"
        )
    missing = merged[merged["expected_instruction"].isna()]
    if len(missing):
        print(
            "WARNING: results rows without a matching plan row are scored as failures: "
            + ", ".join(map(str, missing["case_id"].head(10)))
        )

    rows = []
    for r in merged.itertuples(index=False):
        s = score_answer(r.expected_instruction, r.answer, r.case_id)
        rows.append({
            "source": r.source,
            "case_id": r.case_id,
            "source_row": getattr(r, "source_row", None),
            "failure_type": getattr(r, "failure_type", None),
            "conversation_id": r.conversation_id,
            "expected_instruction": r.expected_instruction,
            "first_natural_language": getattr(r, "first_natural_language", None),
            "first_result": getattr(r, "first_result", None),
            "supplement_query": getattr(r, "supplement_query", None),
            "answer": r.answer,
            "prompt_tokens": getattr(r, "prompt_tokens", None),
            "completion_tokens": getattr(r, "completion_tokens", None),
            "total_tokens": getattr(r, "total_tokens", None),
            "llm_latency_ms": getattr(r, "llm_latency_ms", None),
            "client_elapsed_ms": getattr(r, "client_elapsed_ms", None),
            "http_status": getattr(r, "http_status", None),
            "error": getattr(r, "error", None),
            "requested_at": getattr(r, "requested_at", None),
            **s,
        })

    analysis = pd.DataFrame(rows, columns=ANALYSIS_COLS)
    write_dataframe_to_sheet(wb, "analysis", analysis)

    first_stats = pd.read_excel(turn1_path, sheet_name="statistics")
    first_stats = first_stats[first_stats.run_file.isin(RUNS)]
    acc_rows = []
    for run in RUNS:
        first_correct = int(first_stats.loc[first_stats.run_file == run, "execute_correct"].sum())
        total = int(first_stats.loc[first_stats.run_file == run, "execute_total"].sum())
        second_correct = int(analysis.loc[analysis.source == run, "is_correct"].sum())
        acc_rows.append({
            "run_file": run,
            "execute_total": total,
            "round1 correct": first_correct,
            "round1 accuracy": first_correct / total,
            "error count": total - first_correct,
            "round2 correct": second_correct,
            "round2 accumulated correct": first_correct + second_correct,
            "round2 accumulated accuracy": (first_correct + second_correct) / total,
        })
    acc = pd.DataFrame(acc_rows, columns=ACC_COLS)
    total = int(acc.execute_total.sum())
    r1 = int(acc["round1 correct"].sum())
    r2 = int(acc["round2 correct"].sum())
    acc.loc[len(acc)] = {
        "run_file": "Overall",
        "execute_total": total,
        "round1 correct": r1,
        "round1 accuracy": r1 / total,
        "error count": total - r1,
        "round2 correct": r2,
        "round2 accumulated correct": r1 + r2,
        "round2 accumulated accuracy": (r1 + r2) / total,
    }
    write_dataframe_to_sheet(wb, "accumulated statistics", acc)
    wb.save(turn2_path)
    print(f"wrote turn-2 analysis ({len(analysis)} rows) and accumulated statistics to {turn2_path}")


if __name__ == "__main__":
    main()
