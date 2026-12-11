from __future__ import annotations

"""Turn-1 analysis: builds the analysis/statistics sheets and (on a fresh run) the turn-2 plan.

Works on any result folder; no configuration names are used. The three scoring columns are
is_semantic_equal, manual_review_correct and is_metric_correct; the equivalence rule is a
general, case-independent rule implemented in analysis_lib/analyze_first_round.py.
"""
import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR / "analysis_lib"))

import analyze_first_round as m  # noqa: E402
from protocol_utils import ensure_file_available, write_dataframe_to_sheet  # noqa: E402

ANALYSIS_COLS = [
    "run_file", "source_row", "case_id", "group", "function_index", "function_name",
    "natural_language", "expected_behavior", "expected_instruction", "is_multiturn",
    "conversation_id", "answer", "prompt_tokens", "completion_tokens", "total_tokens",
    "llm_latency_ms", "client_elapsed_ms", "requested_at", "answer_class",
    "expected_function", "answer_function", "is_semantic_equal", "manual_review_correct",
    "is_metric_correct", "failure_type", "diff_detail", "supplement_query",
]
STATS_COLS = [
    "run_file", "total_cases", "execute_total", "execute_correct", "execute_correct_rate",
    "execute_warning", "execute_wrong_function", "execute_wrong_arguments",
    "execute_unparseable_or_empty", "clarify_total", "clarify_warning",
    "clarify_warning_rate", "reject_total", "reject_warning", "reject_warning_rate",
]
PLAN_COLS = ["turn", "source", "source_row", "case_id", "conversation_id",
             "natural_language", "expected_instruction", "answer", "failure_type",
             "supplement_query"]
RUNS = [f"Test_{i}" for i in range(1, 6)]


def analyze_case(g: dict, answer_raw: str, source_row: int) -> dict:
    case_id = g["case_id"]
    behavior = g["expected_behavior"]
    expected = m.parse_json(g["expected_instruction"])
    answer = m.parse_json(answer_raw)
    answer_class = m.classify_answer(answer_raw)
    expected_fn = expected.get("Function") if isinstance(expected, dict) else None
    answer_fn = answer.get("Function") if isinstance(answer, dict) else None

    semantic = manual = metric = False
    failure_type, diff = "OK", ""

    if behavior == "execute":
        if answer_class == "json":
            semantic, manual = m.semantic_equal_review(expected, answer)
        metric = semantic
        if not metric and answer_class == "json" and m.instructions_equivalent(expected, answer):
            metric = manual = True
            diff = "equivalence rule: equivalent instruction"
        if not metric:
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
    else:
        metric = answer_class == "warning"
        if not metric:
            failure_type = "unexpected_nonwarning"
            diff = f"answer_class={answer_class}"

    supplement = ""
    if behavior == "execute" and not metric:
        supplement = m.build_supplement_query(
            expected, answer, failure_type, str(g.get("natural_language") or ""), source_row
        )

    return {
        "case_id": case_id,
        "answer_class": answer_class,
        "expected_function": expected_fn,
        "answer_function": answer_fn,
        "is_semantic_equal": bool(semantic),
        "manual_review_correct": bool(manual),
        "is_metric_correct": bool(metric),
        "failure_type": failure_type,
        "diff_detail": diff,
        "supplement_query": supplement,
    }


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", default=str(BASE_DIR), help="folder holding turn1/2/3 result workbooks")
    ap.add_argument("--overwrite", action="store_true", help="replace existing analysis/statistics")
    args = ap.parse_args()

    data_dir = Path(args.dir).resolve()
    turn1_path = data_dir / "turn1_results.xlsx"
    turn2_path = data_dir / "turn2_results.xlsx"
    ensure_file_available(turn1_path)
    if not turn1_path.exists():
        raise SystemExit(f"missing {turn1_path}")

    wb = load_workbook(turn1_path)
    if not args.overwrite:
        for sheet in ("analysis", "statistics"):
            if sheet in wb.sheetnames:
                raise SystemExit(f"{sheet} already exists; pass --overwrite to regenerate")

    gt_rows = m.load_ground_truth_rows()
    records = []
    for sheet_name in RUNS:
        if sheet_name not in wb.sheetnames:
            raise SystemExit(f"missing sheet {sheet_name} in {turn1_path}")
        ws = wb[sheet_name]
        header = [c.value for c in ws[1]]
        for source_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
            if source_row > len(gt_rows):
                break
            g = gt_rows[source_row - 1]
            values = dict(zip(header, row))
            a = analyze_case(g, values.get("answer"), source_row)
            records.append({
                "run_file": sheet_name,
                "source_row": source_row,
                "case_id": g["case_id"],
                "group": g["group"],
                "function_index": g.get("function_index"),
                "function_name": g.get("function_name"),
                "natural_language": g.get("natural_language"),
                "expected_behavior": g.get("expected_behavior"),
                "expected_instruction": g.get("expected_instruction"),
                "is_multiturn": g.get("is_multiturn"),
                "conversation_id": values.get("conversation_id"),
                "answer": values.get("answer"),
                "prompt_tokens": values.get("prompt_tokens"),
                "completion_tokens": values.get("completion_tokens"),
                "total_tokens": values.get("total_tokens"),
                "llm_latency_ms": values.get("llm_latency_ms"),
                "client_elapsed_ms": values.get("client_elapsed_ms"),
                "requested_at": values.get("requested_at"),
                **{k: a[k] for k in ("answer_class", "expected_function", "answer_function",
                                     "is_semantic_equal", "manual_review_correct",
                                     "is_metric_correct", "failure_type", "diff_detail",
                                     "supplement_query")},
            })

    df = pd.DataFrame(records, columns=ANALYSIS_COLS)
    write_dataframe_to_sheet(wb, "analysis", df)

    stats_rows = []
    for run in RUNS:
        sub = df[df.run_file == run]
        ex = sub[sub.expected_behavior == "execute"]
        cl = sub[sub.expected_behavior == "clarify"]
        rj = sub[sub.expected_behavior == "reject"]
        stats_rows.append({
            "run_file": run,
            "total_cases": len(sub),
            "execute_total": len(ex),
            "execute_correct": int(ex.is_metric_correct.sum()),
            "execute_correct_rate": ex.is_metric_correct.mean(),
            "execute_warning": int((ex.failure_type == "should_execute_but_warning").sum()),
            "execute_wrong_function": int((ex.failure_type == "wrong_function").sum()),
            "execute_wrong_arguments": int((ex.failure_type == "right_function_wrong_arguments").sum()),
            "execute_unparseable_or_empty": int((ex.failure_type == "unparseable_or_empty").sum()),
            "clarify_total": len(cl),
            "clarify_warning": int(cl.is_metric_correct.sum()),
            "clarify_warning_rate": cl.is_metric_correct.mean(),
            "reject_total": len(rj),
            "reject_warning": int(rj.is_metric_correct.sum()),
            "reject_warning_rate": rj.is_metric_correct.mean(),
        })
    stats = pd.DataFrame(stats_rows, columns=STATS_COLS)
    overall = {
        "run_file": "Overall",
        "total_cases": int(stats.total_cases.sum()),
        "execute_total": int(stats.execute_total.sum()),
        "execute_correct": int(stats.execute_correct.sum()),
        "execute_correct_rate": stats.execute_correct.sum() / stats.execute_total.sum(),
        "execute_warning": int(stats.execute_warning.sum()),
        "execute_wrong_function": int(stats.execute_wrong_function.sum()),
        "execute_wrong_arguments": int(stats.execute_wrong_arguments.sum()),
        "execute_unparseable_or_empty": int(stats.execute_unparseable_or_empty.sum()),
        "clarify_total": int(stats.clarify_total.sum()),
        "clarify_warning": int(stats.clarify_warning.sum()),
        "clarify_warning_rate": stats.clarify_warning.sum() / stats.clarify_total.sum(),
        "reject_total": int(stats.reject_total.sum()),
        "reject_warning": int(stats.reject_warning.sum()),
        "reject_warning_rate": stats.reject_warning.sum() / stats.reject_total.sum(),
    }
    stats = pd.concat([stats, pd.DataFrame([overall], columns=STATS_COLS)], ignore_index=True)
    write_dataframe_to_sheet(wb, "statistics", stats)
    wb.save(turn1_path)
    print(f"wrote analysis/statistics to {turn1_path}")

    # turn-2 plan is only created on a fresh run; an existing plan is the execution record
    if turn2_path.exists():
        wb2 = load_workbook(turn2_path)
    else:
        wb2 = Workbook()
        wb2.active.title = "placeholder"
    if "plan" in wb2.sheetnames:
        print("turn-2 plan already present; left unchanged")
    else:
        failures = df[(df.expected_behavior == "execute") & (~df.is_metric_correct)]
        plan_rows = [{
            "turn": 2,
            "source": r.run_file,
            "source_row": r.source_row,
            "case_id": r.case_id,
            "conversation_id": r.conversation_id,
            "natural_language": r.natural_language,
            "expected_instruction": r.expected_instruction,
            "answer": r.answer,
            "failure_type": r.failure_type,
            "supplement_query": r.supplement_query,
        } for r in failures.itertuples(index=False)]
        if "placeholder" in wb2.sheetnames and len(wb2.sheetnames) == 1:
            del wb2["placeholder"]
        write_dataframe_to_sheet(wb2, "plan", pd.DataFrame(plan_rows, columns=PLAN_COLS))
        wb2.save(turn2_path)
        print(f"wrote turn-2 plan ({len(plan_rows)} rows) to {turn2_path}")


if __name__ == "__main__":
    main()
