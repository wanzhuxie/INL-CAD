# INL-CAD — Data, Results and Verification Package

**English** | [中文](README.zh-CN.md)

Companion package for the INL-CAD manuscript: a 2,000-case natural-language benchmark over 65 CAD functions, evaluated through a Dify-hosted LLM workflow in three clarification rounds, under two prompting configurations.

Everything reported in the paper can be re-derived from the workbooks shipped here. Scoring is deterministic and needs **no API key and no CATIA installation**: the recorded model answers are stored next to the cases, and the analysis scripts recompute every score from them.

**Verification status (2026-12-11, Windows 10 22H2, Python 3.11.7, pandas 2.3.3, openpyxl 3.1.5):** re-running the scoring scripts on copies of the shipped workbooks reproduces the scoring of all 21,176 rows and every value in the six statistics sheets (0 mismatched cells). The commands are in [§7.2](#72-level-2--verify-the-scoring-offline-1-minute).

---

## Contents

1. [Where to start](#1-where-to-start)
2. [Package layout](#2-package-layout)
3. [The test dataset](#3-the-test-dataset)
4. [The three workflow configurations](#4-the-three-workflow-configurations)
5. [Reported results](#5-reported-results)
6. [Workbook schemas and scoring rules](#6-workbook-schemas-and-scoring-rules)
7. [Reproducing and verifying](#7-reproducing-and-verifying)
8. [Provenance](#8-provenance)
9. [Reviewer checklist](#9-reviewer-checklist)

---

## 1. Where to start

| If you want to… | Open |
|---|---|
| see the headline numbers | `result reference (KB)/turn3_results.xlsx` → sheet `accumulated statistics` |
| see how one case was scored | `result reference (KB)/turn1_results.xlsx` → sheet `analysis`, filter on `case_id` |
| read the 2,000 cases and their reference instructions | `Test data and processing/Test data.xlsx` |
| stand up Dify and import the app / knowledge base | [protocol_import_INLCAD_to_Dify.md](protocol_import_INLCAD_to_Dify.md) |
| follow the three-round test protocol | [protocol_reproduce_test_data.md](protocol_reproduce_test_data.md) |
| check the numbers yourself in one minute | [§7.2](#72-level-2--verify-the-scoring-offline-1-minute) |
| run everything again from scratch | [§7.3](#73-level-3--full-re-run-against-a-live-dify-service) |

---

## 2. Package layout

```
Data Results and Verification Package/
├── README.md                                  ← this file (English)
├── README.zh-CN.md                            中文版
├── protocol_import_INLCAD_to_Dify.md          Dify setup, app import, knowledge-base import
├── protocol_reproduce_test_data.md            three-round protocol, script-by-script walkthrough
│
├── Dify workflow app & Knowledge base functions/
│   ├── INLCAD_functions.txt                   65 function specifications (the KB content / prompt catalog)
│   ├── INLCAD (with knowledge base).yml       app: retrieval, text only
│   ├── INLCAD (with catalog).yml              app: all 65 specifications embedded in the prompt
│   └── INLCAD (Full).yml                      app: retrieval + multimodal pre-processing
│
├── Test data and processing/
│   ├── Test data.xlsx                         2,000 cases × 7 columns (sheet `Sheet1`)
│   ├── protocol_utils.py                      HTTP client, Excel I/O, lock check, sheet naming
│   ├── 1_turn1_batch_call_dify.py             round 1, 2,000 calls → Test_1 … Test_5
│   ├── 2_analyze_turn1.py                     round 1 scoring + statistics + round-2 plan
│   ├── 3_run_turn2.py                         round 2 calls on the carried-over failures
│   ├── 4_analyze_turn2.py                     round 2 scoring + cumulative statistics
│   ├── 5_run_turn3.py                         round 3 calls on the remaining failures
│   ├── 6_analyze_turn3.py                     round 3 scoring + cumulative statistics
│   └── analysis_lib/
│       └── analyze_first_round.py             scoring engine (imported by 2/4/6) + standalone batch report
│
├── result reference (KB)/                     reference run: knowledge-base retrieval
│   └── turn1_results.xlsx  turn2_results.xlsx  turn3_results.xlsx
│
└── result reference (full catalog)/           reference run: whole catalog in the prompt
    └── turn1_results.xlsx  turn2_results.xlsx  turn3_results.xlsx
```

23 files, 6.5 MB in total (including this README and its Chinese version). The two `result reference (…)` folders are read-only records of the runs behind the paper; **do not edit them in place** — §7.2 works on copies.

---

## 3. The test dataset

`Test data and processing/Test data.xlsx` — one sheet (`Sheet1`), 2,000 data rows:

| Column | Meaning |
|---|---|
| `case_id` | stable key `EX-####` / `GN-####`, used unchanged in every workbook |
| `group` | the four test groups (below) |
| `function_index` | 1–65, the CAD function under test; `0` marks the out-of-scope set |
| `function_name` | function name, or the sentinel `OUT_OF_SCOPE` |
| `natural_language` | the user utterance sent to Dify |
| `expected_behavior` | `execute` / `clarify` / `reject` |
| `expected_instruction` | reference JSON instruction for `execute`; the literal `{}` for `clarify` and `reject` |

| Group | `expected_behavior` | Cases | Share | What is expected |
|---|---|---|---|---|
| `G1_fully_specified` | execute | 972 | 48.6 % | a correct JSON instruction |
| `G2a_optional_default` | execute | 398 | 19.9 % | a correct instruction with optional fields omitted or defaulted |
| `G2b_required_missing` | clarify | 430 | 21.5 % | a `##Warning##` clarification request, no execution |
| `G3_out_of_scope` | reject | 200 | 10.0 % | a `##Warning##` refusal, no execution |
| **Total** | | **2,000** | 100 % | 1,370 executable cases per run |

Each `execute` case carries one reference instruction, e.g.

```json
{"Function":"CalculateWireLengthByNode","NodeReference":"Main_Harness_Node","OutputFormat":"Text"}
```

`expected_instruction` is written as compact JSON in a single spreadsheet cell. Optional fields may appear explicitly in the reference and still be omitted (or defaulted) by the model — see the comparison rules in [§6.3](#63-how-a-case-is-scored).

`INLCAD_functions.txt` describes the same 65 functions for the knowledge base (one `Function Description:` block per function, with `Required` / `Optional` markers per field and the default values used by the comparison rules). The `OUT_OF_SCOPE` sentinel exists only in the test data, not in the function library.

---

## 4. The three workflow configurations

| Folder / app | Retrieval | Prompt size (measured) | Purpose |
|---|---|---|---|
| `result reference (KB)` ← `INLCAD (with knowledge base).yml` | top-k function specifications retrieved from the knowledge base | ≈ 836 prompt tokens per call | the recommended, deployed configuration |
| `result reference (full catalog)` ← `INLCAD (with catalog).yml` | none — all 65 specifications are pasted into the system prompt | ≈ 7,045 prompt tokens per call | ablation: retrieval replaced by the whole catalog |
| `INLCAD (Full).yml` | retrieval, plus a multimodal pre-processing branch | not measured separately (same retrieval path) | supports multimodal input; no separate result set is shipped |

Two points worth noting when reading file names:

- **The "full catalog" results come from `INLCAD (with catalog).yml`.** That application carries the 65 specifications in its prompt, which is why the run averages 7,045 prompt tokens per call. `INLCAD (Full).yml` is the multimodal variant (retrieval plus a multimodal pre-processing branch); no separate result set for it is included.
- `INLCAD (with knowledge base).yml` appears in Dify as `INLCAD (without multimodal)` after import.

All three apps are `advanced-chat` workflows with the same control flow:

```
Start → (retrieval) → LLM → IF/ELSE ─┬─ contains "==Warning=="  → Warning answer
                                     ├─ userip is empty        → Answer (raw LLM text)
                                     └─ otherwise              → HTTP POST to the CAD bridge → Answer
```

When the app is called through the API, however, these runs take the pass-through branch: every recorded answer is the LLM text verbatim, with no error and no response wrapper, so the CAD callback was never part of the measurement. That is why the benchmark can be reproduced without CAD software — only the instruction text is scored, and nothing is executed.

---

## 5. Reported results

Accuracy is computed over `execute` cases only (1,370 per run, 6,850 over the five round-1 runs). `clarify` and `reject` cases are scored separately as warning rates. "Cumulative" means that a case counts as correct if any round up to that point produced the correct answer.

| Configuration | Round 1 | Round 2 (cumulative) | Round 3 (cumulative) | Clarify (`##Warning##`) | Reject (`##Warning##`) |
|---|---|---|---|---|---|
| Knowledge base | **6,507 / 6,850 = 94.99 %** | **6,683 / 6,850 = 97.56 %** | **6,802 / 6,850 = 99.30 %** | 1,999 / 2,150 = 92.98 % | 997 / 1,000 = 99.70 % |
| Full catalog | **6,326 / 6,850 = 92.35 %** | **6,708 / 6,850 = 97.93 %** | **6,757 / 6,850 = 98.64 %** | 2,040 / 2,150 = 94.88 % | 998 / 1,000 = 99.80 % |

Stability across the five independent round-1 runs (min–max of the per-run rate):

| Configuration | Round 1 | Round 2 | Round 3 |
|---|---|---|---|
| Knowledge base | 94.74 – 95.26 % | 97.37 – 97.74 % | 99.20 – 99.42 % |
| Full catalog | 91.82 – 92.85 % | 97.74 – 98.03 % | 98.47 – 98.83 % |

Failure accounting (knowledge base / full catalog):

| | KB | Full catalog |
|---|---|---|
| Round-1 `execute` failures carried into round 2 | 343 | 524 |
| Fixed in round 2 | 176 | 382 |
| Carried into round 3 | 167 | 142 |
| Fixed in round 3 | 119 | 49 |
| Still wrong after round 3 | 48 | 93 |

Cost and latency side-effect of the two configurations (mean per call over the 10,000 round-1 calls):

| Configuration | Prompt tokens | Completion tokens | LLM latency | Client latency |
|---|---|---|---|---|
| Knowledge base | 836 | 38 | 1,714 ms | 6,186 ms |
| Full catalog | 7,045 | 38 | 1,937 ms | 3,911 ms |

The full-catalog prompt is ≈ 8.4× larger, yet round-1 accuracy is 2.6 pp lower (92.35 % vs 94.99 %), which is the comparison the ablation is meant to expose. (Client latency also reflects local concurrency and network conditions, not only the model.)

---

## 6. Workbook schemas and scoring rules

### 6.1 Sheets and row counts

| Workbook | Sheet | KB rows | Full-catalog rows | Content |
|---|---|---|---|---|
| `turn1_results.xlsx` | `Test_1` … `Test_5` | 2,000 each | 2,000 each | raw API log of one independent round-1 run (11 columns, no scoring) |
| | `analysis` | 10,000 | 10,000 | one row per case per run, scored (27 columns) |
| | `statistics` | 6 | 6 | five runs + `Overall` (15 columns) |
| `turn2_results.xlsx` | `plan` | 343 | 524 | the round-1 `execute` failures plus their clarification query |
| | `results` | 343 | 524 | the round-2 calls |
| | `analysis` | 343 | 524 | scored, merged plan + results (24 columns) |
| | `accumulated statistics` | 6 | 6 | rounds 1 + 2 (8 columns) |
| `turn3_results.xlsx` | `plan` | 167 | 142 | queries for the cases still failing after round 2 |
| | `results` | 167 | 142 | the round-3 calls |
| | `analysis` | 167 | 142 | scored, merged plan + results (24 columns) |
| | `accumulated statistics` | 6 | 6 | rounds 1 + 2 + 3 (11 columns) |

`plan` and `results` share the same row count by construction: one call per carried-over failure. The shipped turn-2 `results` sheet is an *annotated* log (18 columns: it already carries the plan columns); a fresh run writes a slimmer 12-column log. the turn-3 `results` sheet (13 columns) is a generated log plus `requested_at`. In both cases the analysis scripts re-merge `plan` and `results` on `(source, case_id, conversation_id)`, so either form is valid input.

### 6.2 Column glossary

| Column | Where | Meaning |
|---|---|---|
| `case_id` | everywhere | key into `Test data.xlsx` |
| `run_file` / `source` | turn 1 / turns 2–3 | which of the five round-1 runs the case came from (`Test_1` … `Test_5`) |
| `source_row` | analysis, plan | 1-based row number in `Test data.xlsx` (header excluded) |
| `conversation_id` | everywhere | Dify session id; turns 2–3 reuse the round-1 session to make the exchange multi-turn |
| `answer` | everywhere | the model's raw answer text (JSON, or a `##Warning##` message) |
| `answer_class` | analysis | `json` / `warning` / `empty` / `unparseable` |
| `expected_function`, `answer_function` | analysis | `Function` field of the reference and of the answer |
| `is_semantic_equal` | turn 1 | the answer JSON is semantically equal to the reference instruction |
| `manual_review_correct` | turn 1 | the answer was credited **only** by the instruction-equivalence rule (13 KB / 8 full cases) — it does not mean a human reviewed the row |
| `is_metric_correct` | turn 1 | `is_semantic_equal OR manual_review_correct`; this is the column accuracy is computed from |
| `is_correct` | turns 2–3 | the same quantity for rounds 2–3 |
| `failure_type` / `failure_type_2` | analysis | `OK`, `should_execute_but_warning`, `wrong_function`, `right_function_wrong_arguments`, `unparseable_or_empty`, `unexpected_nonwarning` |
| `diff_detail` / `diff_detail_2` | analysis | field-level description of a mismatch |
| `supplement_query` | plan | the clarification prompt sent in the next round |
| `is_multiturn` | turn 1 | present but empty: `Test data.xlsx` has no multi-turn flag; the multi-turn behaviour lives in `conversation_id` during rounds 2–3 |
| `http_status`, `error`, `*_tokens`, `*_latency_ms`, `requested_at` | call logs | transport and cost telemetry; not used for scoring |

`statistics` and `accumulated statistics` use one row per run plus `Overall`: `execute_correct_rate = execute_correct / execute_total`, `clarify_warning_rate`, `reject_warning_rate`, and (rounds 2–3) `roundN accumulated accuracy = roundN accumulated correct / execute_total`.

### 6.3 How a case is scored

The rules live in `Test data and processing/analysis_lib/analyze_first_round.py` and are identical in all three rounds (`2_analyze_turn1.py` and `4_analyze_turn2.py` / `6_analyze_turn3.py` call the same helpers).

1. **Parse** the answer: strip Markdown code fences, then JSON-decode. If that fails and the text starts with `##Warning##`, it is a warning; empty text is `empty`, anything else `unparseable`.
2. **`execute` cases** are correct when the answer JSON is semantically equal to the reference:
   - the `Function` must match;
   - every `Required` field of that function (per `INLCAD_functions.txt`) must be present and equal;
   - `Optional` fields may be omitted; a present optional field must equal the reference value, or both sides must be "default-like" (empty, or the documented default); a field present on one side only is accepted only if it is default-like;
   - normalisation before comparison: numbers as numbers, whitespace around `; , :` ignored, list fields accept `,` or `;`, trailing `%` / `.` tolerated, case-insensitive matching for attribute fields, single-element arrays unwrapped, `root` ≡ `RootNode`, `*…*` wildcards tolerated in property patterns.
3. **Instruction-equivalence rule** (a second chance, applied only if step 2 fails): three general and case-independent forms are accepted — two parameter-listing functions are interchangeable when both act on the current selection; two attribute setters are interchangeable when they set the same attributes to the same values on the same target (colour names are normalised to RGB here); an array of setter calls is equivalent to one setter that names exactly those attributes.
4. **`clarify` and `reject` cases** are correct iff the answer starts with `##Warning##`.
5. Accuracy denominators are the `execute` cases only; `clarify`/`reject` are reported as warning rates, not folded into the accuracy.

### 6.4 File-locking and overwrite rules

Each script refuses to touch a workbook that is open in Excel. Round 1 auto-selects the next free `Test_N` sheet and stops once `Test_1` … `Test_5` all exist. The analysis scripts stop if their target sheets already exist unless `--overwrite` is passed; `3_run_turn2.py` and `5_run_turn3.py` stop if a `results` sheet is already present. Nothing is silently overwritten, which is why all regeneration commands below work on copies.

---

## 7. Reproducing and verifying

### 7.1 Level 1 — inspect the shipped run (no installation)

Open `result reference (KB)/turn3_results.xlsx`. The `accumulated statistics` sheet is the final table; the `analysis` sheets of each workbook let you trace any single case back to its answer and reference instruction.

### 7.2 Level 2 — verify the scoring offline (~1 minute)

Requirements: Python 3.11 and `pip install pandas openpyxl` (no `requests`, no network, no Dify account). From the package root:

```powershell
$pkg = (Get-Location).Path
$tmp = Join-Path $env:TEMP "inlcad_verify"
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Path $tmp | Out-Null

Copy-Item -Recurse "$pkg\result reference (KB)"           "$tmp\KB"
Copy-Item -Recurse "$pkg\result reference (full catalog)" "$tmp\full_catalog"

foreach ($d in @("KB", "full_catalog")) {
    python "$pkg\Test data and processing\2_analyze_turn1.py" --dir "$tmp\$d" --overwrite
    python "$pkg\Test data and processing\4_analyze_turn2.py" --dir "$tmp\$d" --overwrite
    python "$pkg\Test data and processing\6_analyze_turn3.py" --dir "$tmp\$d" --overwrite
}
```

Expected output (the full-catalog group also prints one `WARNING` line, explained below):

```
wrote analysis/statistics to ...\KB\turn1_results.xlsx
turn-2 plan already present; left unchanged
wrote turn-2 analysis (343 rows) and accumulated statistics to ...\KB\turn2_results.xlsx
wrote turn-3 analysis (167 rows) and accumulated statistics to ...\KB\turn3_results.xlsx
```

Then compare the regenerated statistics with the shipped ones:

```powershell
@'
import sys
import pandas as pd

pkg, tmp = sys.argv[1], sys.argv[2]
configs = {"KB": "result reference (KB)", "full_catalog": "result reference (full catalog)"}
sheets = [("turn1_results.xlsx", "statistics"),
          ("turn2_results.xlsx", "accumulated statistics"),
          ("turn3_results.xlsx", "accumulated statistics")]

bad = 0
for cfg, folder in configs.items():
    for name, sheet in sheets:
        ref = pd.read_excel(f"{pkg}/{folder}/{name}", sheet_name=sheet).round(6)
        new = pd.read_excel(f"{tmp}/{cfg}/{name}", sheet_name=sheet).round(6)
        cells = sum(int((ref[c].astype(str) != new[c].astype(str)).sum())
                    for c in ref.columns if c in new.columns)
        bad += cells
        print(f"{cfg:13s} {name:18s} {sheet:24s} mismatched cells: {cells}")
print("TOTAL mismatched cells:", bad)
'@ | python - $pkg $tmp
```

Expected final line: `TOTAL mismatched cells: 0`. Each of the six sheet comparisons must report 0; the values must also match the table in [§5](#5-reported-results). The shipped workbooks are untouched — the regenerated sheets live in `%TEMP%\inlcad_verify`.

The `WARNING` line lists four carried-over cases that had no round-1 session id; the analysis scores them as round-2 failures. Keep `Test data and processing/` next to the `Dify workflow app …` folder — the scoring engine reads the field schema from there.

### 7.3 Level 3 — full re-run against a live Dify service

This re-sends the calls; it needs credentials and costs tokens. Use a scratch copy of the package, because rounds 2–3 write into the same workbook they read.

```powershell
python -m pip install pandas openpyxl requests

$env:INCAD_API_URL = "https://api.dify.ai/v1/chat-messages"
$env:INCAD_API_KEY = "app-..."          # see protocol_reproduce_test_data.md §3.2
$env:INCAD_WORKERS = "10"               # optional
$env:INCAD_SAVE_EVERY = "50"            # optional

cd "Test data and processing"
python 1_turn1_batch_call_dify.py        # run five times: writes Test_1 … Test_5
python 2_analyze_turn1.py                # statistics + round-2 plan
python 3_run_turn2.py                    # round-2 calls
python 4_analyze_turn2.py                # round-2 analysis + cumulative statistics
python 5_run_turn3.py                    # round-3 calls (needs an authored turn-3 plan, see below)
python 6_analyze_turn3.py                # round-3 analysis + cumulative statistics
```

Without `--dir`, the analysis scripts read and write `Test data and processing/`; pass `--dir <folder>` to point them at another workbook folder (this is how §7.2 verifies a reference copy in place).

Practical notes:

- **Round 3 uses an authored plan.** Rounds 1–2 are scripted end to end; the round-3 `plan` holds the second clarification queries written for the cases that still failed after round 2, and the shipped `turn3_results.xlsx` `plan` sheet is that record. For a new round 3, build a `plan` sheet with the columns `source, case_id, conversation_id, first_natural_language, first_result, second_supplement, second_result, third_natural_language, expected_instruction, second_failure_type`, or copy the shipped sheet and edit it.
- **LLM sampling makes a live re-run non-identical.** Expect small differences in the answers and therefore in the percentages; the five round-1 runs exist to measure that variance (the shipped round-1 spread is 0.52 pp for the KB configuration).
- **Runtime and cost.** Observed wall-clock for the five round-1 runs: ≈ 4.5 h (KB) and ≈ 1.2 h (full catalog); 10,000 calls per configuration, plus 343–524 and 142–167 calls in rounds 2–3 (10,510 calls for KB, 10,666 for full catalog).
- The default credentials in the scripts point at a **local Docker** deployment (`http://127.0.0.1/v1/chat-messages`, app key `app-bP0ka…`), not at the cloud service. The cloud apps listed in the protocol are temporary — import the DSL if you need them for longer.

### 7.4 Environment used for the shipped results

| Item | Value |
|---|---|
| Python | 3.11.7 (Windows 10 22H2, 64-bit) |
| Libraries | pandas 2.3.3, openpyxl 3.1.5, requests (only for the API-calling scripts) |
| Excel | any `.xlsx` reader; the workbooks are plain openpyxl output, no macros |
| Model (deployed apps) | `qwen3.8-flash` for conversation, `qwen3-max` in the multimodal app; provider `langgenius/tongyi/tongyi` |

---

## 8. Provenance

| | Knowledge base | Full catalog |
|---|---|---|
| Round-1 collection | 2026-09-21, 11:01 → 15:28 (five runs) | 2026-09-24, 09:55 → 11:09 (five runs) |
| Round-2 collection | 2026-09-22, 16:28 → 16:37 | (timestamp column not recorded in this run) |
| Round-3 collection | 2026-09-23, 09:25 → 09:26 | (timestamp column not recorded in this run) |
| Calls | 10,510 | 10,666 |
| Model | `qwen3.8-flash` | `qwen3.8-flash` |

The workbooks were exported from the authors' Dify workspace; the YAML files are the matching DSL exports (timestamped 2026-09-23/24). The two configurations were run three days apart on the same workflow logic but with different retrieval setups.

---

## 9. Reviewer checklist

Minimal checks that the package is complete and internally consistent:

1. **File inventory** — 23 files, 6.5 MB; the layout matches [§2](#2-package-layout).
2. **Row counts** — `Test data.xlsx`: 2,000 data rows; each `Test_N`: 2,000; turn-1 `analysis`: 10,000; turn-2 `plan`/`results`/`analysis`: 343 (KB) / 524 (full); turn-3: 167 / 142.
3. **The failure chain closes** — round-2 rows equal round-1 `execute` failures (343 / 524), and round-3 rows equal round-2 failures (167 / 142).
4. **Rates reproduce** — run [§7.2](#72-level-2--verify-the-scoring-offline-1-minute); expect `TOTAL mismatched cells: 0` and the values in [§5](#5-reported-results).
5. **Spot-check one case** — filter `EX-0001` in `Test data.xlsx`, in `turn1_results.xlsx` → `analysis`, and in the raw `Test_1` sheet; the utterance, the answer and the score must agree.
6. **No execution occurred** — the recorded answers are the LLM text (no response wrapper, no errors), i.e. the pass-through branch was taken and the CAD bridge was never called; answers are instructions, `##Warning##` texts, or the handful of unparseable strings counted in `failure_type`.

---

*Questions about the package or the protocol: see the two `protocol_*.md` files, or contact the authors of the manuscript.*
