# Protocol for Reproducing the INLCAD Multi-Round Tests

This file is used to reproduce the three-round test results of `Test data.xlsx`.

This document provides a Dify application and a function knowledge base that can be imported into a private Dify account, and also provides a pre-configured Dify AI service together with an API Key. The dataset contains 65 functions and their corresponding natural-language test statements. The test plan comprises 3 rounds, and this document provides the code for each round of testing and analysis.

## 1. Terminology

`turn1`, `turn2`, and `turn3` refer to the test rounds:

- `turn1`: The 2000 natural-language statements are tested 5 independent times, and the results are written to `Test_1` through `Test_5` respectively; entries that were expected to `execute` but produced errors are collected and carried into `turn2`.
- `turn2`: Supplementary information is added according to the expected JSON and the returned value, and the original session ID is used to obtain a second returned value; entries that fail again are collected and carried into `turn3`.
- `turn3`: Supplementary information is added once more and the original session ID is called to obtain a third returned value; the final accuracy is derived by comparison.

## 2. Python Environment

Python 3.11 is recommended.

```powershell
python -m pip install pandas openpyxl requests
```

## 3. Dify Configuration

### 3.1 Use Your Own Dify

You can import the Dify application and the function knowledge base into your own Dify environment; see [protocol_import_INLCAD_to_Dify.md](protocol_import_INLCAD_to_Dify.md).

After importing, modify the variables in the scripts:
- For a Docker-based Dify deployment:
```python
INCAD_API_URL = "http://127.0.0.1/v1/chat-messages"
INCAD_API_KEY = "<your Dify API Key>"
```
- For a Cloud-based Dify deployment:
```python
INCAD_API_URL = "https://api.dify.ai/v1/chat-messages"
INCAD_API_KEY = "<your Dify API Key>"
```

### 3.2 Use the Dify Service Provided in This Document

You may also use the pre-configured Dify service provided by the authors of this document:

    INLCAD (with catalog, do not support multimodal input)
        - UI access address: https://udify.app/chat/pXnJ8r9ZgJU9t0Y1
        - Dify API access address: https://api.dify.ai/v1/chat-messages
        - Dify API Key: app-BMeIEyolonztkr7vPtLuGika

    INLCAD (with knowledgebase, do not support multimodal input)
        - UI access address: https://udify.app/chat/ZU2POLL4BWhZC5wF
        - Dify API access address: https://api.dify.ai/v1/chat-messages
        - Dify API Key: app-BDwWjf59n4mqhCI6A0ZBaqTn

    INLCAD (full, supports multimodal input)
        - UI access address: https://udify.app/chat/Je0RaBufH0FA6Gdq
        - Dify API access address: https://api.dify.ai/v1/chat-messages
        - Dify API Key: app-QnlDlBJnbdhZNdtRL5m8qxLJ

Please note:
- Use the mode recommended in this document first: `INLCAD (with knowledgebase, do not support multimodal input)`.
- An LLM is embedded in the Dify applications; executing them consumes LLM tokens, and every call incurs a cost. This service is expected to be shut down on January 31, 2027.
- Access information is logged by Dify and is also visible to the authors; it is strongly recommended that you import it into your own account to reproduce the tests.

## 4. Input Files

### 4.1 Function Library

- `INLCAD_functions.txt`

Contains the parameter descriptions of the 65 functions.

### 4.2 Test Standard

- `Test data.xlsx`

Contains the natural-language statements, expected instructions, etc., corresponding to the 65 functions.

## 5. Core File Conventions

All inputs and outputs of the multi-round tests operate on only three files:

| File | Purpose |
|---|---|
| `turn1_results.xlsx` | Round-1 results, round-1 analysis, round-1 statistics |
| `turn2_results.xlsx` | Round-2 plan, round-2 results, round-2 analysis, round-2 statistics |
| `turn3_results.xlsx` | Round-3 plan, round-3 results, round-3 analysis, round-3 statistics |

### 5.1 Sheets Contained in Each File

- `turn1_results.xlsx`
  - `Test_1` ~ `Test_5`: the results of the 5 independent tests in round 1.
  - `analysis`: analysis of the round-1 results.
  - `statistics`: round-1 statistics.
- `turn2_results.xlsx`
  - `plan`: supplementary plan for round 2.
  - `results`: round-2 call results.
  - `analysis`: analysis of the round-2 results.
  - `accumulated statistics`: cumulative statistics of rounds 1 and 2.
- `turn3_results.xlsx`
  - `plan`: supplementary plan for round 3.
  - `results`: round-3 call results.
  - `analysis`: analysis of the round-3 results.
  - `accumulated statistics`: cumulative statistics of all three rounds.

### 5.2 File Locking and Overwrite Rules

To avoid confusion caused by too many files, the output results are also written into the above files. Before each script runs, it checks whether the target Excel file is locked:

- If the file is locked, the script stops and prompts the user to close the file.
- If the target sheet already exists, the script prompts the user that this step has already been completed and does not overwrite it.

For example:

- Before `1_turn1_batch_call_dify.py` writes to `turn1_results.xlsx`:
  - If `turn1_results.xlsx` does not exist, create the file and write the `Test_1` sheet.
  - If `Test_1` already exists, write to `Test_2`.
  - If `Test_2` already exists, write to `Test_3`.
  - And so on.
  - If `Test_1` through `Test_5` all exist, prompt that round 1 is complete.
- Before `2_analyze_turn1.py` runs:
  - If the `analysis` or `statistics` sheet already exists in `turn1_results.xlsx`, prompt that it has already been analyzed and stop.

## 6. Script Responsibilities and Environment Variables

### 6.1 Script Numbers and Responsibilities

| Script | Role | Input | Target file | Target sheet |
|---|---|---|---|---|
| `1_turn1_batch_call_dify.py` | Batch call to Dify in round 1 | ``Test data` sheet of `Test data.xlsx` | `turn1_results.xlsx` | Auto-creates `Test_1` to `Test_5` |
| `2_analyze_turn1.py` | Round-1 result analysis | `Test_1`~`Test_5` of `turn1_results.xlsx`, ``Test data` sheet of `Test data.xlsx`, `INLCAD_functions.txt` | `turn1_results.xlsx` | `analysis`, `statistics` |
| `3_run_turn2.py` | Call to Dify in round 2 | `plan` of `turn2_results.xlsx` | `turn2_results.xlsx` | `plan` exists; writes `results` |
| `4_analyze_turn2.py` | Round-2 result analysis | `plan`, `results` of `turn2_results.xlsx` | `turn2_results.xlsx` | `analysis`, `accumulated statistics`, `plan` of `turn3_results.xlsx` |
| `5_run_turn3.py` | Call to Dify in round 3 | `plan` of `turn3_results.xlsx` | `turn3_results.xlsx` | `plan` exists; writes `results` |
| `6_analyze_turn3.py` | Round-3 result analysis | `plan`, `results` of `turn3_results.xlsx` | `turn3_results.xlsx` | `analysis`, `accumulated statistics` |

### 6.2 Environment Variables

| Environment variable | Default value | Description |
|---|---|---|
| `INCAD_API_URL` | `https://api.dify.ai/v1/chat-messages` | Dify API endpoint |
| `INCAD_API_KEY` | app-BDwWjf59n4mqhCI6A0ZBaqTn | Dify API Key |
| `INCAD_WORKERS` | `10` | Number of concurrent threads |
| `INCAD_SAVE_EVERY` | `100` | Save every N entries |

## 7. Test Steps

### 7.1 Round 1 Testing

#### 7.1.1 Calling the Dify Service

Run `1_turn1_batch_call_dify.py`

Round 1 requires the tester to manually run the script 5 times. The script automatically detects the number of existing `Test_N` sheets in `turn1_results.xlsx` and writes to the sheet with the next number.

Simply repeat the above command for each run; the script will:

- If `turn1_results.xlsx` does not exist, create it and write `Test_1`.
- If `Test_1` already exists, write `Test_2`.
- If `Test_2` already exists, write `Test_3`.
- And so on.
- If `Test_1` through `Test_5` all exist, prompt that round 1 is complete and do not continue.

#### 7.1.2 Round-1 Analysis and Round-2 Plan

Run `2_analyze_turn1.py`

The script reads:

- `Test_1` to `Test_5` in `turn1_results.xlsx`
- ``Test data` sheet of `Test data.xlsx`
- `INLCAD_functions.txt`

Outputs:

- The `analysis` sheet of `turn1_results.xlsx`
- The `statistics` sheet of `turn1_results.xlsx`
- Round-2 plan: the `plan` sheet of `turn2_results.xlsx`

If `analysis` or `statistics` already exists, the script prompts and stops.

### 7.2 Round 2 Testing

#### 7.2.1 Calling the Dify Service

Make sure the `plan` sheet exists in `turn2_results.xlsx`.
Run `3_run_turn2.py`

The script reads:

- The `plan` sheet of `turn2_results.xlsx`

Outputs:

- The `results` sheet of `turn2_results.xlsx`

If `results` already exists, the script stops and asks you to delete that sheet or use a fresh copy of the workbook.

#### 7.2.2 Round-2 Analysis and Round-3 Plan

Run `4_analyze_turn2.py`

The script reads:

- The `plan` sheet of `turn2_results.xlsx`
- The `results` sheet of `turn2_results.xlsx`

Outputs:

- The `analysis` sheet of `turn2_results.xlsx`
- The `accumulated statistics` sheet of `turn2_results.xlsx`
- Round-3 plan (`turn3_results.xlsx`, sheet `plan`): derived from the round-2 failures with the same supplement rule; the plan shipped in this package is the one used for the reported results

If `analysis` already exists, the script prompts and stops.

### 7.3 Round 3 Testing

#### 7.3.1 Calling the Dify Service

Make sure the `plan` sheet exists in `turn3_results.xlsx`.

Run `5_run_turn3.py`

The script reads:

- The `plan` sheet of `turn3_results.xlsx`

Outputs:

- The `results` sheet of `turn3_results.xlsx`

If `results` already exists, the script stops and asks you to delete that sheet or use a fresh copy of the workbook.


#### 7.3.2 Round-3 Analysis and Cumulative Accuracy

Run `6_analyze_turn3.py`

The script reads:

- The `plan` sheet of `turn3_results.xlsx`
- The `results` sheet of `turn3_results.xlsx`

Outputs:

- The `analysis` sheet of `turn3_results.xlsx`
- The `accumulated statistics` sheet of `turn3_results.xlsx`

## 8. Notes

1. All scripts check whether the target Excel file is locked before running.
2. When the sheet for a step already exists, the script stops instead of overwriting it; delete the sheet or use a fresh copy of the workbook.
3. When running round 1 five times, do not modify `Test data.xlsx`.
4. After the `analysis` sheet is derived from the `results` sheet, the scoring columns should be checked; before the round-2 and round-3 calls, the supplementary plans should be checked as well.
