# INL-CAD —— 数据、结果与验证包

[English](README.md) | **中文**

本目录是 INL-CAD 论文的配套数据包：2,000 条自然语言用例、65 个 CAD 函数，在 Dify 托管的 LLM 工作流上分三轮澄清对话评测，覆盖两种提示配置。

论文中的每一个数字都可以从本目录的工作簿重新算出来。评分是确定性的，**不需要 API Key，也不需要安装 CATIA**：模型的原始回答已经与用例存放在一起，分析脚本只依据这些回答重新计算得分。

**验证状态（2026-12-11，Windows 10 22H2，Python 3.11.7，pandas 2.3.3，openpyxl 3.1.5）：** 在随包工作簿的副本上重新运行评分脚本，21,176 行评分与 6 张统计表的全部数值均与随包结果一致（比对输出为 0）。命令见 §7.2。

---

## 目录

1. [从哪里开始](#1-从哪里开始)
2. [包内结构](#2-包内结构)
3. [测试数据集](#3-测试数据集)
4. [三种工作流配置](#4-三种工作流配置)
5. [主要结果](#5-主要结果)
6. [工作簿结构与评分规则](#6-工作簿结构与评分规则)
7. [复现与验证](#7-复现与验证)
8. [数据来源](#8-数据来源)
9. [审稿人检查清单](#9-审稿人检查清单)

---

## 1. 从哪里开始

| 想看什么 | 打开 |
|---|---|
| 核心指标 | `result reference (KB)/turn3_results.xlsx` → sheet `accumulated statistics` |
| 某条用例是怎么判的 | `result reference (KB)/turn1_results.xlsx` → sheet `analysis`，按 `case_id` 筛选 |
| 2,000 条用例及其参考指令 | `Test data and processing/Test data.xlsx` |
| 部署 Dify、导入应用与知识库 | [protocol_import_INLCAD_to_Dify.md](protocol_import_INLCAD_to_Dify.md) |
| 三轮测试流程 | [protocol_reproduce_test_data.md](protocol_reproduce_test_data.md) |
| 一分钟内自己核算数字 | [§7.2](#72-离线验证评分) |
| 从零完整重跑 | [§7.3](#73-对接在线-dify-完整重跑) |

---

## 2. 包内结构

```
Data Results and Verification Package/
├── README.md                                  英文版（本目录的主文档）
├── README.zh-CN.md                            本文件（中文版）
├── protocol_import_INLCAD_to_Dify.md          Dify 安装、应用导入、知识库导入
├── protocol_reproduce_test_data.md            三轮测试协议与逐脚本说明
│
├── Dify workflow app & Knowledge base functions/
│   ├── INLCAD_functions.txt                   65 个函数的规范（知识库内容 / 提示词目录）
│   ├── INLCAD (with knowledge base).yml       应用：知识库检索，纯文本
│   ├── INLCAD (with catalog).yml              应用：65 条规范全部写进提示词
│   └── INLCAD (Full).yml                      应用：检索 + 多模态预处理
│
├── Test data and processing/
│   ├── Test data.xlsx                         2,000 条用例 × 7 列（sheet `Sheet1`）
│   ├── protocol_utils.py                      HTTP 客户端、Excel 读写、占用检查、sheet 命名
│   ├── 1_turn1_batch_call_dify.py             第 1 轮，2,000 次调用 → Test_1 … Test_5
│   ├── 2_analyze_turn1.py                     第 1 轮评分 + 统计 + 第 2 轮计划
│   ├── 3_run_turn2.py                         第 2 轮：对遗留失败用例再次调用
│   ├── 4_analyze_turn2.py                     第 2 轮评分 + 累计统计
│   ├── 5_run_turn3.py                         第 3 轮：对剩余失败用例再次调用
│   ├── 6_analyze_turn3.py                     第 3 轮评分 + 累计统计
│   └── analysis_lib/
│       └── analyze_first_round.py             评分引擎（被 2/4/6 引用）+ 可独立运行的汇总报告
│
├── result reference (KB)/                     参考结果：知识库检索配置
│   └── turn1_results.xlsx  turn2_results.xlsx  turn3_results.xlsx
│
└── result reference (full catalog)/           参考结果：全量目录写进提示词配置
    └── turn1_results.xlsx  turn2_results.xlsx  turn3_results.xlsx
```

共 23 个文件、约 6.5 MB（含本文件）。两个 `result reference (…)` 目录是论文所用运行的**只读记录，不要在原件上直接跑脚本**——§7.2 全部在副本上操作。

---

## 3. 测试数据集

`Test data and processing/Test data.xlsx` —— 只有一个 sheet（`Sheet1`），2,000 行数据：

| 列 | 含义 |
|---|---|
| `case_id` | 稳定主键，形如 `EX-####` / `GN-####`，在所有工作簿中保持不变 |
| `group` | 所属测试组（见下表） |
| `function_index` | 1–65，被测 CAD 函数；`0` 表示超纲用例 |
| `function_name` | 函数名，或哨兵值 `OUT_OF_SCOPE` |
| `natural_language` | 发送给 Dify 的用户语句 |
| `expected_behavior` | `execute` / `clarify` / `reject` |
| `expected_instruction` | `execute` 用例的参考 JSON 指令；`clarify`、`reject` 用例为字面量 `{}` |

| 测试组 | `expected_behavior` | 用例数 | 占比 | 期望输出 |
|---|---|---|---|---|
| `G1_fully_specified` | execute | 972 | 48.6 % | 正确的 JSON 指令 |
| `G2a_optional_default` | execute | 398 | 19.9 % | 省略可选字段或使用默认值后仍正确的指令 |
| `G2b_required_missing` | clarify | 430 | 21.5 % | 以 `##Warning##` 开头的澄清请求，不执行 |
| `G3_out_of_scope` | reject | 200 | 10.0 % | 以 `##Warning##` 开头的拒绝，不执行 |
| **合计** | | **2,000** | 100 % | 每轮 1,370 条可执行用例 |

每条 `execute` 用例对应一条参考指令，例如：

```json
{"Function":"CalculateWireLengthByNode","NodeReference":"Main_Harness_Node","OutputFormat":"Text"}
```

`expected_instruction` 以紧凑 JSON 写在单个单元格中。参考指令里显式写出的可选字段，模型省略或填默认值仍算正确——判分规则见 §6.3。

`INLCAD_functions.txt` 用同样的 65 个函数描述知识库内容（每个函数一个 `Function Description:` 块，逐字段标注 `Required` / `Optional` 及默认值，判分规则中的"默认值"即取自这里）。`OUT_OF_SCOPE` 哨兵只出现在测试数据中，函数库里没有。

---

## 4. 三种工作流配置

| 目录 / 应用 | 检索方式 | 提示词规模（实测） | 用途 |
|---|---|---|---|
| `result reference (KB)` ← `INLCAD (with knowledge base).yml` | 从知识库检索 top-k 函数规范 | 每次调用约 836 prompt tokens | 推荐部署的配置 |
| `result reference (full catalog)` ← `INLCAD (with catalog).yml` | 不检索，65 条规范全部写入系统提示词 | 每次调用约 7,045 prompt tokens | 消融：用全量目录替代检索 |
| `INLCAD (Full).yml` | 检索，另加多模态预处理分支 | 未单独测量（与知识库同一条检索路径） | 支持多模态输入；本包没有对应结果集 |

看文件名时要注意两点：

- **"full catalog" 结果来自 `INLCAD (with catalog).yml`。** 该应用把 65 条规范写进提示词，因此平均每次调用 7,045 prompt tokens。`INLCAD (Full).yml` 是多模态版本（检索 + 多模态预处理分支），本包没有为它单独提供结果集。
- `INLCAD (with knowledge base).yml` 导入后，在 Dify 中显示为 `INLCAD (without multimodal)`。

三个应用都是 `advanced-chat` 工作流，控制流相同：

```
Start → (检索) → LLM → IF/ELSE ─┬─ 包含 "==Warning==" → Warning 回答
                                ├─ userip 为空       → Answer（LLM 原文）
                                └─ 其他             → HTTP POST 到 CAD 桥 → Answer
```

不过通过 API 调用时，本包记录的所有运行走的都是中间的直通分支：每条记录的回答都是 LLM 原文，没有包装、没有报错，CAD 回调从未参与测量。这正是本基准可以在没有 CAD 软件的情况下复现的原因——只对指令文本评分，不执行任何操作。

---

## 5. 主要结果

准确率只在 `execute` 用例上计算（每轮 1,370 条，第 1 轮 5 次运行合计 6,850 条）。`clarify` 与 `reject` 用例单独按 warning 率统计。"累计"指截至该轮为止任意一轮答对即计入正确。

| 配置 | 第 1 轮 | 第 2 轮（累计） | 第 3 轮（累计） | Clarify（`##Warning##`） | Reject（`##Warning##`） |
|---|---|---|---|---|---|
| 知识库 | **6,507 / 6,850 = 94.99 %** | **6,683 / 6,850 = 97.56 %** | **6,802 / 6,850 = 99.30 %** | 1,999 / 2,150 = 92.98 % | 997 / 1,000 = 99.70 % |
| 全量目录 | **6,326 / 6,850 = 92.35 %** | **6,708 / 6,850 = 97.93 %** | **6,757 / 6,850 = 98.64 %** | 2,040 / 2,150 = 94.88 % | 998 / 1,000 = 99.80 % |

第 1 轮 5 次独立运行的稳定性（每次运行准确率的 min–max）：

| 配置 | 第 1 轮 | 第 2 轮 | 第 3 轮 |
|---|---|---|---|
| 知识库 | 94.74 – 95.26 % | 97.37 – 97.74 % | 99.20 – 99.42 % |
| 全量目录 | 91.82 – 92.85 % | 97.74 – 98.03 % | 98.47 – 98.83 % |

失败用例的流转（知识库 / 全量目录）：

| | 知识库 | 全量目录 |
|---|---|---|
| 第 1 轮 `execute` 失败、进入第 2 轮 | 343 | 524 |
| 第 2 轮修正 | 176 | 382 |
| 进入第 3 轮 | 167 | 142 |
| 第 3 轮修正 | 119 | 49 |
| 第 3 轮后仍错误 | 48 | 93 |

两种配置的 token 与延迟开销（第 1 轮 10,000 次调用的均值）：

| 配置 | Prompt tokens | Completion tokens | LLM 延迟 | 客户端延迟 |
|---|---|---|---|---|
| 知识库 | 836 | 38 | 1,714 ms | 6,186 ms |
| 全量目录 | 7,045 | 38 | 1,937 ms | 3,911 ms |

全量目录的提示词约大 8.4 倍，第 1 轮准确率却低 2.6 个百分点（92.35 % vs 94.99 %）——这正是消融实验要说明的问题。（客户端延迟还受本机并发与网络影响，不完全反映模型本身。）

---

## 6. 工作簿结构与评分规则

### 6.1 sheet 与行数

| 工作簿 | sheet | 知识库行数 | 全量目录行数 | 内容 |
|---|---|---|---|---|
| `turn1_results.xlsx` | `Test_1` … `Test_5` | 各 2,000 | 各 2,000 | 单次第 1 轮运行的原始 API 日志（11 列，未评分） |
| | `analysis` | 10,000 | 10,000 | 每条用例每次运行一行，已评分（27 列） |
| | `statistics` | 6 | 6 | 5 次运行 + `Overall`（15 列） |
| `turn2_results.xlsx` | `plan` | 343 | 524 | 第 1 轮 `execute` 失败用例及其澄清问句 |
| | `results` | 343 | 524 | 第 2 轮调用记录 |
| | `analysis` | 343 | 524 | plan 与 results 合并后评分（24 列） |
| | `accumulated statistics` | 6 | 6 | 第 1 + 2 轮累计（8 列） |
| `turn3_results.xlsx` | `plan` | 167 | 142 | 第 2 轮后仍失败用例的第三轮问句 |
| | `results` | 167 | 142 | 第 3 轮调用记录 |
| | `analysis` | 167 | 142 | plan 与 results 合并后评分（24 列） |
| | `accumulated statistics` | 6 | 6 | 第 1 + 2 + 3 轮累计（11 列） |

`plan` 与 `results` 行数必然相同：一条遗留失败用例对应一次调用。随包的第 2 轮 `results` 是**带注释的日志**（18 列，已并入 plan 的列）；新运行生成的是精简的 12 列日志；第 3 轮 `results`（13 列）相当于生成日志加上 `requested_at`。两种形式都是分析脚本的合法输入，因为脚本会按 `(source, case_id, conversation_id)` 重新合并 `plan` 与 `results`。

### 6.2 列名说明

| 列 | 出现位置 | 含义 |
|---|---|---|
| `case_id` | 各处 | `Test data.xlsx` 的主键 |
| `run_file` / `source` | 第 1 轮 / 第 2–3 轮 | 该用例来自 5 次第 1 轮运行中的哪一次（`Test_1` … `Test_5`） |
| `source_row` | analysis、plan | 在 `Test data.xlsx` 中的行号，从 1 开始（不含表头） |
| `conversation_id` | 各处 | Dify 会话 id；第 2–3 轮复用第 1 轮的会话，构成多轮对话 |
| `answer` | 各处 | 模型原始回答（JSON，或以 `##Warning##` 开头的提示语） |
| `answer_class` | analysis | `json` / `warning` / `empty` / `unparseable` |
| `expected_function`、`answer_function` | analysis | 参考指令与回答中的 `Function` 字段 |
| `is_semantic_equal` | 第 1 轮 | 回答 JSON 与参考指令语义相等 |
| `manual_review_correct` | 第 1 轮 | 该行**仅**通过"指令等价规则"被判定为正确（知识库 13 行 / 全量目录 8 行）——它**不代表**人工复核过 |
| `is_metric_correct` | 第 1 轮 | `is_semantic_equal OR manual_review_correct`，准确率即由此列计算 |
| `is_correct` | 第 2–3 轮 | 含义与第 1 轮的 `is_metric_correct` 相同 |
| `failure_type` / `failure_type_2` | analysis | `OK`、`should_execute_but_warning`、`wrong_function`、`right_function_wrong_arguments`、`unparseable_or_empty`、`unexpected_nonwarning` |
| `diff_detail` / `diff_detail_2` | analysis | 逐字段的对比说明 |
| `supplement_query` | plan | 下一轮发送的澄清问句 |
| `is_multiturn` | 第 1 轮 | 有列但恒为空：`Test data.xlsx` 没有多轮标记，多轮行为体现在第 2–3 轮的 `conversation_id` 上 |
| `http_status`、`error`、`*_tokens`、`*_latency_ms`、`requested_at` | 调用日志 | 传输与成本信息，不参与评分 |

`statistics` 与 `accumulated statistics` 每次运行一行、另加一行 `Overall`： `execute_correct_rate = execute_correct / execute_total`，另有 `clarify_warning_rate`、`reject_warning_rate`，以及（第 2–3 轮）`roundN accumulated accuracy = roundN accumulated correct / execute_total`。

### 6.3 单条用例如何判分

规则位于 `Test data and processing/analysis_lib/analyze_first_round.py`，三轮完全一致（`2_analyze_turn1.py` 与 `4_analyze_turn2.py` / `6_analyze_turn3.py` 调用同一组函数）。

1. **解析回答**：去掉 Markdown 代码围栏后做 JSON 解码。若失败且文本以 `##Warning##` 开头，记为 warning；空文本记为 `empty`，其余记为 `unparseable`。
2. **`execute` 用例**：回答 JSON 与参考指令语义相等即正确：
   - `Function` 必须一致；
   - 该函数在 `INLCAD_functions.txt` 中标记为 `Required` 的字段必须存在且相等；
   - `Optional` 字段可以省略；出现时必须与参考值相等，或双方都是"默认值"（空值或该字段的文档默认值）；只在一边出现的字段，只有在该值为默认值时才接受；
   - 比较前的归一化：数字按数值比较，忽略 `; , :` 两侧空白，列表字段接受 `,` 或 `;`，容忍末尾 `%` / `.`，属性字段忽略大小写，单元素数组自动展开，`root` ≡ `RootNode`，属性模式中的 `*…*` 通配符可容忍。
3. **指令等价规则**（第 2 步不成立时的第二次机会，三种与具体用例无关的通用形式）：两个参数列举类函数在都作用于当前选择时可互换；两个属性设置类函数在目标相同、设置的属性与值完全相同时可互换（颜色名到此才归一化为 RGB）；一组 setter 调用组成的数组，等价于一条恰好命名了这些属性的 setter。
4. **`clarify` 与 `reject` 用例**：回答以 `##Warning##` 开头即正确。
5. 准确率的分母只含 `execute` 用例；`clarify` / `reject` 以 warning 率单独报告，不并入准确率。

### 6.4 文件占用与覆盖规则

每个脚本都会先确认目标工作簿没有被 Excel 打开。第 1 轮自动选择下一个空闲的 `Test_N` sheet，`Test_1` … `Test_5` 都存在时直接停止。分析脚本在目标 sheet 已存在时停止，除非传入 `--overwrite`；`3_run_turn2.py` 与 `5_run_turn3.py` 在已存在 `results` sheet 时停止。任何操作都不会静默覆盖，因此下文所有重算命令都在副本上进行。

---

## 7. 复现与验证

### 7.1 直接查看

打开 `result reference (KB)/turn3_results.xlsx`，`accumulated statistics` sheet 即最终结果表；各工作簿的 `analysis` sheet 可以把任意一条用例追溯到它的回答与参考指令。

### 7.2 离线验证评分

环境要求：Python 3.11 与 `pip install pandas openpyxl`（不需要 `requests`，不需要联网，不需要 Dify 账号）。在包根目录执行（命令与英文版完全相同）：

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

预期输出（全量目录一组还会多打印一条 `WARNING` 说明行，含义见本节末）：

```
wrote analysis/statistics to ...\KB\turn1_results.xlsx
turn-2 plan already present; left unchanged
wrote turn-2 analysis (343 rows) and accumulated statistics to ...\KB\turn2_results.xlsx
wrote turn-3 analysis (167 rows) and accumulated statistics to ...\KB\turn3_results.xlsx
```

然后与随包统计逐单元格比对：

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

预期最后一行为 `TOTAL mismatched cells: 0`。6 组比对必须全部为 0，且数值与 §5 的表一致。原件不会被改动——重算出的 sheet 都在 `%TEMP%\inlcad_verify` 里。

`WARNING` 行列出的是 4 条第 1 轮未留下会话 id 的用例，分析时按第 2 轮失败计入。请让 `Test data and processing/` 与 `Dify workflow app …` 目录保持同级——评分引擎要从那里读取字段规范。

### 7.3 对接在线 Dify 完整重跑

这一步会真实发送调用，需要凭据并消耗 token。请在包的**副本**上操作，因为第 2–3 轮会写入它所读取的同一个工作簿。

```powershell
python -m pip install pandas openpyxl requests

$env:INCAD_API_URL = "https://api.dify.ai/v1/chat-messages"
$env:INCAD_API_KEY = "app-..."          # 见 protocol_reproduce_test_data.md §3.2
$env:INCAD_WORKERS = "10"               # 可选
$env:INCAD_SAVE_EVERY = "50"            # 可选

cd "Test data and processing"
python 1_turn1_batch_call_dify.py        # 运行 5 次：依次写入 Test_1 … Test_5
python 2_analyze_turn1.py                # 统计 + 第 2 轮计划
python 3_run_turn2.py                    # 第 2 轮调用
python 4_analyze_turn2.py                # 第 2 轮分析与累计统计
python 5_run_turn3.py                    # 第 3 轮调用（需要人工编写的第 3 轮 plan，见下）
python 6_analyze_turn3.py                # 第 3 轮分析与累计统计
```

分析脚本不加 `--dir` 时读写 `Test data and processing/`；加 `--dir <目录>` 可指向其他工作簿目录（§7.2 就是这样在参考结果的副本上原地验证的）。

几点实践说明：

- **第 3 轮使用人工编写的 plan。** 第 1–2 轮由脚本端到端完成；第 3 轮的 `plan` 是针对第 2 轮后仍失败用例写的第二轮澄清问句，随包 `turn3_results.xlsx` 的 `plan` sheet 就是当时的记录。要新做一轮，需自建 `plan` sheet，列为 `source, case_id, conversation_id, first_natural_language, first_result, second_supplement, second_result, third_natural_language, expected_instruction, second_failure_type`，或复制随包的 sheet 再改。
- **LLM 采样使重跑不会逐字相同。** 回答会有小幅波动，百分比随之浮动；第 1 轮做 5 次正是为了度量这种波动（随包知识库配置的第 1 轮极差为 0.52 个百分点）。
- **耗时与成本。** 第 1 轮 5 次运行实测约 4.5 h（知识库）与约 1.2 h（全量目录）；每种配置 10,000 次调用，第 2–3 轮再加 343–524 次与 142–167 次（知识库共 10,510 次，全量目录共 10,666 次）。
- 脚本里的默认凭据指向**本地 Docker** 部署（`http://127.0.0.1/v1/chat-messages`，app key `app-bP0ka…`），不是云端服务。协议中列出的云端应用为临时提供，长期使用请导入 DSL 到自己的账号。

### 7.4 生成结果时的环境

| 项 | 值 |
|---|---|
| Python | 3.11.7（Windows 10 22H2，64 位） |
| 依赖库 | pandas 2.3.3、openpyxl 3.1.5，requests（仅调用 API 的脚本需要） |
| Excel | 任意 `.xlsx` 读取工具；工作簿为 openpyxl 直出，无宏 |
| 部署应用所用模型 | 对话用 `qwen3.8-flash`，多模态应用另用 `qwen3-max`；provider 为 `langgenius/tongyi/tongyi` |

---

## 8. 数据来源

| | 知识库 | 全量目录 |
|---|---|---|
| 第 1 轮采集 | 2026-09-21，11:01 → 15:28（5 次运行） | 2026-09-24，09:55 → 11:09（5 次运行） |
| 第 2 轮采集 | 2026-09-22，16:28 → 16:37 | （本次运行未记录时间列） |
| 第 3 轮采集 | 2026-09-23，09:25 → 09:26 | （本次运行未记录时间列） |
| 调用次数 | 10,510 | 10,666 |
| 模型 | `qwen3.8-flash` | `qwen3.8-flash` |

工作簿导出自作者的 Dify 工作区；YAML 为对应的 DSL 导出（文件时间为 2026-09-23/24）。两种配置相隔三天采集，工作流逻辑相同，仅检索配置不同。

---

## 9. 审稿人检查清单

确认包完整、内部自洽的最小检查：

1. **文件清单** —— 23 个文件、约 6.5 MB；结构见 §2。
2. **行数** —— `Test data.xlsx` 2,000 行数据；每个 `Test_N` 2,000 行；第 1 轮 `analysis` 10,000 行；第 2 轮 `plan`/`results`/`analysis` 为 343（知识库）/ 524（全量目录）；第 3 轮为 167 / 142。
3. **失败链路闭合** —— 第 2 轮行数等于第 1 轮 `execute` 失败数（343 / 524），第 3 轮行数等于第 2 轮失败数（167 / 142）。
4. **比率可复现** —— 运行 §7.2，应得到 `TOTAL mismatched cells: 0` 且数值与 §5 一致。
5. **抽查一条用例** —— 在 `Test data.xlsx`、`turn1_results.xlsx` → `analysis`、以及原始 `Test_1` 中筛出 `EX-0001`，语句、回答与判定应相互吻合。
6. **没有发生执行** —— 记录中的回答都是 LLM 原文（无包装、无报错），即走的是直通分支、未调用 CAD 桥；回答为指令、`##Warning##` 文本，或少数不可解析字符串（计入 `failure_type`）。

---

*关于本包或测试流程的问题：见上面两个 `protocol_*.md`，或联系论文作者。*
