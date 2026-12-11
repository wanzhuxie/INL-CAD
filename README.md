# INL-CAD

**Natural-language command generation for CAD — benchmark, results and demo videos.**

INL-CAD turns free-form natural-language requests into structured JSON instructions for 65 CAD functions, via a Dify-hosted LLM workflow. This repository is the supplementary material for the associated manuscript: the 2,000-case benchmark, the workflow definitions, the scoring scripts, the reference results of both evaluated configurations, and screen recordings of the system in use.

| Configuration | Round 1 | Round 2 (cumulative) | Round 3 (cumulative) |
|---|---|---|---|
| Knowledge-base retrieval | 6,507 / 6,850 = **94.99 %** | 6,683 / 6,850 = **97.56 %** | 6,802 / 6,850 = **99.30 %** |
| Whole catalog in the prompt | 6,326 / 6,850 = **92.35 %** | 6,708 / 6,850 = **97.93 %** | 6,757 / 6,850 = **98.64 %** |

Accuracy is over the 1,370 executable cases per run (6,850 across five runs); `clarify` and `reject` cases are reported separately as warning rates.

## Repository layout

| Path | Contents |
|---|---|
| [`Data Results and Verification Package/`](<Data Results and Verification Package/README.md>) | Benchmark, Dify workflow definitions, scoring scripts, reference workbooks — [English](<Data Results and Verification Package/README.md>) / [中文](<Data Results and Verification Package/README.zh-CN.md>) |
| [`Videos/`](Videos) | Four screen recordings (see below) |
| [`LICENSE`](LICENSE) | Apache License 2.0 |

## Start here

- **Numbers at a glance** — `Data Results and Verification Package/result reference (KB)/turn3_results.xlsx`, sheet `accumulated statistics`.
- **Verify the scoring in one minute** — no API key, no Dify account, no CAD software: see §7.2 of the package README; it re-derives all 21,176 scores from the shipped answers (expect 0 mismatched cells).
- **Run it yourself** — `protocol_reproduce_test_data.md` (three-round protocol) and `protocol_import_INLCAD_to_Dify.md` (Dify setup and app import).
- **Requirements** — Python 3.11 with `pandas` and `openpyxl`; `requests` only for new API calls.

## Videos

| File | What it shows |
|---|---|
| `Videos/End-to-end execution qualitative test.wmv` (49 MB) | End-to-end run: request → generated instruction → CAD operation |
| `Videos/INL-CAD example_original.wmv` (16 MB) | The worked example, original version |
| `Videos/INL-CAD example_with feature description.mp4` (23 MB) | The same example with feature descriptions |
| `Videos/Example for object-state mechanism.wmv` (1.5 MB) | The object-state mechanism example |

## License

Released under the Apache License 2.0 — see [LICENSE](LICENSE).

---

## 中文摘要

本仓库是 INL-CAD 论文的补充材料：把自然语言请求转成 65 个 CAD 函数的 JSON 指令，工作流托管在 Dify 上，用 2,000 条用例分三轮澄清对话评测两种提示配置。

- **主要结果**：知识库检索配置 94.99 % → 97.56 % → 99.30 %；全量目录配置 92.35 % → 97.93 % → 98.64 %（准确率只在每轮 1,370 条 `execute` 用例上计算）。
- **数据与脚本**：全部在 [`Data Results and Verification Package/`](<Data Results and Verification Package/README.zh-CN.md>) 中，该目录的中文说明见 [README.zh-CN.md](<Data Results and Verification Package/README.zh-CN.md>)。
- **一分钟自验**：不需要 API Key、Dify 账号或 CAD 软件，按包内 README §7.2 即可用随包回答重算全部 21,176 条评分，结果应与随包工作簿完全一致。
- **视频**：`Videos/` 下有 4 段录屏（端到端执行、示例原始版、带特征描述版、对象状态机制）。
- **许可**：Apache License 2.0。
