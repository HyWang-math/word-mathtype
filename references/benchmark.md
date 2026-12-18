# 2026-12-17 优化前后基准

本机单轮基准，供核对优化幅度；绝对秒数会受 Word/MathType 首次加载、后台负载和机器差异影响。

## 环境与方法

- Windows 11、Microsoft Office 2021 x64 / Word 16.0.20625.20232、MathType 7.4.4.516、Python 3.12.14。
- 合成文档：5 / 20 / 100 个纯 ASCII 公式，每个公式一个短段落（`$a_i x + b_i = c_i$`，无编号、无分页等额外操作）。文档在开始前生成，未与旧版共用输出。
- **before**：旧版 skill（2026-12-17 的上一版，尚无 `run.py`）：先运行旧 `scripts/convert_latex.ps1`，再运行旧 `scripts/mathtype_tool.py check`。Agent 需要 2 次工具调用。
- **after**：新版 `run.py convert in.docx out.docx`（默认 `fast`，含内置公式检查）。Agent 需要 1 次工具调用。
- 时间用 Python `perf_counter` 包住子进程执行；包含进程启动和转换/检查的实际时间；不在两次运行之间等 Word 退出（等待不计时，但会等到旧 Word 消失再启动下一项）。
- 返回文本 token 用 `deepseek-ai/DeepSeek-V4.1-Flash` 的官方 `tokenizer.json`（Hugging Face revision `314113f8a7dadb388215396ba5fbee2c610a04d6`，`tokenizers` 1.0.0）计数，计入对应调用的 stdout+stderr；before 为 convert+check 两次输出之和，after 为一次摘要。
- **准确率定义**（独立读回校验，不属于 Agent 工具调用预算）：该文档期望的 N 个公式都成为 MathType 对象并可被旧 `mathtype_tool.py check` 解析，且 `problems=0`、`native_omml_equations=0`、输出不再有裸 LaTeX 候选。它衡量转换/对象完整性；不等于逐个证明数学语义等价。

## 结果（最终代码，第三轮完整测量）

| 公式数 | 版本 | 总耗时 (s) | 工具调用 | 返回文本 token | 准确率 |
|---:|---|---:|---:|---:|---:|
| 5 | before | 13.93 | 2 | 533 | 100% (5/5) |
| 5 | after | 11.87 | 1 | 63 | 100% (5/5) |
| 20 | before | 19.49 | 2 | 1,022 | 100% (20/20) |
| 20 | after | 18.49 | 1 | 62 | 100% (20/20) |
| 100 | before | 57.88 | 2 | 3,618 | 100% (100/100) |
| 100 | after | 57.50 | 1 | 62 | 100% (100/100) |

- 工具调用：所有规模从 2 降到 1（—50%）。
- 返回文本 token：533→63、1,022→62、3,618→62（约 -88.2%、-93.9%、-98.3%）。
- 准确率：所有 before/after 均为 100%；转换后的对象逐一可解析且无残余候选。
- 运行时间：本轮分别约 -14.8%、-5.1%、-0.7%。收益比 token 小且随 Word/MathType 负载波动；主要来自纯 ASCII 选择跳过 Python OMML 预扫描、保存去重、内嵌对象检查合并到同一调用。Word 的逐公式 TeX Toggle 仍是主要耗时。

## 重复性说明

共完整跑了三轮，返回 token、工具调用数与准确率完全一致。运行时间出现明显系统波动（例如 100 条 before 在 57.88–71.03 秒之间）：

| 轮次 | 5 条 before/after | 20 条 before/after | 100 条 before/after |
|---|---:|---:|---:|
| 1 | 13.78 / 12.98 | 23.44 / 22.19 | 70.90 / 73.16 |
| 2 | 14.18 / 13.64 | 22.60 / 22.59 | 71.03 / 66.37 |
| 3（最终） | 13.93 / 11.87 | 19.49 / 18.49 | 57.88 / 57.50 |

三轮中 after 在 5/20 条通常略快，100 条大致持平或略快；不应将某一轮的百分比当作稳定承诺。稳定收益是工具调用从 2 降到 1、返回文本 token 降约九成，以及以同一次调用给出可验证结果。

## 相关文件

- `SKILL.md` 修订后实测约 1120 token（同一官方 tokenizer，含 frontmatter）；精简目标为 ≤1,200。
- 默认 `run.py convert --mode fast` 摘要实测 62–63 token（≤300 目标）。
