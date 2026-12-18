# word-mathtype 使用详解

`run.py` 是主入口；旧的 `scripts/convert_latex.ps1` 和 `scripts/mathtype_tool.py` 仍保留，参数向后兼容。运行前设置 `$py` 为 DSH 自带 Python（3.10+），`$skill` 为本 skill 目录。

## 1. 一条命令做什么

以下是命令语法。方括号表示可选项，竖线分隔可选值，`<run>` 需替换为实际运行 ID。可直接改用 [README 中的 PowerShell 示例](../README.md#快速开始)。

```text
& $py "$skill\run.py" scan   'in.docx'
& $py "$skill\run.py" scan   'in.docx' --show 10
& $py "$skill\run.py" convert 'in.docx' 'out.docx' [--mode fast|standard|final] [--ids 1,3,5-8] [--force] [--verbose]
& $py "$skill\run.py" convert 'in.docx' 'out.docx' --number right
& $py "$skill\run.py" number 'converted.docx' 'right.docx' --scheme right [--display-ids 1,3]
& $py "$skill\run.py" convert 'in.docx' 'static.docx' --number sequential [--sync-refs]  # 仅旧式静态编号
& $py "$skill\run.py" check  'out.docx'
& $py "$skill\run.py" continue <run> [--out new.docx]
& $py "$skill\run.py" retry <run> [--ids 1,2] [--out new.docx]
& $py "$skill\run.py" log <run> [--errors [N] | --candidates [N] | --full]
```

默认 quiet：stdout 只有一行紧凑 JSON 摘要（≤300 token）；转换脚本、检查详情和日志写入  
`%LOCALAPPDATA%\word-mathtype\runs\<run>.log`（完整文本）与 `<run>.json`（状态、清单、错误、计数）。`--verbose` 才把日志回显到终端。

摘要字段：`ok`、`run`、`op`、`mode`、`converted`、`failed`、`pending`、`check`、`selected`、`out`、`sec`、错误时的 `errs`/`exit`。`converted` 是本次选中且不再残留为裸 LaTeX 的公式数；`pending` 是输出里仍保留、可增量续跑的候选数；`failed` 是本次尝试后仍未转换的选中候选数。

退出码：`0` 成功；`2` 验证/目标未完成/公式检查不通过；`1` 运行错误或参数错误。只有 `ok=true` 才能当作成功。

## 推荐流程（兼容性不确定或公式较多的稿）

1. 先 `scan` 看 `candidates`/`nonascii`，不要先展开完整日志。若数字与独立统计不一致，先核对 `scan --show` 和 `log --candidates`；分页标记等 run 切分问题见 [troubleshooting.md](troubleshooting.md)。
2. 对含有未验证写法的稿，先用 `convert --ids` 小批量试跑（可先用 `scan --show` 查看候选），确认 `ok=true` 且 `check=ok` 后再全量转换。已知 `\widetilde`、`\longrightarrow` 兼容边界见 [compatibility.md](compatibility.md)。
3. 全量转换后再运行 `check`（或使用含内置检查的 `convert`）；失败详情用 `log <run> --errors N` 按需看，不要默认回传完整日志。
4. `retry` 只修仍是裸 LaTeX 的失败候选；对象已生成但内容错误（如 `red_text`）时，修源 LaTeX 或源副本后重新转换。

## 2. 模式（保留同一转换算法，不放松数学正确性）

| 模式 | 行为 |
|---|---|
| `fast`（默认） | 一次优化后的转换；始终执行结构门禁与 `check_doc`（MTEF/红字/残留 `\command` 源码/乱码/缺失嵌入/残留 OMML）和输入哈希保护；不做额外全量原稿审计，不自动重试 |
| `standard` | 在 fast 基础上增加原稿保留审计：非公式文本未变（忽略 Word 插入的空 `MTDisplayEquation` 段）、未选中的 LaTeX 候选完整保留、已有 MathType OLE 嵌入字节级保留 |
| `final` | 在 standard 基础上，对失败的目标公式自动单独重试一次，然后重新检查。适合交付前使用 |

`standard`/`final` 的审计在编号/引用修改前完成（因为编号本来就会改文字）；最终 `check` 在全部请求步骤之后执行。任何模式都不会自动编号或改引用。

## 3. 公式选择、增量处理、失败重试

### 稳定 ID 与选择

`run.py scan` 按文档顺序给正文中每个原始 LaTeX 候选分配连续整数 ID（`1..N`）。`run.py convert --ids 2,4-6` 只转换这些 ID；其余候选被保护并原样保留。未提供 `--ids` 表示全部。`scan` 默认只返回总数；需要看文本时用 `run.py scan in.docx --show 10` 或 `run.py log <scan-run> --candidates 10`。Word 的 `lastRenderedPageBreak`/`softHyphen` 排版标记不会拆断候选；其他结构化边界见 [compatibility.md](compatibility.md)。

ID 始终相对于**当前输入文件**。转换后的输出中还有裸候选时，它的 ID 会重新编号；`continue`/`retry` 已记录所需的输出 ID，不要手动混用旧 ID。

### 增量（继续未处理的候选）

```powershell
# 第一次只做 IDs 1-30（其余 pending）
& $py "$skill\run.py" convert 'in.docx' 'part1.docx' --ids 1-30
# 继续 part1.docx 中仍为裸 LaTeX 的 pending 候选
& $py "$skill\run.py" continue <run> --out 'part2.docx'
```

`continue` 只处理上次 `pending_ids`，不会重新转换已成功的 MathType 对象；也可以直接把部分完成的文档作为 `convert` 的新输入。输入哈希不符（比如手工改过文件）时会拒绝，重新 `scan`/`convert --ids` 即可。

### 失败公式单独重试

任何失败都会在状态中记录 `failed_ids`（相对于该次输出）。没有重试：

```powershell
& $py "$skill\run.py" retry <run> --out 'retry1.docx'
# 只重试某个失败 ID（重试命令的 --ids 取上一轮 failed_ids 的子集）
& $py "$skill\run.py" retry <run> --ids 2 --out 'retry2.docx'
```

重试只选中失败候选，不会重跑已成功的公式。`final` 模式自动做一次同样的重试。若 LaTeX 本身有语法错误，重试仍会失败；请用 `log <run> --errors 20` 看具体 `omml failure` 并修 LaTeX。

`retry` 的边界是“仍是裸 LaTeX 的失败候选”。如果 MathType 对象已经生成但内容错误，例如 `check` 报 `red_text`（含残留 `\widetilde` 命令）、`garbled_text` 或 `parse_error`，它不在 `retry` 范围；需按 `troubleshooting.md` 修源 LaTeX 或源副本后重新转换，或对修正后的源稿先用 `--ids` 小批量验证。

## 4. 编号与引用同步（解耦）

要求编号时先读 [原生右编号](right-number.md)。`--scheme right` 及 `--number right` 使用桌面 Word 和 MathType。此处以下两种为历史静态编号方式。

- `run.py convert ...` **不编号、不改引用**。
- `run.py convert ... --number sequential|chapter`：转换后仅编号并排版行间公式。
- `--sync-refs` 只有与 `--number` 一起用才生效，才把正文旧号引用映射到新号。
- `run.py number in out --scheme chapter|sequential` 只编号/排版；默认 `refs_skipped=true`、不改引用；要同步引用才加 `--sync-refs`。
- 旧 `mathtype_tool.py number` 为兼容仍默认同步引用；加 `--no-sync-refs` 可只编号。`convert_latex.ps1` 不编号。

编号只处理顶层正文段落中的纯公式段；表格内公式不编号。`chapter` 需要识别到 `第X章`、`Chapter N` 或 `1.1 标题`，识别不到会报错，改 `sequential`。引用同步只在单个 `w:t` 内匹配；被 Word 拆成多个 run 的引用不会替换（旧版已知限制）。

## 5. 日志与展开

```powershell
& $py "$skill\run.py" log <run> --errors 10      # 前 10 条结构化错误（默认 3）
& $py "$skill\run.py" log <run> --candidates 20  # 输入清单前 20 条候选及 ID
& $py "$skill\run.py" log <run> --full           # 完整文本日志
```

日志目录可用环境变量 `WORD_MATHTYPE_RUN_DIR` 重定向。默认摘要不包含候选正文、完整错误或完整日志；只有需要定位时再展开，不要批量回传完整日志。

## 6. 与旧脚本的兼容关系

- `scripts/convert_latex.ps1`：原参数（`-In -Out -MaxIterations -CjkMode -Python -MaxFormulas -SaveEvery -MaxBatches -DialogTimeoutSeconds -WordExitTimeoutSeconds -SingleBatch -ConvertExistingOmml`）全部保留。它仍然做 preflight、自动分批、watchdog 和注册表备份/恢复。`run.py` 调用它，并利用公式清单在纯 ASCII 选择时走 `-CjkMode split` 以跳过 Python OMML 预扫描（不会改变 ASCII 公式的 Toggle 流程）。
- `scripts/mathtype_tool.py scan|number|check`：原 CLI 保留；`number` 默认引用同步但可用 `--no-sync-refs` 关闭。`run.py` 复用其 `scan`/`check_doc`/`number_doc`，不启动 Word。
- 旧参数里需要精细控制的场景（自定义批大小、`-CjkMode split|skip`、`-ConvertExistingOmml`、`-SingleBatch`）仍可直接用旧脚本；这时产物不再有 `run.py` 的 quiet 摘要与状态文件。
- `-CjkMode split` 会拆行内中文、跳过行间中文；`skip` 会跳过中文候选。默认 `omml` 保持中文为单个可编辑 MathType 对象，除非调试兼容性，不要用 split/skip。
