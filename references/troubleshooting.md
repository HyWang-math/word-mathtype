# word-mathtype 故障、校验与恢复

先看摘要里的 `ok`、`failed`、`pending`、`check` 与 `errs`。完整细节按需展开：

```powershell
& $py "$skill\run.py" log <run> --errors 20
& $py "$skill\run.py" log <run> --full
```

## run.py 常见状态与错误码

| 代码/状态 | 含义 | 处理 |
|---|---|---|
| `converter_exit` | `convert_latex.ps1` 非零退出 | 看 `log --errors`/`--full`；常见是 OMML 预处理失败或 Word 宏/超时 |
| `converter` | 从转换日志提取的诊断行，常见 `omml failure: <LaTeX> -- <reason>` | 修对应 LaTeX，重新转换或用 `retry <run>` |
| `target_unconverted` | 本次选中的候选在输出中仍是裸 LaTeX | `retry <run> --out new.docx`（可加 `--ids`）或修 LaTeX |
| `red_text` / `garbled_text` / `parse_error` / `missing_embedding` | 公式对象检查的问题（见下） | 不能称完成；按类型修复 |
| `native_omml` | 文档仍有 Word 原生 OMML | 用旧脚本 `-ConvertExistingOmml` 续转，或 Word 中 MathType → Convert Equations |
| `protected_text_changed` | 忽略 Word 插入的空 `MTDisplayEquation` 段后，非公式文本仍变了（仅 standard/final） | 保留现场并反馈；不要交付 |
| `unselected_changed` | 未选候选没有完整保留（仅 standard/final） | 保留现场；不要交付 |
| `existing_embedding_changed` | 原有 OLE 嵌入字节级丢失/改变（仅 standard/final） | 保留现场；不要交付 |
| `input_changed` | 输入文件的 SHA-256 改变 | 原稿可能被其他程序修改；重新备份原稿再跑 |
| `number_failed` | 明确请求的编号或引用同步失败 | 看日志；用 `run.py number ...` 单独修，不会回滚已生成的转换结果 |
| `check_failed` | 公式对象检查器本身异常 | 看 `log --full`，检查输出 docx 是否完整 |
| `ValueError` 等 `ok:false, exit:1` | 参数、路径、哈希/状态不匹配等 | 看错误 message；重新 `scan`/换 `--out` 或 `--force` |

`failed` 是本次选中后仍未变成 MathType 的候选数（输出中的 `failed_ids`）。`pending` 是输出中还可以继续处理的裸候选（`pending_ids`），由 `continue` 处理。`final` 模式会对失败项自动重试一次，因此 `retried` 可能出现。

### `retry` 的适用范围

`retry <run>` 只重选上一轮 `failed_ids` 中仍是裸 LaTeX 的候选，不会重跑已成功的公式。若对象已经生成但内容有误，例如 `check` 报 `red_text`、`garbled_text`、`parse_error` 或 `missing_embedding`，它不属于“裸候选”失败，不在 `retry` 范围。请按错误类型修正源 LaTeX 或源副本后重新转换；`final` 的自动重试同样只针对裸候选失败。

## 公式对象检查（check）

`run.py check` / 转换后的内部检查复用原 `check_doc`，只读 docx，不启动 Word：

- `red_text`：MTEF 中有红色字符，或公式文本中出现 `\widetilde` 这类 `\command` 形式的疑似未解析 LaTeX 命令（即使 MathType 没把字符标红）。修源 LaTeX 后重转；已是红字对象不在 `retry` 的裸候选范围。
- `garbled_text`：疑似 GBK/ANSI 乱码或 8 位字体位置藏中文。判断只在文本样式字体（fnTEXT/USER1/USER2/TEXT_FE）上进行；Symbol/MTEXTRA 等数学字体中的 ∈、ℝ、≤ 高位字形是正常符号，不再按 GBK 猜测。默认 OMML 路径通常不产生乱码；若仍出现，先确认未使用 `-CjkMode split|skip`。
- `parse_error` / `missing_embedding`：OLE/MTEF 解析失败或嵌入缺失；旧 Equation Editor 3 对象也会 `parse_error`，不能当作已转成 MathType。
- `native_omml_equations > 0`：仍有原生 OMML；`check` 会返回 `ok:false`。
- 公式内出现可读中文是预期情况，不是问题。

`check` 只证明对象可解析、无红字/残留命令/乱码/缺失嵌入及残留 OMML；不证明数学语义与目标公式逐一等价。红字由颜色和文本中的 `\command` 残留共同判断，乱码判断有启发式成分。“数学等价”的最终人工核对仍重要。

`standard`/`final` 额外做原稿保留审计：按顺序比较非公式文本时忽略 Word 自动插入的、仅含 `pPr` 的空 `MTDisplayEquation` 段落。如果仍报 `protected_text_changed`，请保留现场并用 `log <run> --errors` 查看；不要忽略该错误直接交付。

## scan 计数与 run 切分

Word 的 `w:lastRenderedPageBreak`、`w:softHyphen` 是透明排版标记，即使落在公式 `w:r` 内部或单独形成空 run，也不会拆断候选。如果 `scan` 的 `candidates`/`nonascii` 与独立统计不一致，先用 `scan --show 10` 或 `log <scan-run> --candidates 20` 核对；超链接、内容控件、域、tab、换行、图片、修订等仍是候选边界，可能使复杂 run 切分的预期与普通文本统计不同。

## 预处理/环境失败

- `MathType OMML compatibility stylesheet not found` 表示本地缺少 `assets/OMML2MML.XSL`。请按[配置说明](../assets/README.md)准备文件，再用副本测试。
- `Preflight failed`：检查 Word 主版本 ≥16（16.0.20625.20232 已验证）、MathType 7 注册表键、Word STARTUP 中的 `MathType Commands 2016.dotm`、默认 `omml` 路径的 Office `MML2OMML.XSL` 和 Python 3.10+/lxml/latex2mathml。输入文件不会被修改。
- `macro unavailable` / 无法运行宏：Word 未加载 MathType 模板，先确认 Word 里 `Alt+\` 可工作并关闭其他 Word 弹窗。
- `OMML preprocessing failed for N candidate(s)`：`cjk_omml.py` 无法解析部分 LaTeX；这些候选保留原处，其他转换可能已完成。修 LaTeX 后用 `run.py retry <run>` 只重试失败候选。
- `MathType Convert Equations left N OMML`：OMML→MathType 没全部完成。旧脚本可加 `-ConvertExistingOmml` 重跑；或打开文档手动 MathType → Convert Equations（勾选 Word 2007 及以上 OMML → MathType OLE）。
- `WARNING: found leftover MathType registry backup`：上次异常中断后脚本已先自动恢复。若恢复失败，运行 `scripts\restore_mathtype_registry.ps1`；备份在 `%LOCALAPPDATA%\word-mathtype\mathtype-wordcommands-backup.json`。
- `WARNING: reached MaxBatches`：批次上限用尽，可能还有候选；调大 `-MaxBatches` 或改用 `run.py continue`。

## 原稿保护与恢复

- `run.py` 永不写入输入；输出先写入临时目录，状态计算后写入输出。即使 `ok=false`，也可能保留部分转换结果用于检查和续跑。默认拒绝覆盖已有输出，需 `--force`。输入 SHA-256 在前后校验。
- 转换仍通过旧脚本执行：MathType 注册表 6 个值在修改前持久备份（`%LOCALAPPDATA%\word-mathtype\mathtype-wordcommands-backup.json`），正常结束或异常时由脚本恢复；下次发现遗留备份会先自动恢复。手动恢复：`powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skill\scripts\restore_mathtype_registry.ps1"`。
- 超时保护：`dialog_convert.ps1` 自动处理 MathType 对话框；`watchdog_word.ps1` 在 `DialogTimeoutSeconds+120` 秒后结束 Word；每批只在需要下一批时等 Word 完全退出；最后一批返回时 docx 已保存关闭，可立即 `check`，Word 可能在后台再退出几秒。
- 部分完成或失败时，`run.py` 可能仍发布一个有效但未完全成功的输出以便检查/续跑；`ok=false`、`exit 2` 与错误码是权威信号。不要把它当成功交付。

## 已知限制

- 只处理顶层正文段落与正文表格中可扫描的段落；页眉/页脚/脚注/文本框、图片型公式、旧 Equation Editor 3 升级不处理。`number` 只对顶层正文的纯公式段编号；表格内公式不自动编号。
- OMML 预处理器只识别直属于 `w:p` 的普通 `w:r`；跨超链接、内容控件、域、tab、换行等的候选可能走旧拆字/跳过路径。引用同步只在单个 `w:t` 内匹配；被 Word 拆到多个 run 的引用不自动替换。
- 版本：Windows 10/11、Word 2016+ 桌面版、MathType 7.x；不支持 Word Online、Word for Mac、WPS、LibreOffice、MathType 6.x。Python 3.10+；转换（默认 omml）还需 lxml 和仓库内 latex2mathml；盘点、检查和静态 `chapter`/`sequential` 编号只需 Python+lxml；原生右编号需要 Word+MathType。
- 默认 OMML 预处理器对复杂环境/自定义宏/部分罕见 Unicode 有限制。默认模式的中文/Unicode 公式保持为单个可编辑 MathType 对象；`split`/`skip` 是为兼容旧行为，不推荐。
- `run.py log` 不会发送文件到任何地方；日志可能含文档路径和公式文本，注意本地分享范围。
