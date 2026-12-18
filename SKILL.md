---
name: word-mathtype
description: "整理 Word/.docx 公式：支持 MathType 原生右编号（有编号）、选定行间公式补号、新建右编号公式、LaTeX 转 MathType（含中文/Unicode、自动分批、选择、续跑、重试和检查）、旧静态编号与引用同步。适用桌面 Word 2016+ 与 Windows MathType 7。"
---

# word-mathtype v1.0

统一入口是 `run.py`（quiet；stdout 一行 JSON）。`$skill` 为本目录，`$py` 为 DSH 自带 Python 3.10+。

```powershell
& $py "$skill\run.py" scan 'in.docx'
$r = & $py "$skill\run.py" convert 'in.docx' 'out.docx' --mode fast | ConvertFrom-Json
$r
if ($r.ok) { & $py "$skill\run.py" check 'out.docx' }
if (-not $r.ok -and $r.run) { & $py "$skill\run.py" log $r.run --errors 3 }
```

- 只要求转换时保持默认 fast，不额外编号或改引用。
- 用户要求编号时默认采用 MathType 原生右编号，先读 `references/right-number.md`。已有公式用 `scan in.docx --show 10` 查 display_preview，再用 `number in.docx out.docx --scheme right --display-ids 1,3`；全部补号时省略 --display-ids。保留原生编号，插件会更新序号。禁止静默改用静态编号。
- 全新整稿一并转换和右编号用 `convert in.docx out.docx --number right`。部分转换先单独转，再按新稿的 display ID 补号。只有明确要求新建并手工输入时才运行交互脚本 `scripts/new_right.ps1`，它调用截图“右编号”命令并需要用户完成编辑。仅显式要求静态编号时保留 sequential / chapter；--sync-refs 仅限静态模式。
- 选择公式：`--ids 1,3,5-8`（ID 来自 `scan`，省略=全部；仅处理原始候选，已有 MathType 对象不动）。不完整处理会返回 `pending`；用 `run.py continue <run> --out new.docx` 续跑，用 `run.py retry <run> --out new.docx` 仅重试仍是裸 LaTeX 的失败候选（可加 `--ids`）。已生成但内容错误的 MathType 对象（如 `red_text`，包括残留 `\widetilde` 命令）不在 `retry` 范围，需修源 LaTeX/源副本后重转。
- 三种模式都不改变转换算法或牺牲数学正确性：`fast` 默认，转换后运行公式对象完整性检查（含红字、残留 `\command` 源码、乱码、解析失败）；`standard` 再加原稿保留审计（比较时忽略 Word 插入的空 `MTDisplayEquation` 段）；`final` 再加失败目标自动重试一次并复核。确认兼容性后，交付前建议 `standard` 或 `final`。
- 兼容性不确定或公式较多：先 `scan` 核对 `candidates`/`nonascii`（数字异常先查 run 切分，不展开长日志），再用 `--ids` 小批量 `convert` 并 `check`，确认后再全量转换、最终 `check`。宽/长命令等已知 MathType 写法边界见 `references/compatibility.md`；`w:lastRenderedPageBreak`/`w:softHyphen` 不拆断候选。
- 默认不覆盖已有输出（`--force` 可覆盖），`out` 不得等于输入。不要跳过 `ok`/`failed`/`check`；失败或校验未通过不得称成功。公式完整性检查和所有失败处理见 `references/troubleshooting.md`。
- 摘要之外，完整日志和状态在 `%LOCALAPPDATA%\word-mathtype\runs\<run>.{log,json}`；按需才展开：`run.py log <run> --errors N`、`--candidates N` 或 `--full`。默认 convert 摘要不超过 300 token，不要回传完整日志。
- 环境：Windows 10/11、桌面 Word 2016+、MathType 7.x；默认 `omml` 需要 Python 3.10+、`lxml` 和随仓库的 `latex2mathml`。无须转换/编号/检查时不要启动 Word。
- 执行前确认目标、范围、是否要编号/引用；只做用户明确要求的操作。含非 ASCII 字符的公式走 OMML，先核对 `assets/OMML2MML.XSL`。缺失时提示按 `assets/README.md` 配置并暂停该项转换。`split`/`skip` 会拆字或跳过，仅用于兼容旧行为。原稿保护、注册表备份/恢复和失败续跑细节见 references。

按需读取：`references/usage.md`（完整选项、模式、选择/续跑/重试、编号与引用、旧脚本）；`references/troubleshooting.md`（错误码、检查问题、环境/恢复）；`references/compatibility.md`（版本、中文/Unicode 原理和已知限制）。
