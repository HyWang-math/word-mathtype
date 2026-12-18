# word-mathtype

把 Word 正文里的 LaTeX 转成可编辑的 MathType 公式。可只选几条公式，也可整篇分批处理，还能给已有行间公式补上 **MathType 原生右编号**。

适用于 DeepSeek Harness 等支持 Agent Skills 的工具，也可以直接运行 `run.py`。转换和原生右编号需要 Windows 10/11、桌面 Word 2016+ 和 MathType 7。扫描和检查只需 Python 3.10+ 与 `lxml`。

[安装](#安装) · [快速开始](#快速开始) · [右编号用法](references/right-number.md) · [故障排查](references/troubleshooting.md)

> **含中文或 Unicode 的公式**需要另行[配置兼容样式表](assets/README.md)。纯 ASCII 公式转换、扫描、检查和已有 MathType 公式补号可跳过这一步。建议用文档副本试跑。

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![Platform: Windows](https://img.shields.io/badge/platform-Windows-0078D6)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB)](requirements.txt)

当前版本：**v1.0**（2026-12-18，见 [CHANGELOG.md](CHANGELOG.md)）

仓库：<https://github.com/HyWang-math/word-mathtype>

> **English overview** — A Windows Agent Skill/CLI for converting LaTeX text in Word documents into editable MathType equations, including CJK/Unicode formulas via Word OMML (requires a [separate stylesheet](assets/README.md)), with batch processing, equation numbering and validation. Requires Microsoft Word 2016+ (desktop) and MathType 7; the full guide below is in Chinese.

![转换效果示例](docs/demo.png)

## 目录

- [功能](#功能)
- [支持范围](#支持范围)
- [验证环境](#验证环境)
- [性能基准](#性能基准)
- [先决条件](#先决条件)
- [安装](#安装)
- [快速开始](#快速开始)
- [运行入口](#运行入口)
- [命令参考](#命令参考)
- [工作原理](#工作原理)
- [批处理、中断恢复与注册表](#批处理中断恢复与注册表)
- [常见问题](#常见问题)
- [已知限制](#已知限制)
- [项目结构](#项目结构)
- [第三方组件与许可](#第三方组件与许可)
- [免责声明](#免责声明)
- [许可证](#许可证)
- [贡献](#贡献)

## 功能

| 功能 | 说明 |
|---|---|
| **LaTeX → MathType** | 把 `$...$`、`$$...$$`、`\(...\)`、`\[...\]` 转成可编辑 MathType 公式（`Equation.DSMT4`），保留已有 MathType 对象不动 |
| **中文/Unicode 公式** | 默认 `-CjkMode omml`：候选含非 ASCII 字符（`\text{中文}`、`\frac{\text{中文}}{x}`、`x_{\text{中文}}`、`\sqrt{\text{中文}}`、`\left(\text{中文}\right)`、`\text{α}`、未收录 Unicode 符号等）时，经 Word 原生 OMML → MathType 转成 **单个可编辑公式对象**，保留结构，不拆字、不跳过 |
| **纯 ASCII 公式** | 继续走 MathType TeX Toggle（与 `Alt+\` 同一功能），支持常见 LaTeX，`aligned` 按 MathType 习惯转为 `align` |
| **大文件自动分批** | 默认每个 Word 会话最多转换 200 个公式；达到上限后保存，仍有候选时等待旧 Word 退出再启动新 Word 继续；没有下一批或已到最后一轮时直接结束；每 20 个 Toggle 转换保存一次 |
| **MathType 原生右编号（推荐）** | 对已有独立 MathType 行间公式补原生右编号，或把全新整稿转换后统一加号；`--display-ids` 选择指定公式；由 MathType 原生编号域维护并更新序号，不把已有编号静默改为静态文本 |
| **静态编号 + 版式（旧式）** | 仅在明确要求时使用：行间公式顺序编号 `(1)(2)…` 或按章 `(1-1)(1-2)…`，公式居中、编号右对齐（制表位实现；不用于已有原生编号的稿） |
| **静态引用同步** | 仅静态编号模式：按旧号 → 新号映射替换正文中的 `式(1)`、`公式（2）`、`Eq. (1)`；原生右编号的引用由 MathType 维护，`--sync-refs` 禁用 |
| **统一入口、quiet 与模式** | `run.py` 一次调用完成转换和所选校验；默认 `fast`，另有 `standard`/`final`；详细日志在本地，stdout 摘要不超过 300 token |
| **选择、增量与失败重试** | `--ids` 按稳定 ID 只转所选公式；`continue` 继续处理 pending；`retry` 只重跑仍是裸 LaTeX 的失败候选 |
| **盘点 `scan`** | 统计 MathType 对象、原生 OMML、裸 LaTeX 候选、章节标题、已有编号与正文引用 |
| **转换后检查 `check`** | 解析 MathType 公式的 MTEF 数据，报告红字、公式文本中残留的 LaTeX 命令源码、乱码、解析失败，以及尚未转成 MathType 的原生 OMML；公式内出现可读中文不再算问题 |

## 支持范围

| 组件 | 支持范围 |
|---|---|
| 操作系统 | Windows 10/11 桌面环境 |
| Microsoft Word | 桌面安装版，主版本 **≥ 16**（Word 2016/2019/2021/Microsoft 365） |
| MathType | **7.x**（需要 DSMT7 注册表键和 `MathType Commands 2016.dotm`；`Alt+\` 可用） |
| Python | 3.10+ 且安装 `lxml`（默认 `omml` 路径还需要仓库内自带的 `latex2mathml`） |
| 不支持 | Word Online、Word for Mac、WPS、LibreOffice、MathType 6.x |

- 不锁定具体补丁号：Office 2016 及以上均显示主版本 `16.0`，补丁号会随更新通道变化。
- Python 最低版本由随仓库的 `latex2mathml` 3.81.1 决定：该包声明 `Requires-Python >=3.10`；`lxml` 6.1.3 自身要求 >=3.8。Python 3.9 已停止维护，不在支持范围；请使用 3.10+。
- 必须使用已激活、合法授权的 Word 与 MathType。
- 启动时会检查 Word 主版本、MathType 7 注册表键及 Word STARTUP 模板。使用 OMML 路径时还会检查 Office 的 `MML2OMML.XSL`，并在后续转换时使用[本地兼容样式表](assets/README.md)。

## 验证环境

当前版本在以下环境中实测：

- Windows 11（10.0.26300）
- Microsoft Office 2021 x64，Word 16.0.20625.20232
- MathType 7.4.4.516
- Python 3.12.14，lxml 6.1.3
- 通过 `powershell.exe`（Windows PowerShell 5.1）执行转换脚本
- 无 Word/COM 回归测试：`python tests/test_regressions.py`（5 项：排版标记透明、残留 TeX 命令检测、字体乱码校准、空显示段审计）

支持范围之外的环境没有兼容性保证。

## 性能基准

2026-12-17，在同一台 Windows 11 / Word 16 / MathType 7.4.4.516 机器上，用合成文档的单批纯 ASCII 公式测试。任务口径：**转换全部公式并确认均可解析**；before 为旧 `convert_latex.ps1` + 独立 `mathtype_tool.py check`（2 次工具调用），after 为 `run.py convert` 默认 `fast`（1 次调用，内置检查）。

| 公式数 | 版本 | 总耗时 (s) | 工具调用 | 返回文本 token | 准确率 |
|---:|---|---:|---:|---:|---:|
| 5 | before | 13.93 | 2 | 533 | 100% |
| 5 | after | 11.87 | 1 | 63 | 100% |
| 20 | before | 19.49 | 2 | 1,022 | 100% |
| 20 | after | 18.49 | 1 | 62 | 100% |
| 100 | before | 57.88 | 2 | 3,618 | 100% |
| 100 | after | 57.50 | 1 | 62 | 100% |

- 返回文本 token 用 `deepseek-ai/DeepSeek-V4.1-Flash` 官方 tokenizer 统计；准确率是“期望的 N 个公式均为可解析 MathType 对象、零问题、零残留裸候选”的独立读回结果，不代表逐个数学语义证明。
- 运行时间收益随 Word/MathType 负载波动（本轮 5/20/100 条分别约 -14.8% / -5.1% / -0.7%），但工具调用稳定 -50%，返回文本 token 约 -88.2% / -93.9% / -98.3%。三轮重复测量的波动、方法与口径见 [references/benchmark.md](references/benchmark.md)。

## 先决条件

### 转换功能（必须满足）

- 满足上节的“支持范围”：Windows 10/11、Microsoft Word 2016+ 桌面安装版、MathType 7.x，并已激活相应软件。
- Word 的启动模板目录（STARTUP）包含 `MathType Commands 2016.dotm`，并且 Word 中 `Alt+\` 可用；MathType 的 **Convert Equations** 功能也应可用。
- 运行转换时 Word 窗口可见、桌面未锁屏；其他 Word 弹窗和未处理文档最好先关闭。
- `run.py` 在选中项全部为 ASCII 时会跳过 OMML 预处理。选中项包含非 ASCII 字符或直接调用旧版 PowerShell 脚本的默认 `omml` 模式时，预处理需要以下条件。
  - Office 安装目录中的 `MML2OMML.XSL`（Word 自带）；
  - Python 3.10+ 且安装 `lxml`；
  - 仓库内的 `latex2mathml` 和用于后续 OMML 转换的[兼容样式表](assets/README.md)（`assets/OMML2MML.XSL` 由用户提供）。
  - 当前用户能写 MathType 注册表键 `HKCU\Software\Design Science\DSMT7\WordCommands`；脚本会在修改前备份、正常结束时恢复，不需要管理员权限。
  - 若显式使用 `-CjkMode split|skip`，可以不使用 Python/OMML 预处理和临时注册表覆盖，但会放弃默认的单个 MathType 对象路径。
- WPS 不支持这套流程。

### 不依赖 Word / MathType 的命令

`scan`、`check` 只读写 `.docx`，只需要 Python 3.10+ 和 `lxml`，不需要 Word 或 MathType。`run.py number` 的 `--scheme chapter|sequential` 静态编号也不启动 Word；`--scheme right`（原生右编号）需要 Word + MathType。

### 启动前校验

`convert_latex.ps1` 会在复制或修改任何文档之前检查环境，任何一项不满足都会立即退出并列出所有问题：

- Word 主版本 **≥ 16**（Word 2016 及以上）；
- Word 的 STARTUP 目录中存在 `MathType Commands 2016.dotm`；
- MathType 7 注册表键 `HKCU\Software\Design Science\DSMT7\WordCommands` 存在；
- 默认 `omml` 路径还要检查 Python 3.10+、`lxml`、随仓库的 `latex2mathml` 和 Office 的 `MML2OMML.XSL`。

校验通过后会打印一行 `preflight: ...`，再开始处理文档。
校验本身不启动 Word：Word 版本从已安装的 `WINWORD.EXE` 读取，STARTUP 模板在 Word 用户选项/注册表记录的启动目录和默认用户 STARTUP 目录中查找；真正的 Word 会话只用于转换。

## 安装

本仓库同时是一个 Agent Skill 和一个可直接调用的脚本包。克隆后把 **仓库根目录** 作为 skill 目录即可。

### DSH（DeepSeek Harness）

从 [Releases](https://github.com/HyWang-math/word-mathtype/releases) 下载 `word-mathtype-v1.0.zip`，解压后把 `word-mathtype` 文件夹放进 `%USERPROFILE%\.dsh\skills\`。确认 `SKILL.md` 在 `word-mathtype` 的第一层。已有同名目录时请先备份。

也可以用 Git 安装。与上面的 ZIP 方式任选一种。

```powershell
git clone https://github.com/HyWang-math/word-mathtype.git "$HOME\.dsh\skills\word-mathtype"
```

如需项目级安装，可放在项目根目录的 `.dsh\skills\word-mathtype` 下。使用其他 Agent 工具时，按该工具的技能目录约定放置。

### Python 依赖

用运行 Skill 的同一个 Python 解释器执行以下命令。若使用其他安装目录或 DSH 自带的解释器，请相应调整 `$skill` 和 `$py`。已有 `lxml` 时可以跳过安装命令。

```powershell
$skill = "$HOME\.dsh\skills\word-mathtype"
$py = "python"
& $py -m pip install -r "$skill\requirements.txt"
& $py "$skill\run.py" --help
```

仓库已附带 `latex2mathml`。转换含中文或其他非 ASCII 字符的公式前，还需[配置 OMML2MML.XSL](assets/README.md)。

## 快速开始

在 DeepSeek Harness 中，可以这样说。

> 用 word-mathtype 先扫描这份 Word，列出所有行间公式。只给第 1 和第 3 个独立 MathType 公式加原生右编号，另存副本并检查结果。

也可以在存放 `in.docx` 的目录打开 PowerShell，先执行只读扫描。

```powershell
$py = "python"
$skill = "$HOME\.dsh\skills\word-mathtype"
& $py "$skill\run.py" scan '.\in.docx' --show 10
```

按需要选择下面的一条命令。`--ids` 选择 LaTeX 候选，`--display-ids` 选择已有行间公式。两者的编号分开计算。请按实际扫描结果调整序号。

```powershell
# 只转换，不编号
& $py "$skill\run.py" convert '.\in.docx' '.\out.docx'

# 只给已有 MathType 行间公式补原生右编号
& $py "$skill\run.py" number '.\in.docx' '.\right-numbered.docx' --scheme right --display-ids 1,3

# 整篇转换并统一加原生右编号
& $py "$skill\run.py" convert '.\in.docx' '.\numbered.docx' --number right
```

要求编号时优先使用[原生右编号](references/right-number.md)。手工新建公式可用 `scripts/new_right.ps1`。`chapter` 和 `sequential` 保留给明确需要静态编号的场景。

## 运行入口

`run.py` 默认用一行 JSON 返回结果。这里示范只处理一部分候选、检查副本和查看本次转换的错误。请将示例序号改成文档中实际存在的候选 ID。

```powershell
$result = & $py "$skill\run.py" convert '.\in.docx' '.\part1.docx' --mode fast --ids 2,4-6 | ConvertFrom-Json
$result
if ($result.ok) { & $py "$skill\run.py" check '.\part1.docx' }
if ($result.run) { & $py "$skill\run.py" log $result.run --errors 3 }
```

如需继续处理剩余候选，运行 `& $py "$skill\run.py" continue $result.run --out part2.docx`。只重试失败的候选时可用 `& $py "$skill\run.py" retry $result.run --out retry1.docx`。

- **默认 quiet**：stdout 只输出一行 JSON 摘要（≤300 token），不打印转换器/检查器的完整输出。摘要包含 `ok`、`run`、`mode`、转换/失败/pending 计数、`check`、`out` 等；失败时有 `errs`。
- **完整日志**：`%LOCALAPPDATA%\word-mathtype\runs\<run>.log` 和 `<run>.json`（状态、清单、错误、摘要）。按需用 `run.py log <run> --errors N`、`--candidates N` 或 `--full` 展开；默认不把完整日志回传给 Agent。
- **三种模式**：`fast`（默认：优化转换 + 对象完整性检查）、`standard`（fast + 原稿保留审计）、`final`（standard + 失败目标自动重试一次并复核）。三者使用相同转换流程，都不降低数学正确性。
- **公式选择**：`scan` 给原始候选按文档顺序编号 `1..N`；`convert --ids 2,4-6` 只转选中的候选，其余原样保留。未指定 `--ids` 时转换全部。
- **增量处理**：`continue <run>` 只处理上次输出中仍是裸 LaTeX 的 pending 候选；已成功的 MathType 对象不动。输入哈希不符会拒绝。
- **失败重试**：`retry <run>` 只重选上次的 failed 候选，可加 `--ids` 只试其中一部分；`final` 会自动做一次。已生成但内容错误的 MathType 对象（如 `red_text`）不在 `retry` 范围，需修源 LaTeX/源副本后重新转换。
- **编号/引用解耦**：`convert` 默认不编号也不改引用。要求编号时默认用 MathType 原生右编号：已有公式 `number ... --scheme right [--display-ids ...]`，全新整稿 `convert ... --number right`（详见 [references/right-number.md](references/right-number.md)）。原生右编号会更新已有编号域，`--sync-refs` 禁用；旧的 `chapter`/`sequential` 静态编号仅在明确要求时使用，`--sync-refs` 也只用于静态编号。`run.py number` 默认只编号不改引用。
- **原稿保护**  输入与输出必须为不同文件。默认拒绝覆盖已有输出。即使 `ok=false`，转换也可能留下可供检查或续跑的部分结果。使用 `--force` 时，部分结果也可能替换旧输出。请用新的文件名，并查看 `ok`、`failed`、`pending` 和 `check`。

- **日志目录**可用 `WORD_MATHTYPE_RUN_DIR` 重定向。`--verbose`、`scan --show N`、`log --full/--errors/--candidates` 属于显式展开，不计入默认摘要预算。

**兼容性不确定时的推荐顺序**：先 `scan` 核对候选总数与 `nonascii` → 用 `--ids` 小批量试跑并 `check` → 再全量转换 → 最终 `check`。不要一开始就对未知兼容性的整稿直接使用 `final`。

更完整的选项、状态字段、续跑/重试语义见 [references/usage.md](references/usage.md)，右编号见 [references/right-number.md](references/right-number.md)，故障处理见 [references/troubleshooting.md](references/troubleshooting.md)。

## 命令参考

以下 `scripts/` 命令保留以兼容旧用法；新工作流推荐使用上面的 `run.py`。旧脚本直接运行时不会生成 `run.py` 的 quiet 摘要与运行状态文件。

### `mathtype_tool.py`

```text
python mathtype_tool.py scan   <docx>
python mathtype_tool.py number <docx> --out <out.docx> --scheme chapter|sequential
python mathtype_tool.py check  <docx>
```

- `scan`：只读盘点。输出 JSON：`equation_objects_display/inline`、`native_omml_equations`（文档中尚未转成 MathType 的 Word 原生 OMML 数量）、`display_equations`（含旧编号）、`latex_candidates`、`cjk_latex_candidates`、`non_ascii_latex_candidates`、`headings`、`references`、`other_ole_objects`。
- `number`：只改文字、段落属性和制表位；原公式 OLE 对象与预览图保留。`--out` 必须与输入不同，不覆盖原文件；表格内公式不自动编号。旧 CLI 为兼容仍默认同步引用；加 `--no-sync-refs` 只编号；新入口 `run.py number` 默认不改引用，需显式 `--sync-refs`。
- `check`：只读检查。输出 `ok`、`equations`、`parsed`、`problems`、`summary`、`native_omml_equations`；若有原生 OMML 或存在公式问题，`ok` 为 `false`。

`check` 的公式问题代码：

| 代码 | 含义 | 建议 |
|---|---|---|
| `red_text` | 公式里有红色字符，或公式文本中残留 `\command` 形式的疑似未解析 LaTeX 命令（即使 MathType 没把字符标红）；`text` 包含相关片段 | 按原 LaTeX 修好该片段后重转；已生成对象的错误不能靠 `retry` 修 |
| `garbled_text` | 疑似乱码：GBK 字节被当成 Latin-1，或文本样式字体的 8 位字体位置藏着中文；Symbol/MTEXTRA 等数学字体的 ∈、ℝ、≤ 高位字形不参与 GBK 猜测 | 默认 `omml` 路径通常不会产生；若出现，检查是否用了 `-CjkMode split/skip`，或公式被其他工具直接写入了 ANSI 字节 |
| `parse_error` / `missing_embedding` | 公式数据解析失败或 OLE 嵌入缺失 | 多为 Equation Editor 3 旧对象或文件损坏，人工检查 |

`problems[]` 每条带定位：`equation`（全文第几个公式）、`paragraph`（正文段落序号）或 `table`（`{row, col}`）、`display`、`old_number`、`embedding`、`text`、`color_defs` 与 `issues`。

`native_omml_equations` 不进入 `problems[]`，但大于 0 时会让 `ok` 变成 `false`，并附带 `native_omml_warning`。如果是上次转换中断留下的 OMML，可用 `convert_latex.ps1 -ConvertExistingOmml` 续转。

### `convert_latex.ps1`

下方是旧版命令的参数说明。方括号表示可选项，竖线分隔可选值。可直接运行的示例见[快速开始](#快速开始)。

```text
powershell.exe -NoProfile -ExecutionPolicy Bypass -File convert_latex.ps1 `
    -In in.docx -Out out.docx [-Python <python.exe>] [-MaxIterations 500] [-CjkMode omml|split|skip] `
    [-MaxFormulas 200] [-SaveEvery 20] [-MaxBatches 100] [-DialogTimeoutSeconds 600] [-WordExitTimeoutSeconds 30] `
    [-SingleBatch] [-ConvertExistingOmml]
```

| 参数 | 默认 | 说明 |
|---|---|---|
| `-In` | 必填 | 输入 `.docx` |
| `-Out` | 必填 | 输出 `.docx`，必须与输入不同 |
| `-Python` | 自动探测 | 运行 OMML 预处理所需的 Python（需有 `lxml`）；也可设置环境变量 `WORD_MATHTYPE_PYTHON` |
| `-MaxIterations` | 500 | 单批 Word 会话内的最大处理次数（每次转换尝试、规范化或拆分候选计一次；纯跳过/黑名单不计；防止失控） |
| `-CjkMode` | `omml` | `omml`：含非 ASCII 的候选先转 Word 原生 OMML，再由 MathType Convert Equations 转成单对象 MathType；`split`：兼容旧行为，行内 `\text{中文}` 拆成 Word 文本、行间中文跳过；`skip`：跳过所有含中文候选 |
| `-MaxFormulas` | 200 | **每个 Word 会话最多转换多少个公式**（OMML + Toggle 共用额度；多行 `aligned` 等按一个候选计；已有 OMML 若会被转换也计入）。达到后保存并自动启动下一个 Word 进程继续 |
| `-SaveEvery` | 20 | Toggle 路径每转换多少个公式保存一次，降低 Word 崩溃时丢失的进度 |
| `-MaxBatches` | 100 | 自动分批的最大批次数（防止失控） |
| `-DialogTimeoutSeconds` | 600 | 等待 MathType 转换对话框/统计框的超时；主进程 watchdog 会在其后再多等 120 秒后强制结束 Word |
| `-WordExitTimeoutSeconds` | 30 | 需要启动下一批时，等待当前 WINWORD 完全退出的时间；超时且该进程是脚本新建的才强制结束，避免与下一批重叠。最后一批不再等待退出 |
| `-SingleBatch` | 关 | 只跑一批就退出，用于诊断；其余候选留待下次 |
| `-ConvertExistingOmml` | 关 | 即使本次没有插入新 OMML，也转换文档中已有的 Word 原生 OMML（用于上次中断后的续跑） |

## 工作原理

- **默认 `omml` 流程**：
  1. 每批先运行 Python 预处理（`cjk_omml.py`，受 `--max` 限制）：扫描候选，含非 ASCII 字符的候选用 `latex2mathml` 转 MathML，再用 Office 的 `MML2OMML.XSL` 转成 Word 原生 OMML 插入文档；`aligned`/`align` 环境会转成 `array` 以保持多行结构。已有 OMML 也计入批次上限。
  2. Word COM 处理剩余纯 ASCII 候选：逐个调用 `MTCommand_TeXToggle` 转成 MathType OLE；每 `-SaveEvery` 个保存一次。
  3. 对 OMML 调用 `MTCommand_ConvertEqns`：临时设置 MathType 的 `ConvertFrom=8`、目标 MathType OLE、`ConvertMisc` 不提示，并将 `OMML2MMLXSL_DIR/FILE` 指向用户配置的兼容 XSL；辅助脚本自动点击“转换”并关闭统计/错误框。主进程还启动 watchdog，在对话框超时后再等 120 秒后强制结束 Word。
  4. 恢复注册表原值，关闭当前 Word；若本批用满 `-MaxFormulas`，先检查是否还有候选，只有确实需要下一批时才等待旧 WINWORD 完全退出并新建 Word。下批不存在时直接结束（最后一批不等待退出）。
  5. 最后输出形如 `finished: batches=6 totalConverted=1200 ...` 的汇总。默认 200/批时，1200 个公式分 6 个 Word 会话执行。
- **兼容 XSL**：部分新版 Office 的 `OMML2MML.XSL` 与 MathType 7 配合时会出现 “No equations were found and/or updated / 没有要转换的公式”。本仓库通过 MathType 的 `OMML2MMLXSL_DIR/FILE` 注册表项临时改用 `assets/OMML2MML.XSL`，不改 Office 安装目录，也不需要管理员权限。来源与许可见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- **静态编号与版式**（`chapter`/`sequential`）直接改 OOXML：行间公式段为 `[tab] 公式 [tab] （编号）`，通过中心制表位和右制表位实现。
- **MathType 原生右编号**：`--scheme right`/`--number right` 在受控的 Word 实例里调用 `MathTypeCommands.UILib.MTCommand_InsertEqnNum` 与 `MTCommand_UpdateEqns`，插入/更新动态编号域；在发布副本前核对对象哈希、段落文字、原生公式文本、书签和字段。已有原生编号稿禁止用静态 `chapter`/`sequential` 覆盖，避免把域改成普通文字。详见 [references/right-number.md](references/right-number.md)。
- **`check`** 读取 docx 中 OLE 复合文档的 `Equation Native` 流，按 MTEF v5 规范解析颜色、字符字体样式和字符位置；再判断红字、残留 `\command` 源码，以及文本样式字体的 GBK/UTF-8 乱码；不启动 Word。
- **本地运行**：转换和检查都在本机完成，脚本不联网、不上传文档。临时报告/日志写在目标文档所在目录，正常完成后会清理；异常中断时可能残留 `.wordmathtype-*` 文件。


## 批处理、中断恢复与注册表

- **自动分批**：默认每个 Word 会话 200 个公式。`-MaxFormulas` 控制每批上限，`-SaveEvery` 控制 Toggle 路径的保存频率；只有确实需要下一批时，才等待旧 Word 完全退出（`-WordExitTimeoutSeconds`，默认 30 秒）并启动它。满批后会用一次轻量段落扫描确认是否还有候选，避免在正好整除时多开一个空批次；最后一批不等待 Word 退出。此时输出文档已经保存并关闭，可以立即运行 `check`/`number`；后台 Word 进程通常几秒内自行退出。
- **注册表备份**：脚本在修改 MathType 的 `ConvertFrom`、`ConvertTo`、`ConvertMisc`、`ConvertTranslator`、`OMML2MMLXSL_DIR/FILE` 之前，将原值写到  
  `%LOCALAPPDATA%\word-mathtype\mathtype-wordcommands-backup.json`。正常结束时恢复并删除；若上次异常中断，下次运行会先自动恢复。也可以手动运行：
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$skill\scripts\restore_mathtype_registry.ps1"
  ```
- **残留 OMML 续跑**：如果上次在 OMML → MathType 阶段中断，文档中会留着 Word 原生 OMML。此时 `scan` 会显示 `native_omml_equations > 0`，`check` 会返回 `ok: false`；重新运行 `convert_latex.ps1` 并加 `-ConvertExistingOmml` 即可续转。默认模式下，如果本次没有新插入的 OMML，不会主动处理已有 OMML。
- **已有 OMML 的副作用**：只要本次有 OMML 要转换（新插入的或 `-ConvertExistingOmml`），MathType 的 Convert Equations 会转换文档中所有原生 OMML。若原文档有不想转换的原生 OMML，请先备份/移除，或改用 `-CjkMode split|skip`。
- **失败即报错**：OMML 预处理遇到无法解析的 LaTeX 时，会留下该候选并在命令最终以非零状态退出，同时给出失败候选和原因。不会静默把“部分转换”当成功。

## 常见问题

- **Preflight failed**：按报错核对支持范围：Word 版本需 ≥ 16、MathType 7 注册表键、Word STARTUP 中的 `MathType Commands 2016.dotm`、以及默认 `omml` 路径的 Office XSL/Python 依赖。修好后重试；不会生成半成品输出。
- **无法运行宏 / macro unavailable**：Word 未加载 MathType 模板。确认 Word 中 `Alt+\` 能工作、`MathType Commands 2016.dotm` 位于 Word 启动模板目录。
- **“没有要转换的公式”**：通常是 Office 的 `OMML2MML.XSL` 与 MathType 不兼容；请先核对[本地兼容样式表](assets/README.md)的路径和文件摘要。若仍失败，见下一项。
- **转换中途失败或退出**：先重新运行 `convert_latex.ps1`；如果 `check` 显示残留 OMML，加 `-ConvertExistingOmml`。手动路径：打开文档 → MathType → Convert Equations → 勾选“Word 2007 及以上 (OMML) 公式” → 选“MathType 公式 (OLE 对象)” → 转换。
- **`check` 报 `red_text`**：可能是红色字符，也可能是未标红但文本里残留 `\widetilde` 等 LaTeX 命令。修改源 LaTeX/源副本中对应片段后重新转换；不要对已转换的对象反复 Toggle，也不要把 `retry` 当作已生成对象的修复手段。
- **`check` 报 `garbled_text`**：文本样式字体被按 ANSI 写入公式。优先使用默认 `omml` 模式，避免 `split/skip`，或把 LaTeX 简化后重试；Symbol/MTEXTRA 字体中的正常数学符号不再误报。
- **`\widetilde`、`\longrightarrow` 等写法异常**：当前已知兼容边界及可行的较短替代见 [references/compatibility.md](references/compatibility.md)。不要假定所有 wide/long 命令都一样失败，先用 `--ids` 小批量验证。
- **大文件稳妥性**：先用 `-MaxFormulas 100` 实测；程序会在每个批次重启 Word，但最终文档仍需承载全部 MathType 对象。若在打开/保存最终文档时崩溃，可能需要拆分文档。
- **Word 窗口被锁屏或存在其他弹窗**：自动点击和保存都可能失败。保持 Word 可见、不要操作 Word，关闭其他弹窗后重试。

## 已知限制

- 只处理正文段落（含表格单元格中的段落）；转换脚本可进入表格，但静态编号和版式仅处理顶层正文段落，表格内公式不自动编号。启用静态 `--sync-refs` 会在整个 `word/document.xml` 的文本节点中匹配引用，表格和域结果中的文字也可能被替换。原生右编号也只处理顶层独立公式且跳过表格内公式。页眉、页脚、脚注、文本框中的公式和图片型公式不处理。
- 不升级旧版 Equation Editor 3 对象（`check` 对 MTEF v3 报 `parse_error`）。
- `latex2mathml` 不是完整的 LaTeX 引擎；复杂环境、自定义宏、部分罕见 Unicode 或超出其支持范围的语法可能解析失败。`aligned`/`align` 已做 `array` 适配，但仍属有限支持。
- OMML 预处理只识别 `w:p` 直接子级的 `w:r`；跨超链接、内容控件、域、制表符或换行的候选可能落回旧拆字/跳过路径。
- Word 的 `w:lastRenderedPageBreak`、`w:softHyphen` 排版标记即使位于公式 `w:r` 内也不会拆断候选；其他结构化边界仍按上述限制处理。
- Windows 显示缩放、屏幕锁定、不同 MathType 界面语言、远程桌面、以及同时打开的其他 MathType 窗口可能影响自动点击；脚本有等待和 watchdog 兜底，但极端情况下仍可能失败。
- 静态 `chapter`/`sequential` 编号和引用是普通文字，不是 Word 域；改号后重新运行静态 `number` 可幂等重排。`chapter` 编号依赖标题识别（`第X章`、`Chapter N`、`1.1 标题`），识别不到会报错，改用 `sequential`。原生右编号使用 MathType 动态域，格式由文档/MathType 设置决定，不要用静态 `--sync-refs` 混用。
- `check` 的红字/残留命令、乱码判断有启发式成分；公式本身使用红色字符，或公式文本合法地包含 `\command` 字面文本时可能被标出。请结合渲染核对。
- `standard`/`final` 的原稿保留审计忽略 Word 插入的空 `MTDisplayEquation` 段后再比较非空文本；不承诺逐段落版式完全一致。已知 MathType 写法的实测兼容边界见 [references/compatibility.md](references/compatibility.md)。
- 转换依赖 Windows 桌面上的 Microsoft Word 2016+ 与 MathType 7；服务器无桌面、Word Online、Mac 版 Word、LibreOffice、WPS 不适用。
- 默认每个 Word 会话最多转换 200 个公式；只有确实还有下一批时才等待旧 Word 完全退出，最后一批不等待。若需更高上限，可调整 `-MaxFormulas`/`-WordExitTimeoutSeconds`，但受机器内存和 Word 稳定性限制。

## 项目结构

```text
word-mathtype/
├── SKILL.md                          # Agent Skill 的核心说明
├── run.py                            # 统一入口：scan / convert / number / check / continue / retry / log
├── README.md                         # 面向用户的说明（本文件）
├── VERSION                           # 当前版本（1.0）
├── CHANGELOG.md                      # 版本变更说明
├── LICENSE                           # 本项目 MIT 许可证
├── THIRD_PARTY_NOTICES.md            # 第三方组件来源与许可证
├── requirements.txt                  # Python 依赖（lxml）
├── .gitignore
├── .gitattributes
├── docs/
│   └── demo.png                      # 转换效果示例
├── references/
│   ├── usage.md                      # 完整选项、模式、选择/续跑/重试、编号与引用、旧脚本
│   ├── troubleshooting.md            # 错误码、检查问题、原稿保护与恢复
│   ├── compatibility.md              # 版本、中文/Unicode 机制与已知限制
│   ├── right-number.md               # MathType 原生右编号完整说明
│   └── benchmark.md                  # 5/20/100 条优化前后测量与方法
├── tests/
│   └── test_regressions.py           # 不启动 Word 的小型正确性回归测试
├── assets/
│   ├── README.md                     # 本地配置兼容样式表的说明
│   └── LICENSE-achnstu-Apache-2.0.txt
└── scripts/
    ├── mathtype_tool.py              # scan / number / check
    ├── mt_right.py                   # 原生右编号 inventory、校验与调用封装
    ├── mt_right.ps1                  # Word + MathType 原生编号命令（隔离实例）
    ├── new_right.ps1                 # 交互：在空白段新建右编号公式
    ├── convert_latex.ps1             # 转换总控：自动分批 + OMML 预处理 + Word Toggle + MathType 转换
    ├── cjk_omml.py                   # LaTeX → MathML → Word OMML 预处理器
    ├── dialog_convert.ps1            # 自动操作 MathType 转换窗口
    ├── watchdog_word.ps1             # 转换对话框超时的 Word 看门狗
    ├── restore_mathtype_registry.ps1 # 异常后的注册表恢复
    └── vendor/
        ├── latex2mathml/             # latex2mathml 3.81.1（MIT，随仓库分发）
        ├── latex2mathml-3.81.1.dist-info/
        └── LICENSE-latex2mathml-MIT.txt
```

## 第三方组件与许可

- **latex2mathml 3.81.1** 由 Ronie Martinez 开发，代码采用 [MIT 许可](scripts/vendor/LICENSE-latex2mathml-MIT.txt)。其中的 `unimathsymbols.txt` 由 Günter Milde 提供，采用 [LPPL 1.3 或更新版本](https://www.latex-project.org/lppl/)。
- **OMML2MML.XSL** 需在本地[另行配置](assets/README.md)。开发时所用版本的来源、摘要及各项声明见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

## 免责声明

本项目是独立项目，与 Microsoft 或 Design Science 无关联，也不代表其认可。Microsoft Word、MathType 及其相关名称、图标和模板属于各自权利人；本仓库不包含这些商业软件或其安装文件。使用者需要自行取得并遵守相应软件许可。请在合法授权范围内使用本工具，并在批量转换前备份重要文档。

## 许可证

本项目采用 [MIT License](LICENSE) 发布。第三方组件按各自许可证分发，详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

## 贡献

欢迎提交 Issue 或 Pull Request。提交前请：

- 保持所有 `.ps1` 文件为 ASCII 编码（避免 Windows PowerShell 5.1 读取 UTF-8 BOM-less 文件时乱码）。
- 不把包含私人文档、个人信息或未获授权的测试文件提交到仓库。
- 如果改动转换行为，请同时更新 `README.md`、`SKILL.md` 和 `CHANGELOG.md` 中相应说明。
- 运行 `python tests/test_regressions.py` 可执行离线回归测试。`scan`、`check` 和静态编号不启动 Word。转换和原生右编号还需要在安装了桌面 Word 2016+ 与 MathType 7 的 Windows 环境验证。

## 致谢

- 感谢 Ronie Martinez 的 [latex2mathml](https://github.com/roniemartinez/latex2mathml)。
- 感谢 [achnstu/Codex-Formula-Conversion](https://github.com/achnstu/Codex-Formula-Conversion) 提供的 OMML2MML 兼容样式表来源。
