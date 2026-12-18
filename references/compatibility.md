# 兼容性、中文/Unicode 与已知限制

## 支持范围

| 组件 | 要求 |
|---|---|
| 操作系统 | Windows 10/11 桌面环境 |
| Word | Microsoft Word 2016 或以上桌面安装版，主版本 ≥16；Word Online、Mac 版 Word 不支持 |
| MathType | 7.x，需有 `HKCU\Software\Design Science\DSMT7\WordCommands` 及 STARTUP 中的 `MathType Commands 2016.dotm`，`Alt+\` 可用 |
| Python | 3.10+；`scripts/mathtype_tool.py`、`run.py scan/check` 和静态 `number` 的 Python 依赖只有 `lxml`；默认 `omml` 转换还需仓库自带 `latex2mathml`；原生右编号另需下面的 Word/MathType |
| 不支持 | Word Online、Word for Mac、WPS、LibreOffice、MathType 6.x |

已验证：Windows 11（10.0.26300）、Microsoft Office 2021 x64 / Word 16.0.20625.20232、MathType 7.4.4.516、Python 3.12.14、lxml 6.1.3。其他 Word/MathType 补丁版本未逐一验证；不锁定补丁号。Office 2016+ 均显示主版本 16.0。

转换前 preflight 会检查 Word 版本、MathType 7 注册表键、Word STARTUP 里的 MathType 模板，默认 `omml` 路径还检查 Python/lxml/latex2mathml 与 Office `MML2OMML.XSL`。preflight 不单独启动 Word：Word 版本读取 `WINWORD.EXE` 文件版本，STARTUP 模板在 Word 用户选项/注册表记录的目录及 `%APPDATA%\Microsoft\Word\STARTUP` 查找。MathType 的 Convert Equations 与 TeX Toggle 宏必须随加载项可用；Word 窗口须可见、桌面不能锁屏。Python 3.10+ 的最低版本来自随仓库的 latex2mathml 3.81.1（其声明 Requires-Python >=3.10）；lxml 6.1.3 自身要求 >=3.8。Python 3.9 已 EOL，不在支持范围。

## 中英文/Unicode 的机制

- 纯 ASCII LaTeX 候选默认走 MathType 的 `MTCommand_TeXToggle` 宏逐条转成 MathType OLE；`run.py` 在选中项全为 ASCII 时用等价的 split 路径跳过无意义的 Python OMML 预扫描。
- 含非 ASCII（中文、Unicode 数学符号、`\text{α}`、未收录符号等）的候选默认 `-CjkMode omml`：`cjk_omml.py` 用 latex2mathml 生成 MathML，再用 Office `MML2OMML.XSL` 转成 Word 原生 OMML 插到原位；随后 MathType `MTCommand_ConvertEqns` 把它转成 **单个** 可编辑 MathType 公式对象。分式、根号、上下标、括号、多行 aligned/align 保持结构。
- MathType TeX Toggle 会把非 ASCII 按 ANSI 写成 8 位字节，产生 `ÖÐÎÄ` 之类乱码，所以不要用 `-CjkMode split|skip` 替代默认中文路径。`split` 会将 `\text{中文}` 拆成普通文本、行间中文跳过；`skip` 跳过所有含中文候选。它们只是旧行为兼容开关。
- 默认 OMML 路径需要 Python/lxml/latex2mathml、Office 的 `MML2OMML.XSL` 和[用户另行配置的 OMML2MML.XSL](../assets/README.md)。只盘点/检查以及静态 `chapter`/`sequential` 编号不需要 Word/MathType，原生右编号需要 Word + MathType。
- 转换窗口由 `dialog_convert.ps1` 自动点击；`watchdog_word.ps1` 超时强制结束 Word。MathType 注册表 6 个值（ConvertFrom/ConvertTo/ConvertMisc/ConvertTranslator/OMML2MMLXSL_DIR/FILE）在修改前备份到 `%LOCALAPPDATA%\word-mathtype\mathtype-wordcommands-backup.json`；正常结束/异常恢复，下次发现残留备份会先自动恢复。可用 `scripts\restore_mathtype_registry.ps1` 手动恢复。

## 已确认的 MathType 语法兼容边界

以下为 MathType 7.4.4.516 实测确认的写法；不是穷举列表，也不自动改写源 LaTeX。

| 写法 | 当前表现 | 可行替代 |
|---|---|---|
| `\widetilde{...}` | ASCII Toggle 路径可能留下红色 `\widetilde` 源码；只看颜色可能漏掉（新版 `check` 会检查文本中残留的命令） | `\tilde{...}`；数学含义相同，波浪号略窄 |
| `\longrightarrow` | ASCII Toggle 路径可能出现 `U+FFFD`/菱形乱码；含中文的 OMML → MathType 路径还可能留下多余文本 | `\rightarrow`；显示正常，箭头略短 |

其他 wide/long/带参数箭头（如 `\widehat`、`\overrightarrow`、`\xrightarrow`）不能由这两个样本推断为同样失败，也不应统一删除 `wide`/`long`。遇到兼容性不确定的稿，先用 `scan` 核对候选数，再用 `convert --ids` 小批量试跑并执行 `check`；确认后再全量转换。修正应改源 LaTeX 或源副本中的写法，再重新转换；已经生成的错误 MathType 对象不在 `retry` 范围。

## 已知限制

- 只处理正文与表格中的段落；页眉、页脚、脚注、文本框、图片型公式、旧 Equation Editor 3 对象升级不处理。`number` 只处理顶层正文的纯公式段；表格内公式不自动编号。`check` 不支持 MTEF v3，旧对象会报 `parse_error`。
- OMML 预处理只扫描直属 `w:p` 的普通 `w:r`；跨超链接、内容控件、域、tab、换行的候选可能不走 OMML 路径，回旧拆字/跳过。选择掩码也只保证按当前清单的候选；复杂结构化段落里的候选请先用 scan 核对 ID/数量和输出结果。
- Word 的 `w:lastRenderedPageBreak`、`w:softHyphen` 是透明排版标记（即使位于公式 `w:r` 内部或单独成为空 run），不会拆断候选；超链接、域、tab、换行、图片、修订等仍作为候选边界。
- `check` 检查对象可解析、无红字/残留 `\command` 源码/乱码/缺失嵌入与残留 OMML，不证明数学语义逐个等价；红字按颜色并辅以公式文本中的命令残留判断，乱码按文本样式字体的 GBK/UTF-8 可还原性启发式判断，Symbol/MTEXTRA 等数学字体的高位字形不参与 GBK 猜测。`standard`/`final` 的保留审计覆盖非空的非公式文本、未选候选与既有 OLE 嵌入，比较时忽略 Word 插入的空 `MTDisplayEquation` 段；最终仍需对数学内容负责。
- `run.py` 的默认输出不覆盖已有文件（`--force` 才覆盖）；`--out` 不能等于输入。`continue`/`retry` 依赖上一次输出的 SHA-256 与状态，手动编辑输出后哈希不匹配会拒绝；此时重新 `scan`/`convert --ids`。
- Word 文档若已有原生 OMML，在默认 `omml` 路径插入/转换新 OMML 时会一并被 MathType Convert Equations 转换；若只想保留它们，先备份/移除或用旧脚本/策略。转换脚本遇到已有 OMML 会计入本批并警告。
- 静态 `chapter`/`sequential` 编号和引用是普通文字（不是 Word 域/书签），不会自动更新；改号后重跑静态 `number` 可幂等重排。原生右编号使用 MathType 原生编号域，格式由文档设置决定，`--sync-refs` 不用于它。`chapter` 标题识别不到会报错，改 `sequential`；静态引用同步不处理跨 `w:t` 拆分的引用。
- `run.py` 静默模式下 stdout 只一行摘要；`--verbose`、`scan --show N`、`log --full/--errors/--candidates` 会主动返回更多，按需使用。
- Windows PowerShell 5.1 脚本故意保持纯 ASCII；`.ps1` 请用 `powershell.exe -NoProfile -ExecutionPolicy Bypass -File` 调用。Python 临时目录须可写：`run.py` 为转换子进程设置独立 TEMP/TMP；直接运行旧脚本时如遇 Add-Type 临时文件错误，先把 TEMP/TMP 指向可写目录。
- 数学公式的 MathType 内部 MTEF 解析由 `check` 完成；公式的精确语义/等价性不由自动检查保证。
