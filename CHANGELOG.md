# Changelog

## v1.0 — 2026-12-18

首个正式发布版本；此前日期条目保留为开发记录。

### GitHub 发布包

- 中文及 Unicode 转换所需的兼容样式表改为[本地配置](assets/README.md)。补充第三方数据声明、依赖安装路径和部分转换结果说明。

### 正确性修复与发布前校准

- `scan` 与 OMML 预处理的 run 识别把 `w:lastRenderedPageBreak`、`w:softHyphen` 及空普通 run 视为透明排版标记，不再在公式 `w:r` 内插入屏障；修复 215 个候选被误算为 213 个、`nonascii` 1→2 的场景。
- `check` 的 `red_text` 除 MTEF 红色字符外，还检测公式文本中残留的 `\command` 形式 LaTeX 源码（例如 `\widetilde`）；`garbled_text` 的 8 位 GBK 判断现在读取 MTEF typeface，只检查文本样式字体（fnTEXT/USER1/USER2/TEXT_FE），不再把 Symbol/MTEXTRA 数学字体中的 ∈、ℝ、≤ 高位字形误报为乱码。
- `standard`/`final` 的原稿保留审计在比较前忽略 Word 自动插入的仅含 `pPr` 的空 `MTDisplayEquation` 段，避免正常行间公式输出被判为 `protected_text_changed`；非空非公式文本仍逐项比较。
- 文档补充已实测的 MathType 语法边界（`\widetilde`→`\tilde`、`\longrightarrow`→`\rightarrow`）、扫描计数异常排查、小批量 `--ids` 验证顺序，以及 `retry` 只处理裸 LaTeX 失败候选的边界。

### MathType 原生右编号

- `run.py scan` 新增 `display` 状态统计与 `--show` 的 `display_preview`（`ready`/`numbered`/`text_number`/`protected`/`unconfirmed_display`），可用 `--display-ids 1,3-5` 选定已有行间公式。
- `run.py number ... --scheme right` 为已有独立 MathType 公式补 MathType 原生右编号；`run.py convert ... --number right` 用于全新整稿转换后统一加号。由隔离 Word 实例调用 `MTCommand_InsertEqnNum` 与 `MTCommand_UpdateEqns`，保留公式对象并校验 OLE 哈希、段落文本、原生公式文本、书签与编号域后才发布副本。
- 已有原生编号稿拒绝用 `chapter`/`sequential` 静态编号覆盖，避免把动态域改成普通文字；原生右编号禁用 `--sync-refs`，只有静态编号才做旧号→新号文本引用替换。
- 新增 `scripts/mt_right.py`、`scripts/mt_right.ps1`、交互式 `scripts/new_right.ps1` 及完整说明 [references/right-number.md](references/right-number.md)。需要 Word + MathType 7 才能插入/更新原生编号；“仅编号不转换”的 `chapter`/`sequential` 仍为纯 OOXML。

### 统一入口、quiet 模式与 Token 优化

- 新增 `run.py` 统一入口：`scan`、`convert`、`number`、`check`、`continue`、`retry`、`log`；默认 quiet，stdout 只回一行紧凑 JSON 摘要（≤300 token），完整日志/状态写入 `%LOCALAPPDATA%\word-mathtype\runs`，用 `run.py log <run> --errors/--candidates/--full` 按需展开。
- 新增 `fast`（默认）/`standard`/`final` 三种模式：同一转换算法和公式完整性检查；`standard` 增加非公式文本/未选候选/既有 OLE 嵌入保留审计；`final` 再对失败目标自动重试一次并复核。
- 新增稳定 ID 选择：`--ids` 按文档顺序选择原始候选；未选候选经临时私有字符掩码保护后恢复，不转换、不失真。新增 `continue <run>` 增量处理 pending 候选、`retry <run> [--ids]` 只重试仍为裸 LaTeX 的失败候选。
- 编号与引用彻底解耦：`run.py convert` 默认不编号、不改引用；仅 `--number` 编号/排版，仅再加 `--sync-refs` 同步引用；`run.py number` 默认只编号，`--sync-refs` 才改引用。旧 `mathtype_tool.py number` 为兼容仍默认同步，但新增 `--no-sync-refs`。
- Word COM：选中项全为 ASCII 时 `run.py` 用等价 split 路径跳过无意义的 Python OMML 预扫描；删除 OMML 转换成功后一处重复的 `Save()`。原有原稿保护、注册表备份/恢复、watchdog、公式完整性校验全部保留，并增加输入/输出 SHA-256 与原子发布。
- `SKILL.md` 精简为触发、最短命令、选择和约束；详细选项/故障/兼容性移入 `references/`，按需读取。
- 基准（本机，合成文档，默认 fast 与旧 convert+check 对比）与完整方法见 `references/benchmark.md`。

### 性能优化

- 重写 Word 端的 LaTeX 候选扫描：用 `Range.Text` 一次读取段落文本，不再逐字符通过 COM 拼接；仅在少见格式下字符索引不一致时对该段回退。处理完一个段落才移到前一个段落，不再每转换一个公式就从头重扫全文和已处理段落。
- 启动前校验不再额外启动并退出一次 Word：Word 版本从已安装的 `WINWORD.EXE` 读取，STARTUP 模板在 Word 注册表/用户选项记录的目录及默认用户 STARTUP 目录中查找。
- 移除每次 Toggle 后固定的 250 ms 等待；改为直接检查 `InlineShapes.Count`，仅在数量未变化时进行最多 500 ms、25 ms 一次的短轮询。
- 只有确实还有下一批时才等待当前 Word 进程完全退出；最后一批直接返回。满批后先做一次轻量段落扫描，没有候选时不再多开一个空批次。
- `-MaxIterations` 的含义调整为单批内触发实际处理动作的次数（转换尝试、规范化或拆分候选计一次；只跳过/黑名单不计），默认值仍为 500；大量被跳过的非 ASCII 候选不会因此提前停止扫描。

## 2026-12-16

首次公开版本。

### 公式转换

- 将 Word 正文中的 `$...$`、`$$...$$`、`\(...\)`、`\[...\]` LaTeX 文本批量转换为可编辑的 MathType 公式（`Equation.DSMT4`）。
- 含中文或非 ASCII 的公式默认走 Word 原生 OMML → MathType 路径，支持分式、根号、上下标、括号、多行 `aligned`/`align`，以及 `\text{α}`、未映射 Unicode 符号，并保持为单个 MathType 对象。
- 纯 ASCII 公式继续使用 MathType TeX Toggle；可通过 `-CjkMode split|skip` 切回旧行为。
- `aligned` 在 CJK 路径中转换为 `array`，在 ASCII Toggle 路径中按 MathType 习惯转换为 `align`。

### 稳定性与批处理

- 新增 `-MaxFormulas`（默认 200/批），自动分批并重启 Word；每批结束等待旧 Word 进程退出。
- 新增 `-SaveEvery`，定期保存 Toggle 转换进度。
- 新增转换对话框等待、watchdog 超时保护，以及 MathType 注册表值的持久备份、异常自动恢复与手动恢复脚本。
- 新增 `-ConvertExistingOmml`，用于转换中断后的残留 OMML 续跑。

### 兼容性与启动校验

- 明确支持范围：Windows 10/11、Microsoft Word 2016 及以上桌面版（主版本 ≥16）、MathType 7.x、Python 3.10+（默认 `omml` 路径需 `lxml` 和随仓库的 `latex2mathml`）；不支持 Word Online、Word for Mac、WPS、LibreOffice、MathType 6.x。
- `convert_latex.ps1` 启动前新增 preflight：检查 Word 主版本、MathType 7 注册表键、Word STARTUP 中的 `MathType Commands 2016.dotm`，以及默认 `omml` 路径的 Office `MML2OMML.XSL`、Python/lxml/latex2mathml 依赖；不满足会立即失败并列出问题，不会开始处理文档。

### 校验

- `scan`、`check` 新增 `native_omml_equations` 字段；`check` 在残留原生 OMML 时返回 `ok: false`。
- OMML 预处理失败时命令最终以非零状态退出，不再静默报告成功。
- `check` 不再把公式内可读中文视为错误，仍检查红字、乱码和解析失败。

### 已知边界

- 仅支持 Windows 桌面环境下的 Microsoft Word 2016+ 与 MathType 7。
- 不处理页眉、页脚、脚注、文本框、图片型公式及旧版 Equation Editor 3 对象升级。
- 表格内公式可以被转换，但 `number` 不自动编号。
- 需要先满足 README 中的环境与权限要求。
