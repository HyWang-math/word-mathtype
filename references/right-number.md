# MathType 原生右编号

本功能适用于 Windows 桌面 Word、MathType 7 及已启用的 MathType Commands 2016.dotm。使用随 Harness 提供的 Python 和 lxml（版本要求见 [compatibility.md](compatibility.md)）。所有示例中 $skill 是此技能所在目录，$py 指向 Python。

## 给已有独立公式补号

用户说“用图里的右编号”“有编号”“用 MathType 编号”或仅要求给公式编号时，默认用本页原生右编号。根据上下文区分已存在的公式和要手工新建的公式。用户只说转换时维持不编号。只处理明确要求的范围。

```powershell
& $py "$skill\run.py" scan "原稿.docx" --show 10
& $py "$skill\run.py" number "原稿.docx" "右编号副本.docx" --scheme right --display-ids 1,3
```

- 第一个命令返回 display_preview。id 从 1 开始，按正文顶层独立公式候选的文档顺序排列。paragraph 是包含空段在内的顶层段号。LaTeX 源码的 --ids 和已转换行间公式的 --display-ids 是两套编号。文档发生变化后重新扫描。需要全部时省略 --display-ids，或选用 1,3-5 等列表。
- ready 是单个 Equation.DSMT4 对象所在的 MTDisplayEquation 独立段。numbered 是已识别的原生编号域，跳过重复插号。text_number、protected、unconfirmed_display 分别表示已有文本编号、受保护结构和未确认的独立公式。选中这些内容时命令会停止，先复核，再明确指定可处理的 ID。跳过行内公式和表格内公式，不承诺自动转换静态旧号。
- 程序在临时副本中保留公式对象，按公式所在节设置中间和右侧制表位，调用 MathTypeCommands.UILib.MTCommand_InsertEqnNum，再调用 MTCommand_UpdateEqns。MathType 可能更新同一篇中已有的原生编号及关联引用。--sync-refs 禁用，refs_skipped 只表示没有用正则重写普通正文。需要插入新的动态引用时请在 Word 使用 MathType 的“插入引用”。
- 保存前后核对对象数据、段落文字、原生公式文本、书签名称、目标段和 MTPlaceRef / SEQ MTEqn 域。任一验证失败都不发布新编号副本。包含动态域结果更新、保护、复杂结构或多栏时可能停止。不要删除书签、关闭修订或改成文字编号绕开检查。
- 若没有待补号目标且所选均已有编号，则不打开 Word，输出原样副本。对于原生编号稿，统一入口拒绝旧式静态重排；不要绕过 run.py 直接调用旧脚本。每次使用新的输出文件名。
- 文档的 MathType 编号格式优先。本机空白稿测试得到 (1.1)、(1.2)、(1.3)。需要按章重新开始时先用 MathType “章 & 节”设置真正的分隔符，再在“插入编号 → 格式化”选择格式。Word 章标题本身不会变成 MathType 分隔符。不要无授权更改编号风格。

## LaTeX 稿件

```powershell
& $py "$skill\run.py" convert "公式源码.docx" "已转并编号.docx" --number right
```

只适用于明确要求把一整批全新 LaTeX 公式转换并给所有独立公式加号、且没有已有独立 MathType 公式的稿件。\[...\] 与 $$...$$ 为行间候选。含旧公式、只选部分候选或需要逐条选择时，先单独 convert，检查后在转换副本上重新 scan，再只给目标 display ID 补号。standard 或 final 可能因 Word 新增空段而中止，先看日志核实原因。含中文和原有 Word 原生公式的混排稿，不要自动执行原版全篇 OMML 转换。仅编号不经过 LaTeX 转换步骤。

## 新建一条右编号公式

仅用于用户明确要求打开编辑器新建公式，并已确定空段时。不要把该操作用于已经存在的对象。用户自己在 Word 中也可按 Alt+Shift+Q。脚本调用与右编号按钮对应的 MTCommand_InsertRightNumberedDispEqn，打开交互式编辑器，需用户录入内容、关闭编辑器并保存 Word 副本。未确认保存前不得宣称已插入成功。

```powershell
& "$skill\scripts\new_right.ps1" -InputDoc "原稿.docx" -OutputDoc "新公式副本.docx" -Paragraph 8
```

-Paragraph 是 Word 主文档 Paragraphs 集合中从 1 开始的段号，含表格段落。仅允许纯空白回车段，不能用 display ID 替代。先确认位置，向用户说明即将进入交互模式。脚本不发送全局按键，用原生命令，不自动替用户保存。测试版已经核对本机插件命令名和脚本语法，未自动填写交互窗口。

[Wiris 的编号说明](https://docs.wiris.com/en_US/mathtype-7-with-microsoft-office-2016-or-later)与[教程](https://docs.wiris.com/en_US/using-mathtype-7/main-tutorials)区分新建与给已有公式加号。
