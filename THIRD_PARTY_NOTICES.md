# Third-Party Notices

本项目（word-mathtype）以 MIT License 发布。随附的第三方代码和数据保留各自的许可。下文也记录了需要用户自行配置的外部文件。

## latex2mathml 3.81.1

- 用途：将 LaTeX 转为 MathML，供 OMML 预处理路径使用。
- 位置：`scripts/vendor/latex2mathml/`、`scripts/vendor/latex2mathml-3.81.1.dist-info/`
- 作者：Ronie Martinez
- 许可证：MIT License
- 上游：https://github.com/roniemartinez/latex2mathml
- 许可全文：`scripts/vendor/LICENSE-latex2mathml-MIT.txt`
- [PyPI 3.81.1](https://pypi.org/project/latex2mathml/3.81.1/) 的模块代码和数据文件保持原样。打包时只保留所需的分发元数据，并按实际附带的文件整理 `RECORD`。

### unimathsymbols.txt

- 路径为 `scripts/vendor/latex2mathml/unimathsymbols.txt`，用于 Unicode 数学符号映射。
- © 2011 Günter Milde。文件头声明采用 [LaTeX Project Public License 1.3 或更新版本](https://www.latex-project.org/lppl/)，原始声明已保留。参见 [LPPL 1.3c 全文](https://www.latex-project.org/lppl/lppl-1-3c/)。

## OMML2MML.XSL（外部文件）

公开仓库和发布 ZIP 均不附带此样式表。需要把 Word OMML 转换为 MathType 对象时，请按[配置说明](assets/README.md)使用自己有权使用的兼容版本。

- 开发时参考的[上游文件（固定提交）](https://github.com/achnstu/Codex-Formula-Conversion/blob/ddb739209ac74aafcb2064c1b6071bfda4986ee5/assets/OMML2MML.XSL)获取于 2026-12-16。
- 测试文件的 SHA-256 为 `FFE3B951E168210D991ABC1372BFAFA3C5641331AF44E7CBF5C92D584A02AB44`。
- [上游仓库](https://github.com/achnstu/Codex-Formula-Conversion)标注 Apache-2.0，[上游许可证副本](assets/LICENSE-achnstu-Apache-2.0.txt)仅作来源记录。该 XSL 没有内嵌版权声明，其原始许可及再分发权限尚未独立核实。

## Microsoft Word / Design Science MathType

本项目不包含 Microsoft Word、MathType、MathType Word 启动模板或其安装文件。Microsoft Word 与 MathType 为各自权利人的产品/商标；使用者需要自行取得并使用相应软件许可。

## 其他

`docs/demo.png` 为本项目转换效果截图；其中的 Word 界面和字体属于各自权利人，截图仅用于说明本工具的输出效果。
