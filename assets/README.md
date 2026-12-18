# 配置中文和 Unicode 公式转换

只运行 `scan`、`check`、给已有 MathType 公式补右编号，或用 `run.py` 只转换纯 ASCII 候选时，可以跳过本页。

公式里含有汉字、希腊字母等非 ASCII 字符时，需要两份转换方向相反的样式表。Office 自带的 `MML2OMML.XSL` 负责第一步。第二步由 MathType 使用兼容的 `OMML2MML.XSL`，这个文件需自行配置，公开包未附带。

1. 从有权使用的来源取得兼容的 `OMML2MML.XSL`。可在[来源记录](../THIRD_PARTY_NOTICES.md)中查看测试版本和摘要。
2. 把该文件复制到本页所在的 `assets` 目录。保留 Office 安装目录中的所有原文件。
3. 在项目根目录运行下面的 PowerShell 命令，核对文件内容是否与测试版本一致。

```powershell
Get-FileHash -LiteralPath '.\assets\OMML2MML.XSL' -Algorithm SHA256
```

测试版本的 SHA-256 为 `FFE3B951E168210D991ABC1372BFAFA3C5641331AF44E7CBF5C92D584A02AB44`。其他版本可能与 MathType 7 不兼容。用副本先试一条中文公式，再处理长文档。没有该文件时请跳过需要 OMML 转换的任务。

这份文件已列入 `.gitignore`。使用浏览器上传时请手动排除本地添加的文件。
