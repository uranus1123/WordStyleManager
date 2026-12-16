# Word 样式管家 · 0.1.4 预览版

把已有 Word 文档整理成指定模板的格式。选择外部模板后，可以同步样式、清理未使用的样式、修复异常别名，并按页面可用宽度缩小图片与表格。

**Word Style Manager** is an open-source tool for Microsoft Word on Windows. Apply external templates, repair style aliases, and resize oversized images and tables. Issues and pull requests in English or Chinese are welcome.

[功能说明与操作指南](docs/功能说明.md) · [下载安装包（v0.1.4）](https://github.com/uranus1123/WordStyleManager/releases/tag/v0.1.4)

适用于 Windows x64、64 位 Microsoft 365 桌面版 Word 和 .NET Framework 4.8。Office 接口已嵌入加载项，只有编译时需要 Office PIA。仓库不含业务模板，直接读取外部文件。

## 选择运行方式

- **Word 功能区** 使用 `WordStyleManager-Setup.exe`。0.1.4 修复了功能区控件标识重复的问题。关闭 Word 后直接覆盖安装，打开文档，在“开始”旁选择“样式管家”。
- **免安装浮动面板** 先用 Word 打开目标文档，再运行 `WordStyleManager-Standalone.exe`。无需注册本加载项，复用同一套文档操作。切换文档后点“连接当前 Word 文档”。只运行其中一种方式即可。

## 使用

1. 退出全部 Word 窗口，运行 Releases 中的 WordStyleManager-Setup.exe。选“是”安装或修复，选“否”进入诊断与卸载选项。仅写入当前用户目录和注册表，未签名。
2. 打开本地 DOCX 副本，进入“样式管家”，选择可信 DOTX 或 DOCX。模板须先关闭。同步会将模板路径记入文档变量，外发前请注意路径隐私。
3. 点击“同步样式”，复核编号和版面并保存。使用浮动面板搜索、双击套用样式。切换文档后请从功能区重新打开。
4. “检查清理”列出未引用的模板外自定义样式，经确认才删除。已被正文或其他样式引用的项目保留。不会按相似名称强行合并。
5. “修复副本”从已保存的文件生成副本，只修复能唯一匹配模板的连续逗号名称及空白、重复别名。保留正常别名。原文档不会自动切换到新副本。
6. 先进行图表适配，再锁定样式。锁定为 Word 格式限制，无密码，不是权限控制。解锁仅处理本工具记录的锁定。不要在保护、协同编辑或修订中的文档执行批处理。

批量操作前请保存，原文件自动备份到同目录。修改后先复核再保存。不要将备份与工作文件同时分发。

## 范围

图表适配覆盖正文嵌入图片和常规等列结构表格，按节及可用宽度缩小，分栏取最窄栏。浮动图、页眉页脚、复杂表格和自动换行需要人工复核。Word 的自动重排可能改变分页。
本版没有批量跨文档处理、样式映射编辑器、编号重建、文件夹监视、停靠式面板或严格粘贴限制。

## 参与项目

- [反馈问题](https://github.com/uranus1123/WordStyleManager/issues/new?template=bug_report.md) · [建议功能](https://github.com/uranus1123/WordStyleManager/issues/new?template=feature_request.md) · [贡献指南](CONTRIBUTING.md)
- 第一次参与可以补充异常样式测试、验证不同显示缩放比例，或改进安装说明。请使用虚构内容复现，避免上传业务文件。
- 只想验证样式修复时，在 Windows 上运行 `.\tests\run.ps1` 即可，无需安装 Word，也无需提供模板。

## 本地构建

使用 Windows PowerShell 或 PowerShell 7，在已安装 Office PIA 15 的开发机运行：

```powershell
.\build.ps1
# 可选，使用自备的测试模板压缩包
.\bin\Smoke.exe "模板集合.zip"
```

产物在 bin 目录。安装后，关闭所有 Word 窗口，再向 Smoke.exe 追加 live 参数，使用包含 DOTX 的受信测试压缩包执行 Word 自动化测试。测试只操作临时文档。安装器支持 /quiet 和 /quiet /remove。

## 许可证

Copyright © 2026 uranus1123。项目采用 [GNU General Public License v3.0 only](LICENSE)（SPDX 标识 `GPL-3.0-only`），不提供任何担保。用户自行提供的模板和文档不包含在本仓库中。

