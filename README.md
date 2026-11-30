# PDF Data Studio

本地离线运行的 PDF 表格提取 MVP。当前支持：

- 新建多个项目；项目分别保存导入的 PDF、提取结果与 Excel 导出文件。
- 首次新建项目需先在“设置”中选择可写的存储位置；程序在其中创建或使用 `PDFDataStudio` 目录。
- 批量导入 PDF，项目内按文件内容检测重复项。
- 手动选择 pdfplumber 或 Camelot，固定按有边框表格提取：pdfplumber 使用 lines，Camelot 使用 Lattice。
- 在后台并发提取表格，显示页面进度和单文件错误。
- 预览 PDF 表格，并将每个表格导出为独立工作表，附带数据来源索引。

## 启动

```powershell
uv run python main.py
```

根目录下的 `financial_report.sqlite3` 保存项目、PDF 元数据和提取表格；`projects` 下每个项目独立保存 PDF 原件与 Excel 导出文件。

## 测试

```powershell
uv run pytest
```
