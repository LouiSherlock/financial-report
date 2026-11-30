# 项目指引

## 开发与验证

- Python 3.12+；依赖由 `uv.lock` 锁定。安装依赖：`uv sync`。
- 从仓库根目录运行 `uv run python main.py`；入口脚本负责加入 `src` 到导入路径。
- 测试：`uv run pytest`；单测目录为 `tests/`，`pyproject.toml` 已配置 `pythonpath = ["src"]`。
- PyInstaller 打包说明见 `docs/打包.md`，当前方案是 Windows `onedir`。

## 结构与数据

- 桌面界面和主要交互在 `src/financial_report/ui/main_window.py`；QSS 主题目前也定义在该文件的 `STYLE` 常量中。
- PDF 引擎通过 `src/financial_report/core/engines/registry.py` 注册；预览和导出使用统一的 `ExtractedTable`。
- PDF 提取运行于全局 `QThreadPool`；关闭窗口会等待任务结束，新增引擎须使用上下文管理器关闭 PDF 资源。Camelot 经 `playa` 映射 PDF，提取结束需释放映射，否则 Windows 无法改名或删除项目文件。
- UI 默认 Camelot Lattice；pdfplumber 固定使用 `lines`，两种有边框策略当前不可在界面修改。
- SQLite 操作集中在 `ProjectRepository`；项目、PDF 元数据和提取表格按 `project_id` 隔离。PDF 原件和 Excel 导出仍是项目目录中的文件。
- 用户选择的存储位置下创建或使用 `PDFDataStudio` 子目录，最终根目录由 `QSettings` 保存；创建项目前校验目录存在且可写，未配置时从新建项目入口跳转到设置。
- 移入回收站优先重命名项目目录；Windows 拒绝访问时改用 SQLite 软删除，项目文件保留原位置，回收站永久删除时再处理。清空回收站逐项删除，失败的项目保留在回收站，目录已丢失的条目直接清除记录。
- 项目名称只允许中文、字母、数字、空格、下划线和连字符；同名项目允许存在。
- 当前不迁移旧 JSON 项目；不要擅自增加旧数据兼容或迁移逻辑。

## UI 文案规则

- 界面只保留完成操作所需的文案：功能名称、字段标签、状态、错误和必要的确认提示。
- 不添加多余的品牌口号、背景介绍、重复说明或操作引导，例如“PDF DATA STUDIO”这类装饰性标题。
- 空状态和提示保持简短；能通过控件表达的操作，不再用文字重复解释。
- 自定义弹窗的主操作使用 primary 样式并靠右；取消、关闭等次要操作靠左。

## Qt 布局

- 使用 PySide6 的布局管理器、`QSizePolicy` 和伸缩因子适配窗口；QSS 只负责视觉样式，不承担自适应布局。
- 不要在控件初始化时把临时的 `viewport().width()` 固定进 `setFixedWidth()` 或 `setSizeHint()`；尺寸应由布局决定，必要时在布局完成或窗口缩放后同步。
- 固定尺寸只用于有明确原因的控件；检查窗口缩小时是否裁切或产生意外滚动条。表格数据本身需要横向滚动时除外。
