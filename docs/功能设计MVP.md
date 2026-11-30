根据你的需求，我建议把它设计成一个 **批量 PDF 表格提取与数据处理工作台**，而不是简单的 PDF 转 Excel 工具。

核心工作流程：

**批量导入 PDF**

多个文件、多个页面

**PDF 表格识别**

识别表格、提取单元格、记录来源

**数据标准化与清洗**

字段映射、类型转换、空值处理、去重

**多文件合并与计算**

数据合并、分组统计、公式计算

**Excel 导出**

原始数据、清洗数据、统计结果、异常记录

我的技术选型是：

- 桌面 UI：PySide6
- PDF 提取：pdfplumber
- 复杂表格补充识别：Camelot
- 数据处理：pandas
- Excel：openpyxl
- 数据持久化：SQLite
- 后台任务：QThreadPool
- 打包：PyInstaller
- 项目管理：uv

整个项目不需要 Web 服务，也不需要数据库服务器，可以完全离线运行。

# **一、技术架构设计**

## **1. 技术栈及职责**

| 模块     | 技术          | 主要职责          |
| ------ | ----------- | ------------- |
| UI     | PySide6     | 窗口、表格、文件管理    |
| PDF 读取 | pdfplumber  | 文字、表格、页面解析    |
| 表格识别   | Camelot     | 复杂表格识别补充      |
| 数据处理   | pandas      | 清洗、转换、合并、计算   |
| 数据校验   | pandera（可选） | 字段类型和数据规则验证   |
| Excel  | openpyxl    | 工作簿、样式、公式     |
| 本地数据库  | SQLite      | 项目、任务、规则、历史记录 |
| 后台任务   | QThreadPool | 多文件异步处理       |
| 日志     | logging     | 错误追踪、运行日志     |
| 打包     | PyInstaller | Windows EXE   |

这里有两个重要设计：

**第一，PDF 解析和数据处理必须分离。**

PDF 解析只负责提取原始内容，不应该在解析过程中直接修改数据。否则后续更换提取算法会影响整个系统。

**第二，所有数据处理步骤都应该可追溯。**

例如某一条 Excel 数据，需要能够反查它来自哪个 PDF、第几页、第几个表格。

## **2. 系统分层架构**

\#chatgpt-mermaid-\_r_1a7\_{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:16px;fill:rgb(237, 237, 237);}@keyframes edge-animation-frame{from{stroke-dashoffset:0;}}@keyframes dash{to{stroke-dashoffset:0;}}#chatgpt-mermaid-\_r_1a7\_ .edge-animation-slow{stroke-dasharray:9,5!important;stroke-dashoffset:900;animation:dash 50s linear infinite;stroke-linecap:round;}#chatgpt-mermaid-\_r_1a7\_ .edge-animation-fast{stroke-dasharray:9,5!important;stroke-dashoffset:900;animation:dash 20s linear infinite;stroke-linecap:round;}#chatgpt-mermaid-\_r_1a7\_ .error-icon{fill:rgb(48, 48, 48);}#chatgpt-mermaid-\_r_1a7\_ .error-text{fill:rgb(237, 237, 237);stroke:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .edge-thickness-normal{stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .edge-thickness-thick{stroke-width:3.5px;}#chatgpt-mermaid-\_r_1a7\_ .edge-pattern-solid{stroke-dasharray:0;}#chatgpt-mermaid-\_r_1a7\_ .edge-thickness-invisible{stroke-width:0;fill:none;}#chatgpt-mermaid-\_r_1a7\_ .edge-pattern-dashed{stroke-dasharray:3;}#chatgpt-mermaid-\_r_1a7\_ .edge-pattern-dotted{stroke-dasharray:2;}#chatgpt-mermaid-\_r_1a7\_ .marker{fill:rgb(175, 175, 175);stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1a7\_ .marker.cross{stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1a7\_ svg{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:16px;}#chatgpt-mermaid-\_r_1a7\_ p{margin:0;}#chatgpt-mermaid-\_r_1a7\_ .label{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .cluster-label text{fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .cluster-label span{color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .cluster-label span p{background-color:transparent;}#chatgpt-mermaid-\_r_1a7\_ .label text,#chatgpt-mermaid-\_r_1a7\_ span{fill:rgb(237, 237, 237);color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .node rect,#chatgpt-mermaid-\_r_1a7\_ .node circle,#chatgpt-mermaid-\_r_1a7\_ .node ellipse,#chatgpt-mermaid-\_r_1a7\_ .node polygon,#chatgpt-mermaid-\_r_1a7\_ .node path{fill:rgb(9, 23, 44);stroke:rgb(31, 78, 148);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .rough-node .label text,#chatgpt-mermaid-\_r_1a7\_ .node .label text,#chatgpt-mermaid-\_r_1a7\_ .image-shape .label,#chatgpt-mermaid-\_r_1a7\_ .icon-shape .label{text-anchor:middle;}#chatgpt-mermaid-\_r_1a7\_ .node .katex path{fill:#000;stroke:#000;stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .rough-node .label,#chatgpt-mermaid-\_r_1a7\_ .node .label,#chatgpt-mermaid-\_r_1a7\_ .image-shape .label,#chatgpt-mermaid-\_r_1a7\_ .icon-shape .label{text-align:center;}#chatgpt-mermaid-\_r_1a7\_ .node.clickable{cursor:pointer;}#chatgpt-mermaid-\_r_1a7\_ .root .anchor path{fill:rgb(175, 175, 175)!important;stroke-width:0;stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1a7\_ .arrowheadPath{fill:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1a7\_ .edgePath .path{stroke:rgb(175, 175, 175);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .flowchart-link{stroke:rgb(175, 175, 175);fill:none;}#chatgpt-mermaid-\_r_1a7\_ .edgeLabel{background-color:rgb(0, 0, 0);text-align:center;}#chatgpt-mermaid-\_r_1a7\_ .edgeLabel p{background-color:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1a7\_ .edgeLabel rect{opacity:0.5;background-color:rgb(0, 0, 0);fill:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1a7\_ .labelBkg{background-color:rgba(0, 0, 0, 0.5);}#chatgpt-mermaid-\_r_1a7\_ .cluster rect{fill:rgb(48, 48, 48);stroke:rgba(255, 255, 255, 0.15);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .cluster text{fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ .cluster span{color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ div.mermaidTooltip{position:absolute;text-align:center;max-width:200px;padding:2px;font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:12px;background:rgb(48, 48, 48);border:1px solid rgba(255, 255, 255, 0.15);border-radius:2px;pointer-events:none;z-index:100;}#chatgpt-mermaid-\_r_1a7\_ .flowchartTitleText{text-anchor:middle;font-size:18px;fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1a7\_ rect.text{fill:none;stroke-width:0;}#chatgpt-mermaid-\_r_1a7\_ .icon-shape,#chatgpt-mermaid-\_r_1a7\_ .image-shape{background-color:rgb(0, 0, 0);text-align:center;}#chatgpt-mermaid-\_r_1a7\_ .icon-shape p,#chatgpt-mermaid-\_r_1a7\_ .image-shape p{background-color:rgb(0, 0, 0);padding:2px;}#chatgpt-mermaid-\_r_1a7\_ .icon-shape .label rect,#chatgpt-mermaid-\_r_1a7\_ .image-shape .label rect{opacity:0.5;background-color:rgb(0, 0, 0);fill:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1a7\_ .label-icon{display:inline-block;height:1em;overflow:visible;vertical-align:-0.125em;}#chatgpt-mermaid-\_r_1a7\_ .node .label-icon path{fill:currentColor;stroke:revert;stroke-width:revert;}#chatgpt-mermaid-\_r_1a7\_ .node .neo-node{stroke:rgb(31, 78, 148);}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node rect,#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].cluster rect,#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node polygon{stroke:url(#chatgpt-mermaid-\_r_1a7\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].swimlane.cluster rect{filter:none;}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node path{stroke:url(#chatgpt-mermaid-\_r_1a7\_-gradient);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node .outer-path{filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node .neo-line path{stroke:rgb(31, 78, 148);filter:none;}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node circle{stroke:url(#chatgpt-mermaid-\_r_1a7\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].node circle .state-start{fill:#000000;}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].icon-shape .icon{fill:url(#chatgpt-mermaid-\_r_1a7\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1a7\_ [data-look="neo"].icon-shape .icon-neo path{stroke:url(#chatgpt-mermaid-\_r_1a7\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1a7\_ .node text{font-size:14px;font-weight:600;letter-spacing:normal;fill:rgb(153, 206, 255);}#chatgpt-mermaid-\_r_1a7\_ .edgeLabels text{font-size:13px;font-weight:600;letter-spacing:-0.08px;fill:rgb(153, 206, 255);}#chatgpt-mermaid-\_r_1a7\_ .node tspan[font-weight="normal"],#chatgpt-mermaid-\_r_1a7\_ .edgeLabels tspan[font-weight="normal"]{font-weight:600;}#chatgpt-mermaid-\_r_1a7\_ .edgeLabel .label rect{opacity:1;rx:13px;ry:13px;fill:rgb(0, 14, 26);stroke:rgb(26, 62, 95);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .node rect,#chatgpt-mermaid-\_r_1a7\_ .node circle,#chatgpt-mermaid-\_r_1a7\_ .node ellipse,#chatgpt-mermaid-\_r_1a7\_ .node polygon,#chatgpt-mermaid-\_r_1a7\_ .node path{fill:rgb(0, 40, 77);stroke:rgba(255, 255, 255, 0.1);stroke-width:1px;}#chatgpt-mermaid-\_r_1a7\_ .node rect{rx:16px;ry:16px;}#chatgpt-mermaid-\_r_1a7\_ .mermaid-decision .label-container{fill:rgb(0, 14, 26);stroke:rgb(26, 62, 95);stroke-dasharray:2,2;}#chatgpt-mermaid-\_r_1a7\_ .edgePaths .flowchart-link{stroke:rgb(175, 175, 175);stroke-width:1px;stroke-linecap:round;stroke-linejoin:round;}#chatgpt-mermaid-\_r_1a7\_ .marker{fill:rgb(175, 175, 175);stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1a7\_ :root{--mermaid-font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";}PySide6 UI LayerApplication LayerPDF Extraction ServiceData Cleaning ServiceMerge & CalculationServiceExcel Export ServiceRepository LayerSQLitePDF / Excel Files

# **二、UI 设计**

我建议采用类似现代化数据分析软件的布局，而不是传统的 Qt 默认控件风格。

视觉方向：

- 墨黑 / 深灰色主题
- 左侧导航栏
- 顶部项目状态栏
- 中间主工作区
- 底部任务执行状态
- 表格采用类似 Excel 的密集数据展示
- 支持浅色、深色主题

## **1. 整体页面结构**

[Claude Skill for Maquina Components | Maquina](https://images.openai.com/static-rsc-4/nCvhnojbXjpF9nMH10Wuia_TvLWlYCdTKfZYItJnDeTybF8sUu5Z-7op9kWvlkcH68IWHTBdkeZTrMc9O9KNaaS2Y4h86HfUoSX1jxaYJbmlZ-vH6X9_XytQ_mbO9lkdiDEQuayZlgqU5rcZHD0rD4Rueztbs-XVemZdbalIOPQ?purpose=inline)

[maquina.app](https://maquina.app/blog/2026/01/claude-skill-for-maquina-components/?utm_source=chatgpt.com)

建议设置 5 个主要导航页面：

**工作台**

查看最近项目、处理统计、最近任务。

**PDF 文件**

批量导入、文件列表、页面数量、解析状态。

**数据处理**

字段映射、清洗规则、表格合并、计算规则。

**数据分析**

分组、汇总、统计、异常数据分析。

**导出中心**

Excel 模板、Sheet 配置、导出历史。

## **2. PDF 批量导入页面**

[Document Queue | Docspire](https://images.openai.com/static-rsc-4/j4-HLW0XnH3cE4z6B4DxIRyRbSumFaRWRzL42boVr3_49qc-Xyx98ldX2p6Xw1fbB88oEedbIEEsxVHn8m73rJvhHBh1z-GJOH0-K8644TXp1Lg6Mw0AxyRMDoqr_pAw9eYkMDxwoh0ueY4B9NPyFp_p1FREdkLywmJvtpgHhBA?purpose=inline)

[documentation.docspire.ai](https://documentation.docspire.ai/technical-documentation/document-queue?utm_source=chatgpt.com)

页面布局：

| 文件名         | 页数 | 表格数 | 状态  |
| ----------- | -- | --- | --- |
| 2026-01.pdf | 15 | 8   | 已识别 |
| 2026-02.pdf | 20 | 12  | 已识别 |
| 2026-03.pdf | 10 | -   | 待处理 |

功能：

- 拖拽批量导入
- 选择文件夹
- 删除文件
- 重复文件检测（SHA-256）
- 选择解析页面范围
- 批量开始 / 暂停 / 取消
- 显示每个文件的解析进度
- 显示失败原因

建议支持 PDF 文件指纹检测，避免重复导入同一份文件。

## **3. 数据提取预览页面**

[Procurement Process Assessment: Automate PDF Data Extraction](https://images.openai.com/static-rsc-4/PT4VBfo2iKGD34kEJ2iXt_DOJsZZaF19_YrSLXPagkKtBE7BH4AB2VHNPfBqcvn4q-NqXlrhSo7Ta7rHsHbDGxtP-R7Pgk7zAowY7oSiQ6XeZMH7xJ94kysnv0BTHlcveEqD2HBhTZj27aLrbmJdfUzaB4wqJSN8Op_KuMHcYns?purpose=inline)

[quadratichq.com](https://www.quadratichq.com/use-cases/procurement-process-assessment-extract-invoice-data-from-pdfs?utm_source=chatgpt.com)

这是整个应用最重要的页面。

建议采用左右分栏：

- 左侧：文件列表、PDF 页面、表格列表。
- 右侧：提取出来的表格数据。

用户可以：

- 查看每个 PDF 提取出来的表格。
- 切换不同 PDF。
- 切换页面和表格。
- 修改错误的单元格。
- 删除无效行列。
- 手动指定表头。
- 确认哪些表格需要参与合并。

一定要保留原始提取结果。用户修改的应该是工作副本，而不是原始数据。

## **4. 数据处理页面**

[【Alteryx Inspire 2026 キーノートまとめ】Agent Studio・MCP Server・One Designerで進化するAlteryx ONE ──「信頼できるAI」を実現する戦略 #Alteryx - Qiita](https://images.openai.com/static-rsc-4/wkC_ruV_AE1y02YabzLYDbE7GKRGdpWn5kmypxxcD9iwwc8iKgjKymYpFnAyaC48aiEnpY0rDgVG-Pr7nXzPgZCp_kKvI6AYjAHdOOhyGtqcSEwaN8Pb78wd3VOP0MY7ft9Onp_2zhnnNoGRnm-f5s3lXcVUovYP4lFF0NxDyDw?purpose=inline)

[qiita.com](https://qiita.com/y_kanemoto/items/ea1ebeac958ed92539bf?utm_source=chatgpt.com)

推荐设计为步骤式处理工作台：

| 步骤   | 功能              |
| ---- | --------------- |
| 字段映射 | 不同 PDF 的列名统一    |
| 类型转换 | 文本转数字、日期、金额     |
| 空值处理 | 删除、填充、默认值       |
| 数据清洗 | 去空格、统一格式、清理特殊字符 |
| 数据去重 | 根据指定字段去重        |
| 数据合并 | 多个 PDF 表格纵向合并   |
| 计算规则 | 新增计算字段、金额计算     |
| 数据校验 | 检查必填项、格式、异常值    |

特别建议使用可视化规则配置，而不是让用户写 Python 代码。

例如：

**字段映射规则**

原始字段

统一字段

商品名称

product_name

产品名称

product_name

数量

quantity

采购数量

quantity

金额

amount

多个 PDF 的不同列名最终统一成同一个字段。

## **5. Excel 导出页面**

[mpesa2csv - Convert M-PESA PDFs to CSV/Excel | Free Desktop App](https://images.openai.com/static-rsc-4/N8823iDLFKg7wwhk3rE-B7EcQAm8WQQxBcitc0tyk47NsIrPQItO7hoXAOy1H4emvML3oYW-THS4wg5UYhzwJqd3GKs7DJeRV4QITTD7Qr4x1hsVAKKUe-cV4R7GSuEDuSSMgINZ2cV2MAMMRCQzqdWXHO-3TPnBWtktjvsqd-Q?purpose=inline)

[mpesa2csv.com](https://mpesa2csv.com/?utm_source=chatgpt.com)

建议提供以下导出选项：

| Sheet | 内容              |
| ----- | --------------- |
| 原始数据  | 所有 PDF 提取的原始数据  |
| 清洗数据  | 字段统一、清洗后的数据     |
| 汇总统计  | 分组统计和计算结果       |
| 异常数据  | 未通过校验的数据        |
| 数据来源  | PDF 文件名、页码、表格编号 |

另外支持：

- Excel 表头样式
- 自动列宽
- 冻结首行
- 筛选器
- 数字和日期格式
- 导出路径选择
- Excel 模板导出

# **三、核心数据处理设计**

这部分决定工具最终是否真正好用。

## **1. 数据流转设计**

不要直接把 PDF 提取结果转换成最终 Excel。

建议维护三份数据：

**Raw Data（原始数据）**

保留 PDF 原始表格结构，不修改、不覆盖。

**Clean Data（清洗数据）**

字段统一、类型转换、空值处理、数据去重。

**Result Data（结果数据）**

合并、计算、统计、最终导出。

## **2. PDF 表格提取**

对于你的普通文本 PDF，我建议先使用 pdfplumber。

示例：

```
import pdfplumberdef extract_pdf_tables(file_path):    results = []    with pdfplumber.open(file_path) as pdf:        for page_number, page in enumerate(pdf.pages, 1):            tables = page.extract_tables()            for table_index, table in enumerate(tables, 1):                if not table:                    continue                results.append({                    "file": file_path,                    "page": page_number,                    "table_index": table_index,                    "data": table,                })    return results
```

注意，`extract_tables()` 返回的是二维数组，不一定能正确识别表头。

因此需要增加一个表头识别步骤：

1. 判断第一行是否为表头。
2. 检查列数是否一致。
3. 识别重复表头。
4. 识别跨页表格。
5. 检查空行和合并单元格。
6. 保存表格来源信息。

## **3. 字段标准化**

不同 PDF 可能使用不同字段名称。

例如：

```
FIELD_MAPPING = {    "商品名称": "product_name",    "产品名称": "product_name",    "货物名称": "product_name",    "数量": "quantity",    "采购数量": "quantity",    "金额": "amount",    "总金额": "amount",}
```

转换：

```
def normalize_columns(df):    df.columns = [        FIELD_MAPPING.get(str(col).strip(), str(col).strip())        for col in df.columns    ]    return df
```

实际应用中，建议支持用户自定义映射规则，并检测字段映射冲突。

## **4. 数据清洗**

推荐将每种清洗操作独立封装。

```
import pandas as pddef clean_dataframe(df):    # 清除空白    df = df.map(        lambda x: x.strip() if isinstance(x, str) else x    )    # 删除全空行    df = df.dropna(how="all")    # 删除重复行    df = df.drop_duplicates()    # 数字转换    if "amount" in df.columns:        df["amount"] = pd.to_numeric(            df["amount"],            errors="coerce"        )    return df
```

建议后续增加：

- 日期格式统一。
- 金额中的货币符号清理。
- 千位分隔符清理。
- 中文数字转换（按需要）。
- 特殊字符处理。
- 必填字段校验。
- 异常数据单独输出。

## **5. 多 PDF 数据合并**

使用 pandas 的 `concat`：

```
import pandas as pddef merge_tables(dataframes):    return pd.concat(        dataframes,        ignore_index=True,        sort=False    )
```

注意：合并前一定要统一列名和数据类型。

还应该支持两种合并模式：

- 纵向合并：多个相同结构表格追加到一起。
- 横向合并：按照编号、订单号等关联字段进行合并。

## **6. 数据计算**

例如计算总价：

```
def calculate_data(df):    df["total"] = (        df["quantity"] * df["unit_price"]    )    return df
```

统计：

```
def summarize_data(df):    return (        df.groupby("product_name")        .agg(            total_quantity=("quantity", "sum"),            total_amount=("amount", "sum")        )        .reset_index()    )
```

建议把计算规则做成独立配置，用户可以设置：

- 新增计算列。
- 加减乘除。
- 分组汇总。
- 平均值、最大值、最小值。
- 条件筛选。
- 排序。

不要使用 `eval()` 执行用户输入的公式，应该建立安全的公式解析器，只允许白名单运算符和字段。

## **7. 数据来源追踪**

这是我非常建议你从第一版就实现的功能。

每条数据都保留：

```
SOURCE_COLUMNS = [    "_source_file",    "_source_page",    "_source_table",    "_source_row",]
```

例如：

| product_name | quantity | amount | 来源          |
| ------------ | -------- | ------ | ----------- |
| 商品 A         | 10       | 1200   | 01.pdf / P2 |
| 商品 B         | 20       | 2400   | 02.pdf / P3 |

这样出现错误时，可以快速回到原始 PDF 定位问题。

# **四、完整项目目录**

建议采用模块化架构，后续增加 OCR、AI 识别、更多数据处理规则时，不需要大规模重构。

```
pdf-data-studio/
│
├── pyproject.toml
├── uv.lock
├── main.py
├── app.spec
│
├── src/
│   └── pdf_studio/
│       │
│       ├── app.py
│       ├── config.py
│       │
│       ├── ui/
│       │   ├── main_window.py
│       │   ├── navigation.py
│       │   ├── pages/
│       │   │   ├── dashboard.py
│       │   │   ├── files_page.py
│       │   │   ├── extraction_page.py
│       │   │   ├── cleaning_page.py
│       │   │   ├── analysis_page.py
│       │   │   └── export_page.py
│       │   │
│       │   ├── widgets/
│       │   │   ├── file_list.py
│       │   │   ├── data_grid.py
│       │   │   ├── progress_panel.py
│       │   │   └── rule_editor.py
│       │   │
│       │   └── styles/
│       │       ├── dark.qss
│       │       └── light.qss
│       │
│       ├── core/
│       │   ├── pdf/
│       │   │   ├── extractor.py
│       │   │   ├── table_detector.py
│       │   │   └── header_detector.py
│       │   │
│       │   ├── processing/
│       │   │   ├── normalizer.py
│       │   │   ├── cleaner.py
│       │   │   ├── merger.py
│       │   │   ├── calculator.py
│       │   │   └── validator.py
│       │   │
│       │   └── export/
│       │       └── excel_exporter.py
│       │
│       ├── models/
│       │   ├── document.py
│       │   ├── extracted_table.py
│       │   ├── processing_rule.py
│       │   └── project.py
│       │
│       ├── workers/
│       │   ├── base_worker.py
│       │   ├── pdf_worker.py
│       │   └── export_worker.py
│       │
│       ├── repositories/
│       │   ├── project_repository.py
│       │   └── history_repository.py
│       │
│       └── utils/
│           ├── file_utils.py
│           ├── hash_utils.py
│           └── logger.py
│
├── assets/
│   ├── icons/
│   └── images/
│
├── tests/
│   ├── test_pdf_extractor.py
│   ├── test_cleaner.py
│   ├── test_merger.py
│   └── test_excel_exporter.py
│
└── output/
```

# **五、后台任务与性能设计**

PDF 批量处理时，不能直接在 UI 主线程执行解析。

建议使用 PySide6 的线程池。

\#chatgpt-mermaid-\_r_1e2\_{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:16px;fill:rgb(237, 237, 237);}@keyframes edge-animation-frame{from{stroke-dashoffset:0;}}@keyframes dash{to{stroke-dashoffset:0;}}#chatgpt-mermaid-\_r_1e2\_ .edge-animation-slow{stroke-dasharray:9,5!important;stroke-dashoffset:900;animation:dash 50s linear infinite;stroke-linecap:round;}#chatgpt-mermaid-\_r_1e2\_ .edge-animation-fast{stroke-dasharray:9,5!important;stroke-dashoffset:900;animation:dash 20s linear infinite;stroke-linecap:round;}#chatgpt-mermaid-\_r_1e2\_ .error-icon{fill:rgb(48, 48, 48);}#chatgpt-mermaid-\_r_1e2\_ .error-text{fill:rgb(237, 237, 237);stroke:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .edge-thickness-normal{stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .edge-thickness-thick{stroke-width:3.5px;}#chatgpt-mermaid-\_r_1e2\_ .edge-pattern-solid{stroke-dasharray:0;}#chatgpt-mermaid-\_r_1e2\_ .edge-thickness-invisible{stroke-width:0;fill:none;}#chatgpt-mermaid-\_r_1e2\_ .edge-pattern-dashed{stroke-dasharray:3;}#chatgpt-mermaid-\_r_1e2\_ .edge-pattern-dotted{stroke-dasharray:2;}#chatgpt-mermaid-\_r_1e2\_ .marker{fill:rgb(175, 175, 175);stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1e2\_ .marker.cross{stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1e2\_ svg{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:16px;}#chatgpt-mermaid-\_r_1e2\_ p{margin:0;}#chatgpt-mermaid-\_r_1e2\_ .label{font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .cluster-label text{fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .cluster-label span{color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .cluster-label span p{background-color:transparent;}#chatgpt-mermaid-\_r_1e2\_ .label text,#chatgpt-mermaid-\_r_1e2\_ span{fill:rgb(237, 237, 237);color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .node rect,#chatgpt-mermaid-\_r_1e2\_ .node circle,#chatgpt-mermaid-\_r_1e2\_ .node ellipse,#chatgpt-mermaid-\_r_1e2\_ .node polygon,#chatgpt-mermaid-\_r_1e2\_ .node path{fill:rgb(9, 23, 44);stroke:rgb(31, 78, 148);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .rough-node .label text,#chatgpt-mermaid-\_r_1e2\_ .node .label text,#chatgpt-mermaid-\_r_1e2\_ .image-shape .label,#chatgpt-mermaid-\_r_1e2\_ .icon-shape .label{text-anchor:middle;}#chatgpt-mermaid-\_r_1e2\_ .node .katex path{fill:#000;stroke:#000;stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .rough-node .label,#chatgpt-mermaid-\_r_1e2\_ .node .label,#chatgpt-mermaid-\_r_1e2\_ .image-shape .label,#chatgpt-mermaid-\_r_1e2\_ .icon-shape .label{text-align:center;}#chatgpt-mermaid-\_r_1e2\_ .node.clickable{cursor:pointer;}#chatgpt-mermaid-\_r_1e2\_ .root .anchor path{fill:rgb(175, 175, 175)!important;stroke-width:0;stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1e2\_ .arrowheadPath{fill:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1e2\_ .edgePath .path{stroke:rgb(175, 175, 175);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .flowchart-link{stroke:rgb(175, 175, 175);fill:none;}#chatgpt-mermaid-\_r_1e2\_ .edgeLabel{background-color:rgb(0, 0, 0);text-align:center;}#chatgpt-mermaid-\_r_1e2\_ .edgeLabel p{background-color:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1e2\_ .edgeLabel rect{opacity:0.5;background-color:rgb(0, 0, 0);fill:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1e2\_ .labelBkg{background-color:rgba(0, 0, 0, 0.5);}#chatgpt-mermaid-\_r_1e2\_ .cluster rect{fill:rgb(48, 48, 48);stroke:rgba(255, 255, 255, 0.15);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .cluster text{fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ .cluster span{color:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ div.mermaidTooltip{position:absolute;text-align:center;max-width:200px;padding:2px;font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";font-size:12px;background:rgb(48, 48, 48);border:1px solid rgba(255, 255, 255, 0.15);border-radius:2px;pointer-events:none;z-index:100;}#chatgpt-mermaid-\_r_1e2\_ .flowchartTitleText{text-anchor:middle;font-size:18px;fill:rgb(237, 237, 237);}#chatgpt-mermaid-\_r_1e2\_ rect.text{fill:none;stroke-width:0;}#chatgpt-mermaid-\_r_1e2\_ .icon-shape,#chatgpt-mermaid-\_r_1e2\_ .image-shape{background-color:rgb(0, 0, 0);text-align:center;}#chatgpt-mermaid-\_r_1e2\_ .icon-shape p,#chatgpt-mermaid-\_r_1e2\_ .image-shape p{background-color:rgb(0, 0, 0);padding:2px;}#chatgpt-mermaid-\_r_1e2\_ .icon-shape .label rect,#chatgpt-mermaid-\_r_1e2\_ .image-shape .label rect{opacity:0.5;background-color:rgb(0, 0, 0);fill:rgb(0, 0, 0);}#chatgpt-mermaid-\_r_1e2\_ .label-icon{display:inline-block;height:1em;overflow:visible;vertical-align:-0.125em;}#chatgpt-mermaid-\_r_1e2\_ .node .label-icon path{fill:currentColor;stroke:revert;stroke-width:revert;}#chatgpt-mermaid-\_r_1e2\_ .node .neo-node{stroke:rgb(31, 78, 148);}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node rect,#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].cluster rect,#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node polygon{stroke:url(#chatgpt-mermaid-\_r_1e2\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].swimlane.cluster rect{filter:none;}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node path{stroke:url(#chatgpt-mermaid-\_r_1e2\_-gradient);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node .outer-path{filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node .neo-line path{stroke:rgb(31, 78, 148);filter:none;}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node circle{stroke:url(#chatgpt-mermaid-\_r_1e2\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].node circle .state-start{fill:#000000;}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].icon-shape .icon{fill:url(#chatgpt-mermaid-\_r_1e2\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1e2\_ [data-look="neo"].icon-shape .icon-neo path{stroke:url(#chatgpt-mermaid-\_r_1e2\_-gradient);filter:drop-shadow( 1px 2px 2px rgba(185,185,185,1));}#chatgpt-mermaid-\_r_1e2\_ .node text{font-size:14px;font-weight:600;letter-spacing:normal;fill:rgb(153, 206, 255);}#chatgpt-mermaid-\_r_1e2\_ .edgeLabels text{font-size:13px;font-weight:600;letter-spacing:-0.08px;fill:rgb(153, 206, 255);}#chatgpt-mermaid-\_r_1e2\_ .node tspan[font-weight="normal"],#chatgpt-mermaid-\_r_1e2\_ .edgeLabels tspan[font-weight="normal"]{font-weight:600;}#chatgpt-mermaid-\_r_1e2\_ .edgeLabel .label rect{opacity:1;rx:13px;ry:13px;fill:rgb(0, 14, 26);stroke:rgb(26, 62, 95);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .node rect,#chatgpt-mermaid-\_r_1e2\_ .node circle,#chatgpt-mermaid-\_r_1e2\_ .node ellipse,#chatgpt-mermaid-\_r_1e2\_ .node polygon,#chatgpt-mermaid-\_r_1e2\_ .node path{fill:rgb(0, 40, 77);stroke:rgba(255, 255, 255, 0.1);stroke-width:1px;}#chatgpt-mermaid-\_r_1e2\_ .node rect{rx:16px;ry:16px;}#chatgpt-mermaid-\_r_1e2\_ .mermaid-decision .label-container{fill:rgb(0, 14, 26);stroke:rgb(26, 62, 95);stroke-dasharray:2,2;}#chatgpt-mermaid-\_r_1e2\_ .edgePaths .flowchart-link{stroke:rgb(175, 175, 175);stroke-width:1px;stroke-linecap:round;stroke-linejoin:round;}#chatgpt-mermaid-\_r_1e2\_ .marker{fill:rgb(175, 175, 175);stroke:rgb(175, 175, 175);}#chatgpt-mermaid-\_r_1e2\_ :root{--mermaid-font-family:-apple-system-body,ui-sans-serif,-apple-system,system-ui,"Segoe UI",Helvetica,"Apple Color Emoji",Arial,sans-serif,"Segoe UI Emoji","Segoe UI Symbol";}用户选择 100 个 PDF创建任务队列QThreadPoolWorker 1Worker 2Worker 3PDF 解析结果汇总更新 UI 进度

建议：

| 配置    | 建议           |
| ----- | ------------ |
| 默认并发数 | 2～4          |
| 大文件处理 | 1～2 个并发      |
| UI 更新 | Qt Signal    |
| 取消任务  | 使用取消标志       |
| 异常处理  | 单文件失败不影响其他文件 |
| 任务进度  | 文件级 + 页面级    |

不要简单地把整个任务队列交给无限并发线程。

PDF 解析和 pandas 处理都可能消耗大量内存，建议限制并发数量，并且按文件逐个释放中间对象。

# **六、SQLite 数据持久化**

虽然不需要服务器，但我仍然推荐 SQLite。

原因是批量 PDF 处理可能持续较长时间，用户可能关闭软件、重新打开项目。

建议保存：

| 数据表              | 内容       |
| ---------------- | -------- |
| projects         | 项目信息     |
| documents        | PDF 文件信息 |
| extracted_tables | 提取表格记录   |
| processing_rules | 清洗规则     |
| processing_tasks | 处理任务     |
| export_history   | 导出历史     |

特别注意：不要把所有 DataFrame 直接序列化进 SQLite。

推荐：

- SQLite 保存元数据、规则和任务状态。
- 原始表格数据使用 Parquet 或 JSON 文件保存。
- 大型中间数据可以使用 Parquet。
- 最终用户导出 Excel。

这样数据库不会因为大量表格数据而变得臃肿。

# **七、uv 项目初始化**

建议 Python 3.12，兼容性和第三方库支持相对成熟。

```
uv init pdf-data-studio
cd pdf-data-studio

uv python pin 3.12

uv add pyside6
uv add pdfplumber
uv add pandas
uv add openpyxl
uv add pyarrow

uv add --dev pyinstaller pytest ruff
```

这里先不安装 Camelot 和 PaddleOCR。

原因是第一版处理的是文本型 PDF，先用 pdfplumber 建立稳定的解析流程。遇到实际文件解析效果不理想，再针对性增加 Camelot。

# **八、EXE 打包方案**

推荐先采用目录模式（Onedir），不要急着使用单文件模式。

原因：

- PySide6 本身依赖较多。
- pandas、numpy、pyarrow 都会增加体积。
- 单文件启动时需要解压。
- 目录模式更方便定位 DLL 和插件问题。

打包：

```
uv add --dev pyinstaller

uv run pyinstaller \
  --noconfirm \
  --clean \
  --windowed \
  --onedir \
  --name PDFDataStudio \
  main.py
```

最终：

```
dist/
└── PDFDataStudio/
    ├── PDFDataStudio.exe
    └── _internal/
```

确认所有功能正常后，再考虑 `--onefile`。

另外，Qt 的平台插件、pandas 的动态依赖、PyArrow 的运行时文件都需要在目标 Windows 环境中实际测试。

# **九、开发实施计划**

我建议分成四个阶段，不要一开始就把所有功能做完。

1. **第一阶段：MVP 核心功能**

   优先开发
   - PySide6 主界面
   - 批量选择 PDF
   - pdfplumber 提取表格
   - 表格预览
   - Excel 导出
   - 基础进度与错误提示

   目标：完成 PDF → Excel 的完整闭环。
2. **第二阶段：数据处理引擎**
   - 字段映射
   - 数据清洗
   - 多文件合并
   - 数据去重
   - 公式计算
   - 分组统计

   目标：让提取的数据可以自动处理。
3. **第三阶段：专业化功能**
   - SQLite 项目管理
   - 处理规则保存
   - 原始数据追踪
   - 异常数据管理
   - Excel 模板
   - 批量任务恢复

   目标：成为可重复使用的数据处理工具。
4. **第四阶段：增强能力**
   - Camelot 补充识别
   - 跨页表格识别
   - OCR 扫描件支持
   - 可视化规则编辑器
   - 处理性能优化

   目标：提升复杂 PDF 的适用范围。

# **十、我最终推荐的方案**

# **PDF Data Studio**

批量 PDF 表格提取与数据处理工具

[Bank Statement Converter — PDF to Excel, CSV, QBO & Xero | FlowParse AI](https://images.openai.com/static-rsc-4/3kjL-U1dOXLTtjHCgiiE-NOYI3h9ihcLDh3LCMbsxo-UJCI5X0UnVPUMcCac3ROXWqR81H9hduPPg57UpEK9O_3NsHnJLwfMDBz82XMbObM3wtmgaAUVkPQg0ESGfB0MsaPnrDC8Ei1IT63idtMkZk7-Hs7p0x62LO6p3OKEV4k?purpose=inline)

[flowparse.io](https://flowparse.io/?utm_source=chatgpt.com)

| 项目    | 选型               |
| ----- | ---------------- |
| 开发语言  | Python 3.12      |
| UI    | PySide6          |
| UI 样式 | QSS 自定义主题        |
| PDF   | pdfplumber       |
| 数据处理  | pandas           |
| Excel | openpyxl         |
| 本地存储  | SQLite + Parquet |
| 并发    | QThreadPool      |
| 包管理   | uv               |
| 打包    | PyInstaller      |

适合先做 MVP

完全本地运行，无需服务器、无需联网、不需要 API Key。

**还有一个非常值得提前确定的业务问题：不同 PDF 的表格结构是否相同？**

例如：

- A：所有 PDF 都是同一种报表，只是日期、数据不同。
- B：PDF 来源不同，表头名称不同，但数据字段基本相同。
- C：PDF 来源不同，表格结构、列数、字段都可能不同，需要自动识别和映射。

这会直接决定数据处理引擎应该采用固定字段映射，还是可配置的 Schema + 规则引擎。我的建议是从架构上支持 B、C，但第一版优先把 A、B 做稳定。