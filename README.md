# 本地 OCR 可复用工具包

本工具包封装三层能力：

1. **OCR 基础功能**：PDF → 240 DPI PNG → RapidOCR → 每页 JSON（文字、坐标、置信度）+ `full_text.txt`。
2. **复杂表格功能**：基础 OCR → OpenCV 表格竖线检测 → 行列映射 → 章节组织 → `structured.json` → 格式化 Excel。
3. **PDF 转 Word**：OCR JSON/结构化结果 → 可编辑 DOCX，支持文本流和复杂表格两种模式。

RapidOCR 官方仓库：https://github.com/RapidAI/RapidOCR

## 环境要求

- Python 3.10+
- Poppler（需要 `pdftoppm`）
- Node.js
- Excel 导出使用 Codex 工作区自带的 `@oai/artifact-tool`

安装 Python 依赖：

```powershell
python -m pip install -r requirements.txt
```

## 基础 OCR

```powershell
python ocr_pipeline.py basic `
  --input "C:\docs\input.pdf" `
  --work-dir "C:\docs\ocr-output" `
  --dpi 240
```

输出：

- `pages/page-*.png`
- `ocr/page-*.json`
- `full_text.txt`

## 表格识别和 Excel

先复制并修改 `config.example.json`，设置章节页码、列名、置信度阈值和忽略文本，然后运行：

```powershell
.\run.ps1 `
  -InputPdf "C:\docs\input.pdf" `
  -OutputXlsx "C:\docs\output.xlsx" `
  -Config ".\config.example.json"
```

也可以只生成结构化 JSON：

```powershell
python ocr_pipeline.py table `
  --input "C:\docs\input.pdf" `
  --work-dir "C:\docs\table-output" `
  --config ".\config.example.json"
```

## PDF 转 Word（OCR 可编辑文件）

文本模式：按 PDF 页序输出可编辑段落，保留页分隔、阅读顺序和低置信度高亮。

```powershell
python build_word.py --mode text `
  --ocr-dir "C:\docs\ocr-output\ocr" `
  --output "C:\docs\识别结果.docx" `
  --source-name "input.pdf"
```

表格模式：读取 `structured.json`，以横向 Word 表格保留功能层级、说明、备注和置信度。

```powershell
python build_word.py --mode table `
  --structured "C:\docs\table-output\structured.json" `
  --output "C:\docs\表格识别结果.docx" `
  --source-name "input.pdf"
```

一键同时生成 Excel 和 Word：

```powershell
.\run.ps1 `
  -InputPdf "C:\docs\input.pdf" `
  -OutputXlsx "C:\docs\output.xlsx" `
  -OutputDocx "C:\docs\output.docx" `
  -WordMode table
```

`WordMode text` 适合普通文档；`WordMode table` 适合有明确表格线和多级功能栏的扫描件。

只生成 Word 时可以省略 `-OutputXlsx`：

```powershell
.\run.ps1 `
  -InputPdf "C:\docs\input.pdf" `
  -OutputDocx "C:\docs\output.docx" `
  -WordMode text
```

## 配置说明

- `dpi`：推荐 220–300；小字密集表格推荐 240 或 300。
- `confidence_threshold`：低于该值的文字添加 `【待核对】`。
- `columns`：Excel 中的五个内容列标题。
- `ignore_text`：需要排除的水印、重复表头等。
- `sections`：按内容连续性定义工作表及页码范围。

## 适用范围与限制

- 适合中文扫描件、具有清晰竖线的多列表格。
- 同一 PDF 可设置多个连续章节，而非每页一个工作表。
- 列宽变化可自动检测，但无边框表格、严重倾斜、手写内容需要增加专用版面模型或人工配置。
- 关键金额、编号、英文缩写仍应复核低置信度结果。
- OCR、JSON 和 Word 阶段可在普通 Python 环境使用；Excel 阶段依赖 Codex 工作区运行时。
