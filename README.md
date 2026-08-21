# 本地 OCR 可复用工具包

本工具包封装三层能力：

1. **OCR 基础功能**：PDF → 240 DPI PNG → RapidOCR → 每页 JSON（文字、坐标、置信度）+ `full_text.txt`。
2. **复杂表格功能**：基础 OCR → OpenCV 表格竖线检测 → 行列映射 → 章节组织 → `structured.json` → 格式化 Excel。
3. **PDF 转 Word**：OCR JSON/结构化结果 → 可编辑 DOCX，支持文本流和复杂表格两种模式。

RapidOCR 官方仓库：https://github.com/RapidAI/RapidOCR

## 环境要求

- Python 3.10+
- PDF 渲染默认可使用自包含的 `pypdfium2`；如果系统已安装 Poppler，也可使用 `pdftoppm`
- Node.js
- Excel 导出使用 Codex 工作区自带的 `@oai/artifact-tool`

安装 Python 依赖：

```powershell
.\setup.ps1
```

`setup.ps1` 会在项目目录创建 `.venv`，安装 `requirements.txt` 中的全部依赖，并验证 `cv2`、RapidOCR、ONNX Runtime、PDFium 和 Word 组件能够正常导入。此后 `run.ps1` 会自动优先使用 `.venv\Scripts\python.exe`。

如果 Python 没有加入 `PATH`，请显式指定：

```powershell
.\setup.ps1 -Python "C:\Python312\python.exe"
```

也可以手动安装到当前 Python，但不建议混用多个环境：

```powershell
python -m pip install -r requirements.txt
```

## 命令与参数速查

本项目包含四个命令入口：

| 命令入口 | 用途 |
|---|---|
| `python ocr_pipeline.py basic ...` | 基础 OCR，输出逐页 JSON 和合并纯文本 |
| `python ocr_pipeline.py table ...` | OCR 并分析表格结构，额外输出 `structured.json` |
| `python build_word.py ...` | 将 OCR 结果转换成可编辑 Word 文件 |
| `node build_excel.mjs ...` | 将 `structured.json` 转换成 Excel 文件 |
| `.\run.ps1 ...` | 一键执行 OCR，并按需生成 Excel、Word 或两者 |
| `.\setup.ps1 ...` | 创建项目虚拟环境并安装、验证 Python 依赖 |

> Python 命令使用双短横线参数，例如 `--ocr-dir`；PowerShell 脚本使用单短横线参数，例如 `-OutputDocx`。

### `ocr_pipeline.py` 参数

基本格式：

```powershell
python ocr_pipeline.py <basic|table> [参数]
```

| 参数 | 是否必填 | 适用命令 | 默认值 | 说明 | 示例 |
|---|---:|---|---|---|---|
| `basic` / `table` | 是 | 全部 | 无 | 子命令。`basic` 只做 OCR；`table` 还会识别表格结构并生成 `structured.json`。 | `table` |
| `--input` | 是 | 全部 | 无 | 输入 PDF 文件路径。当前渲染流程以 PDF 为主要输入。 | `--input "C:\docs\input.pdf"` |
| `--work-dir` | 是 | 全部 | 无 | 中间结果目录。程序会在其中创建 `pages`、`ocr`，并输出 `full_text.txt`；表格模式还会输出 `structured.json`。 | `--work-dir "C:\docs\ocr-output"` |
| `--dpi` | 否 | 全部 | `240` | PDF 渲染分辨率。普通文档可用 220–240，小字密集表格可用 240–300；数值越高越清晰，但处理更慢、占用更多磁盘。 | `--dpi 300` |
| `--pdftoppm` | 否 | 全部 | 自动查找；找不到则使用 PDFium | 显式指定 Poppler 的 `pdftoppm.exe` 路径。未指定且系统没有 Poppler 时，会自动使用 `pypdfium2` 渲染，无需额外配置。 | `--pdftoppm "C:\poppler\bin\pdftoppm.exe"` |
| `--force` | 否 | 全部 | 不启用 | 强制重新 OCR，覆盖复用逻辑。未指定时，已存在的逐页 OCR JSON 会被复用。 | `--force` |
| `--config` | 是 | 仅 `table` | 无 | 表格识别配置 JSON，定义置信度阈值、列标题、忽略文本和章节页码。 | `--config ".\config.example.json"` |

`--work-dir` 目录结构：

| 路径 | 内容 |
|---|---|
| `<work-dir>\pages\page-*.png` | PDF 各页渲染图片 |
| `<work-dir>\ocr\page-*.json` | 每页 OCR 结果，包含文本、坐标和置信度 |
| `<work-dir>\full_text.txt` | 按页合并的纯文本，页间以换页符分隔 |
| `<work-dir>\structured.json` | 表格模式输出的行列和章节结构 |

### `build_word.py` 参数

基本格式：

```powershell
python build_word.py [参数]
```

| 参数 | 是否必填 | 默认值 | 说明 | 示例 |
|---|---:|---|---|---|
| `--mode` | 否 | `text` | Word 输出模式。`text` 生成按页排列的可编辑段落；`table` 生成保留层级和列关系的横向表格。 | `--mode table` |
| `--ocr-dir` | `text` 模式必填 | 无 | 基础 OCR 的逐页 JSON 目录，即 `<work-dir>\ocr`。只在 `--mode text` 时读取。 | `--ocr-dir "C:\docs\ocr-output\ocr"` |
| `--structured` | `table` 模式必填 | 无 | 表格识别生成的 `structured.json` 文件。只在 `--mode table` 时读取。 | `--structured "C:\docs\table-output\structured.json"` |
| `--output` | 是 | 无 | 输出 `.docx` 文件路径；父目录不存在时会自动创建。 | `--output "C:\docs\output.docx"` |
| `--source-name` | 否 | `source.pdf` | 写入 Word 标题区的来源文件名，仅用于显示，不负责读取文件。 | `--source-name "input.pdf"` |
| `--confidence-threshold` | 否 | `0.8` | 待核对阈值，范围通常为 0–1。低于阈值的内容会添加 `【待核对】`并以黄色突出。 | `--confidence-threshold 0.85` |
| `--page-limit` | 否 | 不限制 | 只转换前 N 个 OCR 页面，适合抽样测试或局部转换。正式转换通常省略。 | `--page-limit 5` |

模式与输入对应关系：

| Word 模式 | 必需输入 | 输出特点 |
|---|---|---|
| `--mode text` | `--ocr-dir` | 按 PDF 页序输出段落，保留分页、大致缩进、阅读顺序和低置信度高亮 |
| `--mode table` | `--structured` | 横向页面表格，保留 PDF 页码、功能层级、说明、备注和最低置信度 |

### `build_excel.mjs` 参数

该命令使用两个位置参数，没有 `--参数名`：

```powershell
node build_excel.mjs <structured.json> <output.xlsx>
```

| 参数位置 | 是否必填 | 说明 | 示例 |
|---|---:|---|---|
| 第 1 个参数 | 是 | `ocr_pipeline.py table` 生成的 `structured.json`。 | `"C:\docs\table-output\structured.json"` |
| 第 2 个参数 | 是 | 输出 Excel 文件路径。 | `"C:\docs\output.xlsx"` |

> Excel 导出依赖 `@oai/artifact-tool`；基础 OCR 和 Word 输出不依赖该 Node.js 包。

### `run.ps1` 参数

基本格式：

```powershell
.\run.ps1 [参数]
```

| 参数 | 是否必填 | 默认值 | 说明 | 示例 |
|---|---:|---|---|---|
| `-InputPdf` | 是 | 无 | 输入 PDF 文件路径。 | `-InputPdf "C:\docs\input.pdf"` |
| `-OutputXlsx` | 条件必填 | 不生成 Excel | Excel 输出路径。`-OutputXlsx` 与 `-OutputDocx` 至少指定一个。 | `-OutputXlsx "C:\docs\output.xlsx"` |
| `-OutputDocx` | 条件必填 | 不生成 Word | Word 输出路径。`-OutputXlsx` 与 `-OutputDocx` 至少指定一个。 | `-OutputDocx "C:\docs\output.docx"` |
| `-WordMode` | 否 | `table` | Word 模式，只能是 `text` 或 `table`；仅在指定 `-OutputDocx` 时生效。 | `-WordMode text` |
| `-Config` | 否 | `$PSScriptRoot\config.example.json` | 表格结构配置文件。脚本内部始终执行表格识别，因此即使只输出文本 Word，也需要一个有效配置文件。 | `-Config ".\config.example.json"` |
| `-WorkDir` | 否 | `$PSScriptRoot\work` | 页面图片、OCR JSON、纯文本及结构化 JSON 的工作目录。 | `-WorkDir "C:\docs\ocr-work"` |
| `-Dpi` | 否 | `240` | PDF 渲染分辨率，会传递给 `ocr_pipeline.py --dpi`。 | `-Dpi 300` |
| `-Python` | 否 | 从 `PATH` 查找 `python` | 显式指定 Python 可执行文件。适合多 Python 环境或虚拟环境。 | `-Python "C:\Python312\python.exe"` |
| `-Node` | 否 | 从 `PATH` 查找 `node` | 显式指定 Node.js 可执行文件；只有生成 Excel 时才需要。 | `-Node "C:\Program Files\nodejs\node.exe"` |
| `-Pdftoppm` | 否 | 自动查找；找不到则使用 PDFium | 显式指定 Poppler 的 `pdftoppm.exe`，会转换成 `ocr_pipeline.py --pdftoppm`。通常可以省略。 | `-Pdftoppm "C:\poppler\bin\pdftoppm.exe"` |

常见组合：

| 目标 | 必需参数组合 |
|---|---|
| 只生成 Excel | `-InputPdf` + `-OutputXlsx` |
| 只生成文本 Word | `-InputPdf` + `-OutputDocx` + `-WordMode text` |
| 只生成表格 Word | `-InputPdf` + `-OutputDocx` + `-WordMode table` |
| 同时生成 Excel 和 Word | `-InputPdf` + `-OutputXlsx` + `-OutputDocx`，按需设置 `-WordMode` |

### `setup.ps1` 参数

基本格式：

```powershell
.\setup.ps1 [参数]
```

| 参数 | 是否必填 | 默认值 | 说明 | 示例 |
|---|---:|---|---|---|
| `-Python` | 否 | 自动查找可运行的 `python` / `python3` | 用于创建虚拟环境的基础 Python 解释器。不会采用无法启动的 Microsoft Store 占位程序。 | `-Python "C:\Python312\python.exe"` |
| `-VenvDir` | 否 | `$PSScriptRoot\.venv` | 虚拟环境目录。通常保持默认，使 `run.ps1` 能自动找到它。 | `-VenvDir "D:\venvs\local-ocr"` |

### 依赖错误处理

如果出现：

```text
ModuleNotFoundError: No module named 'cv2'
```

说明运行脚本的 Python 没有安装 OpenCV。`cv2` 是导入模块名，对应的安装包是 `opencv-python-headless`。推荐修复方式：

```powershell
.\setup.ps1
```

安装完成后重新运行原来的 `run.ps1` 命令即可。若必须使用现有 Python，可执行：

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
