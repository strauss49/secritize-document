# 本地文档脱敏 / Local Document Redaction

[中文](#中文) | [English](#english)

## 中文

这个命令行工具在本地批量处理 PDF、Word（`.docx`）和 Excel（`.xlsx`）文档。文档处理不连接云服务，运行时不会下载模型。程序保留原文件，并将处理结果写入单独的输出目录。

PDF 中的匹配内容会被涂黑。Word 和 Excel 中的匹配内容会被替换为 `xxx`，输出文件仍可编辑。PDF 输出为图片型 PDF，不包含原文件的文字层、附件或元数据。

### 安装

在 Windows 上安装 Python 3.12，然后在项目目录运行：

```powershell
python -m pip install -r requirements.txt
```

处理 Word 无需安装 LibreOffice。扫描 PDF 或含图片的 PDF 可使用本地 OCR。安装可选依赖：

```powershell
python -m pip install -r requirements-ocr.txt
```

RapidOCR 包含所需模型，安装依赖时需要获取软件包。处理文档时读取本机模型。若缺少 OCR 依赖、模型或 Windows Arial 字体，含扫描内容的 PDF 会提示复核。

### 使用

将文件放入项目目录下的 `input` 文件夹。文件夹不存在时，程序首次运行会创建它。打开 CMD 或 PowerShell，进入项目目录，运行：

```powershell
python run_redact.py -- "name" "account number"
```

`name` 匹配账户名称和账户持有人名称。也可单独指定 `account name` 或 `account holder name`。`account number` 匹配账号。直接运行 `python run_redact.py` 会选择全部三类字段。

默认输出到 `output`，也可以指定目录：

```powershell
python run_redact.py --input "D:\documents" --output "D:\redacted" -- "name" "account number"
```

输入与输出目录必须分开，且不能互相包含。程序只处理输入目录中的文件，不递归子目录。结果按受支持输入文件的名称排序，命名为 `redacted_0001` 等。程序不会覆盖同名输出文件。

### 指定具体内容

对于已知的名称、地址等，可以直接输入要处理的原文。以下值是虚构示例：

```powershell
python run_redact.py -- "示例公司" "示例地址"
python run_redact.py --account-value "001-234567-890" -- "示例公司" "示例地址"
python run_redact.py --literal -- "name"
```

`--` 后的普通值会全部遮盖或替换，包括数字。使用 `--account-value` 指定的账号超过六位时保留前后三位，例如 Word 和 Excel 中的 `001xxx890`。六位及以下的账号全部遮盖或替换。`--account-value` 可以重复使用。

当 `--` 后的所有参数都是已知字段名时，程序进入字段模式。需要处理的原文恰好是字段名时，使用 `--literal` 强制按原文匹配。原文匹配限于同一行或单元格，尽可能识别全角、半角和空格差异，账号还可识别常见分隔符。完全没有匹配时文件会被拒绝，部分值未匹配时程序会显示缺失数量。数字边界不明确时文件也会被拒绝。输入的值可能出现在命令行历史中，请保护本机账户及历史记录。

### 复核与限制

**逐页逐表检查输出后再对外发送。** 标签、布局、拼写、缩写和 OCR 错误均可能导致漏识别，其他未指定的敏感信息可能保留。含图片的 PDF 会结合原生文字和本地 OCR，旋转的含图片页面会被拒绝。OCR 输出尤其需要人工检查。

Word 会保留常规段落、格式、页眉页脚和普通表格，并移除文档属性和自定义 XML 等内容。包含修订、隐藏文字、字段、批注、公式对象、图片、外部链接、嵌入对象、合并或嵌套表格等复杂内容的文件会被拒绝。Excel 会重建工作簿，只写入处理后的值，不复制原文件的元数据、工作表名和格式。含公式、合并单元格、隐藏行列或工作表、图表、图片等复杂内容的 Excel 文件会被拒绝。

Excel 固定宽度数字格式可以保留前导零，已经丢失的前导零无法恢复。16 位及以上的数值型账号会被拒绝，请将原始账号保存为文本后重试。暂存文件使用系统临时目录，正常结束时清理。进程被强制中断后，请检查残留的 `redact-*` 临时文件夹。输出目录请设在受信任的位置。

没有可处理文件、文件处理失败或需要复核时退出码为 1；参数或目录错误时退出码为 2。

### 开源许可证

本项目采用 [GNU Affero General Public License v3.0](LICENSE)。PDF 处理依赖 [PyMuPDF](https://pymupdf.io/licensing)，其开源版本采用 AGPLv3。

## English

This command-line tool processes PDF, Word (`.docx`), and Excel (`.xlsx`) files locally in batches. Document processing does not connect to cloud services or download models at runtime. The program keeps the original files and writes results to a separate output directory.

Matches are blacked out in PDFs and replaced with `xxx` in Word and Excel files. The Word and Excel outputs remain editable. PDF outputs are image-based and do not contain the source PDF's text layer, attachments, or metadata.

### Installation

Install Python 3.12 on Windows, then run the following command in the project directory:

```powershell
python -m pip install -r requirements.txt
```

Word processing does not require LibreOffice. Local OCR is available for scanned PDFs and PDFs containing images. Install the optional dependencies:

```powershell
python -m pip install -r requirements-ocr.txt
```

The RapidOCR package includes the required models. Installing dependencies requires obtaining the packages. Document processing reads the models locally. A PDF containing scanned content is flagged for review if the OCR dependencies, models, or Windows Arial font are missing.

### Usage

Put files in the `input` folder next to the program. If the folder does not exist, the program creates it on the first run. Open CMD or PowerShell, change to the project directory, and run:

```powershell
python run_redact.py -- "name" "account number"
```

`name` selects both account names and account holder names. You can also select `account name` or `account holder name` individually. `account number` selects account numbers. Running `python run_redact.py` without fields selects all three types.

Results go to `output` by default. You can specify other directories:

```powershell
python run_redact.py --input "D:\documents" --output "D:\redacted" -- "name" "account number"
```

Input and output directories must be separate and must not contain one another. The program processes files directly in the input directory and does not recurse into subdirectories. Supported input files are sorted by name, and outputs are named `redacted_0001` and so on. Existing output files are not overwritten.

### Specifying values

For known names, addresses, and other content, pass the text directly. These values are fictional examples:

```powershell
python run_redact.py -- "Example Company" "Example Address"
python run_redact.py --account-value "001-234567-890" -- "Example Company" "Example Address"
python run_redact.py --literal -- "name"
```

Ordinary values after `--` are fully blacked out or replaced, including numbers. An account supplied with `--account-value` retains its first and last three digits when it has more than six digits, such as `001xxx890` in Word and Excel. Accounts with six digits or fewer are fully blacked out or replaced. You can repeat `--account-value`.

When all arguments after `--` are known field names, the program uses field mode. Use `--literal` to match a value that is itself a field name. Literal matches are limited to the same line or cell and attempt to account for full-width, half-width, and whitespace differences. Account matching also handles common separators. A file with no matches is withheld. When only some values match, the program reports the number missing. Files with ambiguous numeric boundaries are also withheld. Values may appear in command-line history, so protect the local account and its history.

### Review and limitations

**Review every page and sheet before sending an output externally.** Labels, layout, spelling, abbreviations, and OCR errors can cause missed matches. Other sensitive information that was not specified may remain. For PDFs with images, the program combines native text with local OCR and withholds rotated pages containing images. OCR output particularly needs manual review.

Word output retains ordinary paragraphs, formatting, headers, footers, and simple tables. Document properties and custom XML are removed. Files containing complex content such as revisions, hidden text, fields, comments, equation objects, images, external links, embedded objects, or merged or nested tables are withheld. Excel workbooks are rebuilt from processed values without the source metadata, sheet names, or formatting. Workbooks containing formulas, merged cells, hidden rows, columns or sheets, charts, images, or other complex content are withheld.

Fixed-width Excel number formats can preserve leading zeros, but zeros already lost cannot be recovered. Numeric account values with 16 or more digits are withheld. Save the original account as text and retry. Temporary files are stored in the system temporary directory and removed on normal completion. If the process is forcibly stopped, check for remaining `redact-*` temporary folders. Use a trusted output directory.

The exit code is 1 when there are no supported files, processing fails, or a file needs review. It is 2 for an argument or directory error.

### License

This project is licensed under the [GNU Affero General Public License v3.0](LICENSE). PDF processing depends on [PyMuPDF](https://pymupdf.io/licensing), whose open-source version uses AGPLv3.
