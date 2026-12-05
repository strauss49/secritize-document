# 本地文档脱敏

程序在本机运行，不连接云服务，不在运行时下载模型或其他文件。处理输入目录内的 PDF、DOCX 和 XLSX，保留原文件。输出名为 `redacted_0001` 等，编号对应支持的输入文件按名称排序的顺序。PDF 输出为 PDF；Word 输出为可编辑的 DOCX；Excel 输出为可编辑的 XLSX。程序不会覆盖同名输出文件。

## 安装

安装 Python 3.12 后，在程序目录运行：

```powershell
python -m pip install -r requirements.txt
```

处理 Word 不需要 LibreOffice。扫描 PDF 可选本地 OCR：另外运行 `python -m pip install -r requirements-ocr.txt`。RapidOCR 依赖包自带模型；程序运行时只读取本机模型。缺少 OCR 依赖、模型或 Windows Arial 字体时，含扫描内容的 PDF 会提示复核。

## 使用

把文件放进程序旁的 `input` 文件夹（不存在时首次运行自动创建），在命令提示符（CMD）或 PowerShell 中进入程序目录。默认输出到旁边的 `output` 文件夹：

```text
python run_redact.py -- "name" "account number"
python run_redact.py -- "account name"
python run_redact.py -- "account holder name"
python run_redact.py --input "D:\documents" --output "D:\redacted" -- "name" "account number"
```

`name` 同时选择账户名称和账户持有人名称；`account name` 和 `account holder name` 可分别选择；`account number` 选择账号。不提供字段时选择全部三类。输入、输出目录必须分开且不得互相包含；程序不递归子目录。

PDF 将敏感内容永久遮黑并重建为图像 PDF，账号超过六位时仅保留前三位及后三位，六位及以下全遮黑；输出不包含原 PDF 的文字层、附件或元数据。Word 和 Excel 将原文字替换为 `xxx`，可编辑的账号保留前三位和后三位并以 `xxx` 替换中间内容，例如 `001xxx890`；六位及以下为 `xxx`。Excel 会重建工作簿，仅写入处理后的值，不复制原文件元数据、工作表名和格式。Excel 固定宽度数字格式可保留前导零；已经丢失的前导零无法恢复，16 位及以上数值型账号会被拒绝，请将原始账号保存为文本后重试。

## 指定具体内容

对没有标签的名称、地址等，可直接给出具体值。普通值和未特别标记的数字都会完整替换；若账号要保留首尾三位，用可重复的 `--account-value` 指定：

```text
python run_redact.py -- "示例公司(香港)" "示例地址"
python run_redact.py --account-value "001-234567-890" -- "示例公司(香港)" "示例地址"
python run_redact.py --literal -- "name"
```

当 `--` 后全部是已知字段名（例如 `name` 和 `account number`）时，程序使用字段模式；要遮盖的实际内容恰好是字段名时，请加 `--literal`。具体值匹配限于同一行或单元格，尽可能识别全角、半角和空格差异；账号可识别常见分隔符。若完全没有匹配，文件会被拒绝；若只有部分指定值匹配，程序会显示缺失数量。数字边界不明确时也会拒绝输出。指定值可能出现在命令行历史中，请保护本机账户及历史记录。

## 复核与限制

**逐页逐表检查输出后再对外发送。** 标签、布局、拼写、缩写和 OCR 错误均可能导致漏识别，其他未指定的敏感信息不会自动保证被遮盖。含图片的 PDF 会结合原生文字和本地 OCR，旋转的含图片页面会被拒绝；OCR 输出尤其需要人工检查。

Word 保留常规段落、格式、页眉页脚和普通表格；为避免隐藏残留，文档属性和自定义 XML 等会被移除。修订、隐藏文字、字段、批注、公式对象、图片、外部链接、嵌入对象、合并或嵌套表格及其他复杂内容会被拒绝。Excel 含公式、合并单元格、隐藏行列或工作表、图表、图片及其他复杂对象时会被拒绝。暂存文件使用系统临时目录，正常结束时清理；进程强制中断后请检查残留的 `redact-*` 临时文件夹。输出目录请设在受信任的位置。

没有可处理文件、文件处理失败或需要复核时退出码为 1；参数或目录错误为 2。

## 开源许可证

本项目采用 [GNU Affero General Public License v3.0](LICENSE)。PDF 处理依赖 [PyMuPDF](https://pymupdf.io/licensing)，其开源版本采用 AGPLv3。
