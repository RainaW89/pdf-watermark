# 一键转PDF加水印

把一个或多个常见文件转成 PDF，并在每一页斜铺上用途水印。水印会均匀覆盖整页，适合在文件外发前添加“仅供某用途使用”等提示。

## 功能

- 一键选择文件，自动转 PDF 并加水印
- 支持拖放多个文件到程序图标
- 水印为宋体 24 号、45 度斜排、按 6 行 × 3 列铺满整页，透明度约 45%
- Word / 表格 / 演示优先调用 Microsoft Office，未安装时尝试 WPS
- 图片和 PDF 由 Python 直接处理，不依赖 Office
- 原始文件不会被改动，只生成新的 PDF

## 支持格式

- Word：`.doc .docx .docm .rtf .txt .htm .html`
- 表格：`.xls .xlsx .xlsm .xlsb .csv .tsv`
- 演示：`.ppt .pptx .pptm`
- 图片：`.jpg .jpeg .png .bmp .gif .tif .tiff .webp`
- PDF：`.pdf`

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `launcher.cs` | Windows 双击 / 拖放入口，负责选文件、输入水印文字并调用处理脚本 |
| `word2pdf-watermark.ps1` | 调用 Office / WPS 将文档转 PDF，并调度水印处理 |
| `pdf_watermark.py` | 给图片和 PDF 绘制斜铺水印 |
| `使用说明.txt` | 面向最终用户的简明使用说明 |

## 环境要求

- Windows
- 已安装 Microsoft Office 或 WPS（用于 Word / Excel / PowerPoint 文件）
- Python 3，并安装以下依赖（用于图片和 PDF）：

```text
Pillow
reportlab
pypdf
```

`word2pdf-watermark.ps1` 会按以下顺序查找 Python：先找脚本所在目录附近的 `mineru\.venv`，再找 `python.exe`、`py.exe`。如果你的环境不同，可修改 `Get-PythonExe` 函数中的路径。

## 使用方法

1. 用 C# 编译器把 `launcher.cs` 编译成“一键转PDF加水印.exe”（项目原名称）。
2. 保证 `word2pdf-watermark.ps1` 和 `pdf_watermark.py` 与生成的 exe 在同一目录。
3. 双击 exe 选择文件，或直接把文件拖到 exe 图标上。
4. 输入水印文字后，PDF 会生成在原文件旁边。

也可以不编译 exe，直接运行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\word2pdf-watermark.ps1 -Watermark "仅供内部使用" "C:\path\to\file.docx"
```

仅给图片或 PDF 加水印时，也可以直接调用：

```powershell
python .\pdf_watermark.py --watermark "仅供内部使用" "C:\path\to\file.pdf"
```

## 许可证

[MIT](LICENSE)
