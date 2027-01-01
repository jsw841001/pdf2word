# PDF 转 Word

[![License: AGPL-3.0](https://img.shields.io/badge/License-AGPL--3.0-blue.svg)](LICENSE)
[![Release](https://img.shields.io/github/v/release/jsw841001/pdf2word)](https://github.com/jsw841001/pdf2word/releases/latest)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0078D4.svg)](#)

**⬇️ [下载最新版 PDF2Word-v1.2.0.exe](https://github.com/jsw841001/pdf2word/releases/latest)** · 单文件、完全离线、免安装 · 如果好用，欢迎点个 ⭐ Star

一个本地离线运行的 Windows 桌面小工具：把 PDF 转成可编辑的 Word `.docx`。文字版 PDF 保留原排版；扫描/图片型 PDF 会自动 OCR，把识别结果写成 Word 里可直接修改的文字。

- **版本**：v1.2.0
- **平台**：Windows 10 / 11 x64
- **许可**：[AGPL-3.0](LICENSE)

> 预编译的 `PDF2Word-v1.2.0.exe` 可从本仓库的 [Releases](https://github.com/jsw841001/pdf2word/releases) 页面下载；也可以按下方“构建”章节自行打包。运行成品不需要安装 Python、Office 组件或 OCR 引擎。

![界面预览（已添加文件）](docs/screenshots/gui_loaded.png)

## 功能

- **简单**：双击运行，点击“选择文件”或把 PDF / 文件夹拖进窗口；也可以把 PDF 直接拖到程序图标上。
- **批量**：一次可转换多个 PDF，逐项显示页数与状态。
- **保留排版**：文字版页面走 `pdf2docx` + PyMuPDF，保留文字、表格、图片和基本段落布局。
- **扫描件 OCR 可编辑**：扫描页自动用 RapidOCR（PP-OCRv6）+ ONNX Runtime 识别，识别出的文字写入 Word 正文，可直接选中、修改、复制；不再只是一整页图片。
- **高完整度识别（v1.2）**：
  - 扫描页按 220 DPI 渲染，检测输入上限从默认 2000 px 放大到 3200 px，并降低文字/检测框阈值，细小印刷体、脚注和表格小字更容易被检出。
  - 自动识别多栏排版：按纵向栏缝做 XY-cut 排序，先读左栏再读右栏，不再把左右两栏逐行混在一起造成“漏字”假象。
  - **自动去除红色圆章/方章后再 OCR**：公文里压在正文和日期上的红章不再被误识别成乱码，红头标题会保留，被章遮住的日期和最后几行正文能完整识别。
- **混合文档**：电子页保留原版式和表格，扫描页替换为 OCR 文字页，页序不变；同一份 Word 内全部可编辑。
- **不覆盖**：输出目录已有同名 `.docx` 时自动改名为 `文件名 (1).docx`。
- **输出位置可选**：默认输出到每个 PDF 所在文件夹，也可统一输出到指定文件夹。
- **加密 PDF**：点击“开始转换”时弹窗输入打开密码，密码错误会明确提示；加密的扫描页也能 OCR。
- **异常处理**：损坏/非法 PDF 标记为“无法读取”，转换失败项可双击查看原因；OCR 未识别到文字的扫描页保留原图，不会丢页。
- **稳定细节**：先写临时文件，经 ZIP/Word 结构校验后再原子重命名；转换和 OCR 在后台线程运行，界面不卡死，并逐页显示 OCR 进度。
- **完全离线**：OCR 模型（文字检测、方向分类、中英文识别）已打进 EXE，不下载模型、不联网。
- **本地日志**：`%LOCALAPPDATA%\PDF2Word\logs\app.log`（自动轮转，最多 1 MB × 3）。

![转换完成（含 OCR）](docs/screenshots/gui_done.png)

## 使用方法

1. 运行 `PDF2Word-v1.2.0.exe`（或自行构建的 `dist\PDF2Word.exe`）。
2. 点击上方“选择文件”，或把 PDF / 含 PDF 的文件夹拖入窗口。
3. 选择“输出位置”（默认：PDF 所在文件夹）。
4. 点击“开始转换”。扫描页会显示“OCR 1/2”“OCR 2/2”等进度；完成后可点击“打开输出文件夹”。
5. 双击“完成”的条目可直接打开生成的 Word 文件；双击失败条目可查看原因。

快捷键：`Ctrl+O` 添加文件，`Ctrl+Enter` 开始转换，`Delete` 移除选中项。

## 扫描件 / OCR 说明

- **判定规则**：页面可提取文字少于 15 个字符、且页面图片覆盖率不低于 35% 时，按扫描页处理。
- **电子页**：不经过 OCR，直接保留原排版和表格。
- **扫描页**：按 220 DPI 渲染并识别中英文；先去除覆盖在文字上的红色印章，再按栏/区块顺序重建标题、段落后写入 Word。生成的文件里不再包含整页扫描图，文字可直接编辑。
- **多栏/公文**：双栏、三栏内容按栏依次读取；红色标题保留，红色圆章/方章被识别并清理，章下的黑色正文和日期会参与识别。印章本身是图形，不会作为文字或图片保留。
- **识别失败**：某页没有识别到文字或 OCR 出错时，保留该页原图，并在状态列显示“扫描页保留图片”/“部分 OCR”，不会丢内容；只有页码/水印的图片页也不会被替换成空页。
- **准确率**：印刷体中文、英文、数字效果较好；手写体、艺术字、严重倾斜/模糊、复杂表格和公式可能识别不准，建议转换后快速核对。
- **版式变化**：OCR 页按文字段落重排，不保留原扫描件的印章、表格线、分栏等视觉版式；电子页仍保留原版式。

![OCR 输出示例（Word 渲染）](docs/screenshots/ocr_docx_preview.png)

## 命令行模式

同一份 EXE 也保留了批处理入口（正常双击不会出现黑窗口）：

```powershell
.\dist\PDF2Word.exe --convert 'D:\docs\a.pdf' 'D:\docs\b.pdf' --outdir 'D:\out'
.\dist\PDF2Word.exe --convert 'D:\docs\encrypted.pdf' --outdir 'D:\out' --password '******'
```

退出码 `0` 表示全部成功，`1` 表示有文件失败。

## 从源码运行

环境：Windows x64、Python 3.14（64 位，带 Tk）、Git。

```powershell
git clone https://github.com/jsw841001/pdf2word.git pdf2word
cd pdf2word
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app\main.py
```

首次安装会下载 PyMuPDF、RapidOCR、ONNX Runtime 等依赖，约几百 MB。

## 构建

```powershell
.\build.ps1
```

`build.ps1` 会生成图标，用 PyInstaller 打包单文件窗口程序（内含 `pdf2docx`、RapidOCR 模型和 ONNX Runtime），并输出到 `dist\PDF2Word.exe`。打包产物约 147 MB。

## 测试

仓库不提交生成的测试 PDF 和打包 EXE，先运行样例生成脚本：

```powershell
.\.venv\Scripts\python.exe tests\make_samples.py
.\.venv\Scripts\python.exe tests\test_core.py
.\.venv\Scripts\python.exe tests\test_gui.py
.\build.ps1
.\.venv\Scripts\python.exe tests\test_exe.py
```

测试覆盖：中文/英文混排与表格、英文扫描件 OCR、两页中文扫描件 OCR 与逐页进度、混合文档（电子页 + 扫描页）、双栏/密集小字阅读顺序、红色印章覆盖正文与日期的清理、OCR 结果的可编辑性（修改、保存、重新打开）、加密 PDF（密码缺失/错误/正确）、损坏 PDF、同名文件不覆盖、批量界面流程、输出目录自动创建、临时文件清理，以及冻结后 EXE 的离线 OCR 转换。

开发用完整度基准：

```powershell
.\.venv\Scripts\python.exe tests\ocr_bench.py
```

它会生成一张带双栏和密集 7–8 pt 小字的扫描页，验证 OCR 文本顺序与字符召回（v1.2 实测字符召回 100%，62 行全部覆盖）。

`test_exe.py` 会把子进程的 `TEMP/TMP` 指向 `tests\tmp_exe`，并设置无效代理，以确保 OCR 不依赖联网。

## 项目结构

```
pdf2word/
├─ app/
│  ├─ main.py           入口：日志、命令行模式、GUI 启动
│  ├─ gui.py            Tkinter 界面、状态与进度
│  ├─ core.py           校验、命名、OCR 调度、转换、原子落盘
│  ├─ ocr.py            RapidOCR 识别、红章清理、栏序重建、可编辑文字页生成
│  └─ assets/           应用图标
├─ packaging/           PyInstaller 运行时钩子与版本信息
├─ tools/make_icon.py   生成 ICO/PNG 图标
├─ tests/               样例生成、核心/界面/EXE 回归测试、OCR 基准
├─ docs/screenshots/    界面与 OCR 输出截图
├─ build.ps1            一键打包脚本
├─ requirements.txt     直接依赖
├─ LICENSE              AGPL-3.0
└─ CHANGELOG.md         版本记录
```

## 许可

Copyright (C) 2026 jsw841001 and contributors.

本项目以 **GNU Affero General Public License v3.0** 开源，详见 [LICENSE](LICENSE)。

核心转换库 PyMuPDF 采用 AGPL-3.0 / 商业双许可，因此本项目整体按 AGPL-3.0 发布；如果你需要闭源分发，需要自行评估并替换/取得相应组件的商业许可。

第三方组件：`pdf2docx`（MIT）、`PyMuPDF`（AGPL-3.0 / commercial）、`python-docx`（MIT）、`opencv-python-headless`（Apache-2.0）、`numpy`（BSD-3-Clause）、`lxml`（BSD-3-Clause）、`fonttools`（MIT）、`rapidocr`（Apache-2.0）、`onnxruntime`（MIT）、`tkinterdnd2`（MIT）、`PyInstaller`（GPL-2.0-or-later with bootloader exception）、`Pillow`（MIT-CMU）。OCR 使用 RapidOCR 自带的 PP-OCRv6 系列 ONNX 模型；各组件的许可协议以其自身发布信息为准。

## English

PDF2Word is a local, offline Windows desktop utility that converts PDF files into editable Word `.docx` documents. Text-based pages keep their original layout, while scanned/image-only pages are OCRed with RapidOCR (PP-OCRv6) and written as real editable text. It handles batch conversion, encrypted PDFs, mixed digital/scanned documents, multi-column reading order, and removes red stamps before OCR so dates and text beneath them are not lost. The single-file EXE bundles all OCR models and requires no network connection. Licensed under AGPL-3.0.
