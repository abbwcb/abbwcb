# 📄 文档格式转换工具

一个简洁现代的 Windows 桌面文档转换工具，支持 Word ↔ PDF 互转。

## ✨ 功能特性

| 功能 | 说明 | 环境要求 |
|------|------|----------|
| Word → PDF | 将 .docx/.doc 转为 PDF | 需安装 Microsoft Word |
| PDF → Word | 将 PDF 转为 .docx | 无特殊要求 |
| 单文件转换 | 选择单个文件进行转换 | - |
| 批量转换 | 选择文件夹，自动识别可转换文件 | - |
| 自定义输出目录 | 可选择输出位置或输出到源文件目录 | - |
| 转换进度 | 实时显示转换进度和详细日志 | - |

## 🖥️ 界面预览

```
┌──────────────────────────────────────────────┐
│  📄 文档格式转换工具                           │
│  支持 Word ↔ PDF 互转，简单高效                │
├──────────────────────────────────────────────┤
│  转换类型: [Word → PDF ▼]                     │
│  将 Word 文档转换为 PDF 文件                   │
│                                              │
│  ○ 单文件转换   ○ 批量转换（选择文件夹）        │
│  [选择文件...]  路径: report.docx              │
│                                              │
│  输出目录: [选择目录...]  Desktop/             │
│  ☐ 输出到与源文件相同的目录                     │
│                                              │
│       [ 🚀 开始转换 ]                         │
│                                              │
│  📋 转换状态                                  │
│  ████████████░░░░  75%  正在转换...            │
│  [14:30:01] ℹ️ 开始转换: report.docx          │
│  [14:30:03] ✅ 转换完成: report.pdf            │
└──────────────────────────────────────────────┘
```

## 🚀 快速开始

### 1. 安装 Python 环境

确保已安装 Python 3.8 或更高版本：

```bash
python --version
```

如果未安装，请从 [Python 官网](https://www.python.org/downloads/) 下载安装，
安装时勾选 **"Add Python to PATH"**。

### 2. 安装依赖

在项目目录下打开终端（VSCode 中按 `` Ctrl+` ``），执行：

```bash
pip install -r requirements.txt
```

### 3. 运行程序

```bash
python main.py
```

## 📁 项目结构

```
格式转换/
├── main.py                  # 程序入口
├── requirements.txt         # 依赖清单
├── README.md                # 本文件
├── ui/                      # UI 界面层
│   ├── __init__.py
│   ├── app.py               # 主窗口框架
│   ├── convert_panel.py     # 转换操作面板
│   └── status_panel.py      # 状态/日志面板
├── converters/              # 转换逻辑层
│   ├── __init__.py
│   ├── base.py              # 转换器抽象基类
│   ├── word_to_pdf.py       # Word→PDF 转换器
│   └── pdf_to_word.py       # PDF→Word 转换器
└── utils/                   # 工具层
    ├── __init__.py
    └── file_utils.py        # 文件路径/校验工具
```

## 🔧 技术方案

| 组件 | 技术 | 说明 |
|------|------|------|
| GUI 框架 | tkinter + ttkbootstrap | Python 原生 GUI + 现代化暗色主题 |
| Word→PDF | docx2pdf | 调用 MS Word COM 自动化，转换质量最高 |
| PDF→Word | pdf2docx | 纯 Python 实现，解析 PDF 结构重建 Word |

## ⚠️ 环境限制说明

### Word → PDF 功能

- **必须安装 Microsoft Word**（Office 2016 及以上推荐）
- 仅支持 Windows 和 macOS
- 转换时会启动 Word 应用（后台运行），请勿手动关闭
- 如果 Word 弹出"保存"对话框，需要先手动关闭再重试
- 如果没有安装 Word，请使用其他工具（如 LibreOffice）作为替代

### PDF → Word 功能

- 纯 Python 实现，无需安装额外软件
- **扫描版 PDF**（纯图片，无文字层）无法正确提取文字
- 加密的 PDF 需要先解密
- 复杂排版可能存在格式偏差

## 🛠️ 扩展开发

### 添加新的转换器

1. 在 `converters/` 下创建新的转换器文件，如 `excel_to_pdf.py`
2. 继承 `BaseConverter` 基类，实现 `convert_single` 方法
3. 在 `converters/__init__.py` 的 `CONVERTER_REGISTRY` 中注册
4. 在 `utils/file_utils.py` 的 `SUPPORTED_FORMATS` 中添加格式定义

示例：

```python
# converters/excel_to_pdf.py
from converters.base import BaseConverter

class ExcelToPdfConverter(BaseConverter):
    def __init__(self):
        super().__init__()
        self.name = "Excel → PDF"
        self.input_ext = [".xlsx", ".xls"]
        self.output_ext = ".pdf"

    def convert_single(self, input_path, output_path, on_progress=None, on_log=None):
        # 实现转换逻辑
        pass
```

## 📝 常见问题

**Q: 运行时报错 "No module named 'ttkbootstrap'"**
A: 执行 `pip install ttkbootstrap` 安装依赖。

**Q: Word→PDF 转换失败，提示无法调用 Word**
A: 请确认已安装 Microsoft Word，并且 Word 可以正常打开。

**Q: PDF→Word 转换后格式错乱**
A: 这是正常现象，PDF 和 Word 的排版引擎不同，复杂格式可能无法完美转换。

**Q: 批量转换时部分文件失败**
A: 查看日志区域的错误信息，常见原因包括：文件损坏、文件被占用、加密 PDF 等。
