# 📄 批量 Word 转 PDF 工具

[![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)]()

一个简单易用的批量 Word → PDF 转换工具，支持 **Microsoft Word** 和 **LibreOffice** 双引擎。

---

## ✨ 特性

| 特性 | 说明 |
|------|------|
| 🔄 **双引擎** | Microsoft Word（COM，转换质量最高）+ LibreOffice（跨平台免费） |
| ⚡ **并行转换** | 多线程并发，大幅提升批量转换速度 |
| 📊 **进度条** | 实时显示转换进度，清晰直观 |
| 🗂️ **子目录递归** | 一键处理所有子文件夹中的 Word 文件 |
| 📁 **自定义输出** | PDF 可输出到任意指定目录 |
| 💻 **CLI + 交互** | 支持命令行参数（自动化）和交互式问答两种方式 |
| 📝 **日志记录** | 自动保存详细转换日志，方便排查问题 |
| 🔁 **失败重试** | 转换失败自动重试，提高成功率 |
| 👀 **预览模式** | Dry-run 模式，先预览再执行 |
| 🌍 **跨平台** | Windows / macOS / Linux 均可使用 |

---

## 📋 支持的格式

| 引擎 | 输入格式 |
|------|----------|
| Microsoft Word | `.doc` `.docx` `.rtf` `.odt` |
| LibreOffice | `.doc` `.docx` `.rtf` `.odt` `.wps` |

---

## 🔧 环境要求

### 操作系统
- **Windows** — 推荐（Microsoft Word 引擎仅支持 Windows）
- **macOS / Linux** — 需安装 LibreOffice

### Python
- Python **3.8** 及以上版本

### 转换引擎（至少安装一个）

| 引擎 | 获取方式 |
|------|----------|
| **Microsoft Word** | 安装 Microsoft Office（推荐 Office 2016+） |
| **LibreOffice** | [免费下载](https://www.libreoffice.org/download/) |

---

## 📦 安装

```bash
# 1. 克隆仓库
git clone https://github.com/napfox/word-to-pdf-batch.git
cd word-to-pdf-batch

# 2. 安装依赖（可选，不装也能跑）
pip install -r requirements.txt
```

> **提示**：`requirements.txt` 中的依赖都是可选的。不安装也能正常使用，只是没有进度条。

---

## 🚀 使用方式

### 方式一：交互式模式（推荐新手）

直接运行，按提示回答即可：

```bash
python word_to_pdf.py
```

程序会引导你：
1. 自动检测可用引擎
2. 选择转换引擎
3. 输入目标文件夹/文件
4. 配置输出选项
5. 预览并确认后执行

### 方式二：命令行模式（推荐进阶用户）

```bash
# 转换当前目录下所有 Word 文件
python word_to_pdf.py -i .

# 转换 docs 文件夹，包含所有子目录
python word_to_pdf.py -i ./docs -r

# 输出到指定目录
python word_to_pdf.py -i ./docs -o ./pdf_output

# 转换单个文件
python word_to_pdf.py -i report.docx

# 使用 LibreOffice 引擎
python word_to_pdf.py -i ./docs --engine libreoffice

# 8 线程并行转换（大幅提速）
python word_to_pdf.py -i ./docs -w 8

# 覆盖已存在的 PDF + 失败自动重试 3 次
python word_to_pdf.py -i ./docs --overwrite --retry 3

# 预览模式（只看不转）
python word_to_pdf.py -i ./docs -r --dry-run

# 静默模式 + 指定日志文件
python word_to_pdf.py -i ./docs -q --log my_log.txt
```

---

## 📖 完整参数说明

```
usage: word_to_pdf.py [-h] [-i INPUT] [-o OUTPUT] [-r] [--overwrite]
                      [--engine {word,libreoffice}] [-w WORKERS]
                      [--retry RETRY] [--no-progress] [--dry-run]
                      [--log LOG] [-v] [-q]

选项:
  -i, --input PATH     输入路径（文件或目录），不指定则进入交互模式
  -o, --output PATH    输出目录，默认与源文件同目录
  -r, --recursive      递归处理子目录
  --overwrite          覆盖已存在的 PDF 文件
  --engine ENGINE      转换引擎: word 或 libreoffice（默认自动检测）
  -w, --workers N      并行线程数，仅 Word 引擎有效（默认 4，范围 1-8）
  --retry N            失败重试次数（默认 1）
  --no-progress        不显示进度条
  --dry-run            仅列出待转换文件，不实际执行
  --log PATH           指定日志文件路径
  -v, --version        显示版本号
  -q, --quiet          静默模式
  -h, --help           显示帮助信息
```

---

## 🔍 使用示例

### 场景 1：一键转换项目文档

```bash
# 把 project-docs 文件夹及其子目录中所有 Word 转成 PDF
python word_to_pdf.py -i ./project-docs -r -o ./project-pdfs -w 8 --overwrite
```

### 场景 2：转换单个大文件

```bash
# 转换报告，失败重试 5 次
python word_to_pdf.py -i "年终总结报告.docx" --retry 5
```

### 场景 3：先预览再执行

```bash
# 先看看有哪些文件需要转换
python word_to_pdf.py -i ./documents -r --dry-run

# 确认无误后，去掉 --dry-run 真正执行
python word_to_pdf.py -i ./documents -r
```

### 场景 4：macOS / Linux 用户

```bash
# 使用 LibreOffice 引擎
python word_to_pdf.py -i ./documents -r --engine libreoffice
```

---

## ❓ 常见问题

<details>
<summary><b>Q: 提示"未检测到任何可用的转换引擎"？</b></summary>

你需要至少安装以下之一：
- **Microsoft Word**（Windows，推荐）：安装 Microsoft Office 2016 或更新版本
- **LibreOffice**（全平台免费）：从 [libreoffice.org](https://www.libreoffice.org/download/) 下载安装
</details>

<details>
<summary><b>Q: 转换后排版不对 / 字体变了？</b></summary>

1. **Word 引擎**：默认已开启 `BitmapMissingFonts`，缺失字体会转为位图，基本能保持排版
2. **LibreOffice 引擎**：如果源文件使用了特殊中文字体，建议在 LibreOffice 中安装对应字体
3. 最优方案：在安装有文档所需字体的电脑上使用 Word 引擎转换
</details>

<details>
<summary><b>Q: 并行转换时 Word 报错 / 闪退？</b></summary>

- 降低并行线程数：`-w 2` 或 `-w 1`
- 并行转换会为每个线程创建一个 Word 实例，文件很多时内存占用较大
- 建议大文件（>50MB）使用单线程：`-w 1`
</details>

<details>
<summary><b>Q: 支持 WPS 吗？</b></summary>

不支持 WPS 引擎。WPS 的 COM 接口与 Microsoft Word 不完全兼容。建议：
- 安装 LibreOffice（免费）来替代
- 或者安装 Microsoft Office
</details>

<details>
<summary><b>Q: LibreOffice 转换很慢？</b></summary>

LibreOffice 不支持多线程并行，只能一个一个转换，速度取决于文件大小和数量。对于大批量转换，Windows 用户建议使用 Word 引擎 + 多线程并行。
</details>

---

## 📁 项目结构

```
word-to-pdf-batch/
├── word_to_pdf.py        # 主程序
├── README.md             # 说明文档
├── requirements.txt      # Python 依赖（可选）
└── .gitignore            # Git 忽略规则
```

---

## 🤝 贡献

欢迎提 Issue 和 Pull Request！

- 🐛 发现 Bug？请提交 Issue
- 💡 有新想法？请提交 Issue 讨论
- 🔧 想贡献代码？Fork → 修改 → PR

---

## 📄 许可证

[MIT License](LICENSE) — 自由使用、修改、分发。

---

## ⭐ Star History

如果这个工具帮到了你，请给个 Star ⭐ 支持一下！
