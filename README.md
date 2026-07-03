# 文件统计工具

扫描文件夹/硬盘，批量统计指定类型文件的元数据。


**两种模式：GUI 可视化界面 + CLI 命令行**

## 功能特性

- **文本文件** - 提取字符数（文字长度），支持格式：txt, rtf, doc, docx, odt, pdf, xls, xlsx 等
- **视频文件** - 提取视频时长，支持格式：mp4, avi, mkv, mov, wmv, flv, webm 等
- **音频文件** - 提取音频时长，支持格式：mp3, wma, wav, aac, flac, ogg, m4a 等
- **通用信息** - 文件名、路径、创建时间、修改时间、访问时间、文件大小
- **时长(分钟)** - 视频和音频文件额外输出十进制分钟数，方便统计计算
- **MD5 哈希** - 可选计算文件 MD5 值
- **多线程** - 并发处理，扫描大量文件速度快
- **多格式输出** - 支持 CSV、JSON、TXT、Excel 格式输出

## 快速开始

### 方式一：GUI 可视化界面 🖥️

```bash
python file_scanner_gui.py
```

- 图形化选择目录和文件类型
- 实时进度条
- 结果表格可排序、搜索
- 双击/右键查看文件详情
- 一键导出 CSV/Excel/JSON/TXT

### 方式二：命令行 🔧

```bash
pip install -r requirements.txt
```

> **强烈建议安装 ffmpeg**（用于提取视频时长）:
> - Windows: `winget install ffmpeg` 或从 https://ffmpeg.org 下载
> - Linux: `sudo apt install ffmpeg`
> - macOS: `brew install ffmpeg`

### 2. 运行

```bash
# 扫描当前目录所有文本文件
python file_scanner.py . --text-only

# 扫描指定目录的 PDF 和 DOCX
python file_scanner.py ~/Documents --types pdf docx --output result.csv

# 扫描视频文件夹，包含 MD5
python file_scanner.py /mnt/d/Videos --video-only --md5 --output videos.json

# 扫描音频文件夹
python file_scanner.py /mnt/d/Music --audio-only --output music.csv

# 扫描整个 D 盘，使用 16 线程加速
python file_scanner.py D:\ --types mp4 mkv avi --threads 16
```

### 3. 构建 EXE

**Windows:**
```batch
build.bat
```

**Linux:**
```bash
chmod +x build.sh
./build.sh
```

生成的 EXE 在 `dist/` 目录下，可直接复制到任何 Windows 电脑运行（无需安装 Python）。

## 命令行参数

| 参数 | 说明 | 默认值 |
|------|------|--------|
| `path` | 要扫描的目录路径（必填） | - |
| `--types`, `-t` | 文件扩展名列表，如 `txt pdf mp4` | 所有支持类型 |
| `--output`, `-o` | 输出文件路径 | `file_scan_result.csv` |
| `--md5` | 计算文件 MD5 哈希值 | 不计算 |
| `--threads`, `-w` | 并发线程数 | 8 |
| `--no-recursive` | 不递归扫描子目录 | 递归 |
| `--max-depth` | 最大递归深度 | 无限制 |
| `--min-size` | 最小文件大小（字节） | 0 |
| `--max-size` | 最大文件大小（字节） | 无限制 |
| `--exclude-dirs` | 要排除的目录名 | - |
| `--text-only` | 仅扫描文本类文件 | - |
| `--video-only` | 仅扫描视频类文件 | - |
| `--audio-only` | 仅扫描音频类文件 | - |
| `--summary-only` | 仅打印摘要，不保存 | - |
| `--list-types` | 列出支持的文件类型 | - |

## 输出示例

### CSV 输出

| 文件名 | 文件路径 | 扩展名 | 文件大小 | 创建时间 | 修改时间 | 字符数 | 视频时长 | 时长(分钟) |
|--------|----------|--------|----------|----------|----------|--------|----------|-----------|
| 报告.pdf | C:\Docs\报告.pdf | .pdf | 2.50 MB | 2024-01-15 | 2024-06-01 | 15420 | - | - |
| 视频.mp4 | D:\Videos\视频.mp4 | .mp4 | 1.20 GB | 2024-03-20 | 2024-05-15 | - | 01:30:25 | 90.42 |
| 音乐.mp3 | D:\Music\音乐.mp3 | .mp3 | 5.20 MB | 2024-02-10 | 2024-04-01 | - | 03:45 | 3.75 |

### 控制台摘要

```
============================================================
📋 统计摘要
============================================================
  总文件数:     1523
  文本类文件:   892 个
  总字符数:     12,345,678
  视频类文件:   631 个
  总视频时长:   48:23:15
  音频类文件:   245 个
  总音频时长:   12:30:45

  按类型分布:
    .docx         234 个  总计 1.25 GB
    .mp4          456 个  总计 234.50 GB
    .pdf          321 个  总计 890.23 MB
    .txt          337 个  总计 45.12 MB
============================================================
```

## 支持的文件格式

### 文本类（可提取文字长度）
- `.txt` - 纯文本
- `.rtf` - 富文本格式
- `.docx` - Word 文档（新版）
- `.doc` - Word 文档（旧版，有限支持）
- `.odt` - OpenDocument 文本
- `.pdf` - PDF 文档
- `.xlsx` - Excel 表格（新版）
- `.xls` - Excel 表格（旧版）
- `.csv` - 逗号分隔值
- `.html/.htm` - 网页
- `.xml` - XML
- `.json` - JSON
- `.md` - Markdown

### 视频类（可提取时长）
- `.mp4`, `.avi`, `.mkv`, `.mov`, `.wmv`, `.flv`, `.webm`
- `.m4v`, `.mpg`, `.mpeg`, `.3gp`, `.ts`, `.rmvb`, `.vob`

### 音频类（可提取时长）
- `.mp3`, `.wma`, `.wav`, `.aac`, `.flac`, `.ogg`, `.oga`
- `.m4a`, `.ape`, `.wv`, `.opus`, `.ra`, `.mid`, `.midi`
- `.aiff`, `.aif`, `.au`, `.amr`, `.ac3`, `.dts`

## 视频/音频时长提取说明

程序按以下优先级尝试获取视频/音频时长：

1. **ffprobe**（推荐）- 安装 ffmpeg 后自动使用，最快最准
2. **moviepy** - Python 库，备选方案
3. **OpenCV** - Python 库，第二备选

建议安装 ffmpeg 以获得最佳体验。

## 注意事项

- 超过 100MB 的文本文件会跳过内容读取（文件路径、时间、大小等元数据仍会记录）
- `.doc` 格式支持有限，建议优先使用 `.docx`
- MD5 计算会显著降低扫描速度，仅在需要文件校验时开启
- 扫描系统目录可能需要管理员权限
- 视频时长依赖 ffprobe/ffmpeg，未安装时可能无法获取
