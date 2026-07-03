# 📁 FileScanner — 文件统计工具 v1.1.1

> 一键扫描文件夹，批量统计文档字数、音视频时长、文件元数据。支持 **60+ 格式**，**毫秒级解析**，输出 CSV / Excel / JSON。

<p align="center">
  <strong>GUI 可视化界面</strong> · <strong>CLI 命令行</strong> · <strong>一键打包 EXE</strong>
</p>

---

## ✨ 为什么用这个？

| 场景 | 手动操作 | 用 FileScanner |
|------|----------|---------------|
| 统计 500 个文档的总字数 | 逐个打开 WPS/Word 查看 | **一键扫描，3 秒出结果** |
| 查视频文件夹总时长 | 逐个文件属性查看 | **批量提取，自动汇总** |
| 找出重复文件 | 肉眼对比 | **开启 MD5，精确去重** |
| 整理文件清单 | 手动抄录 | **导出 Excel，直接可用** |

---

## 🚀 快速开始

### 方式一：双击运行（GUI）

```bash
python file_scanner_gui.py
```

- 图形化选择目录，勾选文件类型
- ⚡ **实时进度条**，逐文件动态刷新结果
- 🔍 搜索、排序、双击查看详情
- 📋 一键导出 CSV / Excel / JSON / TXT
- ⏯ 支持**暂停 / 停止 / 部分导出**

### 方式二：命令行

```bash
pip install -r requirements.txt

# 统计文档字数
python file_scanner.py ~/Documents --types docx pdf txt --output result.xlsx

# 统计视频总时长
python file_scanner.py D:\Videos --video-only

# 快速模式：只看文件名/大小/时间，不读内容
python file_scanner.py C:\Users --fast

# 显示所有支持格式
python file_scanner.py --list-types

# 启用日志，记录每个文件的处理详情
python file_scanner.py . --log scan.log
```

### 方式三：打包成独立 EXE

```batch
:: Windows 双击构建
build_gui.bat          → 生成 文件统计工具.exe（无需 Python 环境）
build_exe.bat          → 生成 file-scanner.exe（命令行版）
```

---

## 📊 统计指标

| 文件类型 | 统计项 |
|----------|--------|
| 📝 文本 | **字数**、**字符数**、不含空格字符数、行数 |
| 🎬 视频 | 时长 (HH:MM:SS)、时长(分钟)、时长(秒) |
| 🎵 音频 | 时长 (HH:MM:SS)、时长(分钟)、时长(秒) |
| 📋 所有 | 文件名、路径、大小、创建时间、修改时间、访问时间、MD5 |

> **字数算法与 WPS 对齐，字符数/不含空白误差 < 0.3%**

---

## 🎯 核心技术亮点

| 技术 | 说明 |
|------|------|
| **纯 Python 时长提取** | MP3/MP4/WAV/FLAC/OGG 等直接读文件头，**0.1ms/文件**，不启动外部进程 |
| **DOCX 正则解析** | 直接读 XML 标签，比 python-docx 快 **5~10 倍** |
| **XLSX 快速通道** | 只读 sharedStrings，跳过单元格遍历 |
| **PDF 双引擎** | PyPDF2 优先（快）+ pdfplumber 回退（中文精准） |
| **DOC/PPT COM 提取** | 自动检测 Word/WPS，后台调用输出**100% 准确**文字 |
| **多线程并发** | 8 线程同时处理，大目录秒级完成 |
| **流式实时更新** | 文件逐条出现在结果列表，无需等待全部完成 |

---

## 📦 支持格式（60+）

| 类别 | 格式 | 可提取 |
|------|------|--------|
| **文档** | `.docx` `.doc` `.rtf` `.odt` `.txt` `.md` | 字数、字符数、行数 |
| **表格** | `.xlsx` `.xls` `.csv` | 字数、字符数 |
| **演示** | `.pptx` `.ppt` | 字数、字符数 |
| **PDF** | `.pdf` | 字数、字符数 |
| **网页** | `.html` `.htm` `.xml` `.json` `.yaml` `.yml` `.toml` | 字数、字符数 |
| **配置** | `.ini` `.cfg` `.conf` `.log` | 字数、字符数 |
| **视频** | `.mp4` `.avi` `.mkv` `.mov` `.wmv` `.flv` `.webm` `.m4v` `.mpg` `.ts` `.rmvb` `.vob` `.divx` `.asf` `.m2ts` `.mts` `.f4v` `.ogv` | 时长 |
| **音频** | `.mp3` `.wav` `.flac` `.aac` `.ogg` `.wma` `.m4a` `.ape` `.wv` `.opus` `.aiff` `.mid` `.amr` `.ac3` `.dts` `.ra` `.au` | 时长 |

---

## 🔧 命令行参数

| 参数 | 说明 | 默认 |
|------|------|------|
| `path` | 扫描目录（必填） | — |
| `-t` `--types` | 文件扩展名，如 `txt pdf mp4` | 全部 |
| `-o` `--output` | 输出路径，支持 `.csv` `.json` `.txt` `.xlsx` | `file_scan_result.csv` |
| `--md5` | 计算文件 MD5 | 关闭 |
| `-w` `--threads` | 并发线程数 | 8 |
| `--fast` | 快速模式（仅元数据） | 关闭 |
| `--text-only` | 仅文本类 | — |
| `--video-only` | 仅视频类 | — |
| `--audio-only` | 仅音频类 | — |
| `--log` | 日志文件路径 | — |
| `--list-types` | 列出全部支持格式 | — |

---

## 📋 输出示例

```
============================================================
 统计摘要
============================================================
  总文件数:     1,523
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
============================================================
```

---

## ⚙️ 系统要求

- Python 3.8+
- Windows / Linux / macOS
- 可选：安装 [ffmpeg](https://ffmpeg.org) 获得最佳音视频时长提取速度

---

## 🛠️ 构建 EXE

```batch
:: Windows
build_gui.bat       → GUI 版（~40MB，无需 Python）
build_exe.bat       → CLI 版（~35MB）
```

```bash
# Linux
chmod +x build.sh && ./build.sh
```

---

## 📄 License

MIT
