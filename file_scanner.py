#!/usr/bin/env python3
"""
================================================================================
 文件统计工具 v1.1.1
 扫描文件夹/硬盘，统计指定类型文件的元数据。


 支持的文件类型:
   文本类: .txt, .rtf, .doc, .docx, .odt, .pdf, .xls, .xlsx
   视频类: .mp4, .avi, .mkv, .mov, .wmv, .flv, .webm, .m4v, .mpg, .mpeg,
           .3gp, .ts, .rmvb, .vob, .ogv

 统计信息:
   - 文件名、文件路径、创建时间、修改时间、文件大小
   - 文本类: 字符数（文字长度）
   - 视频类: 视频时长
   - 可选: MD5 哈希值

 用法:
   python file_scanner.py <目录路径> [选项]
   python file_scanner.py D:\\Documents --types txt pdf docx --output result.csv
   python file_scanner.py C:\\Videos --types mp4 mkv avi --md5 --output videos.json
================================================================================
"""

import os
import sys
import hashlib
import argparse
import csv
import json
import datetime
import re
import zipfile
import xml.etree.ElementTree as ET
import subprocess
import struct
import io
import locale
import time
import platform
import logging
import base64
from pathlib import Path
from typing import Optional, Dict, Any, List, Tuple, Set
from concurrent.futures import ThreadPoolExecutor, as_completed, TimeoutError
from collections import OrderedDict

# 检测运行平台
IS_WINDOWS = platform.system() == 'Windows'

# 日志
log = logging.getLogger('FileScanner')
log.addHandler(logging.NullHandler())  # 默认不输出，调用方按需配置 handler

# 抑制 subprocess 弹窗（Windows）
if IS_WINDOWS:
    import subprocess as _sp
    _SUBPS_FLAGS = _sp.CREATE_NO_WINDOW if hasattr(_sp, 'CREATE_NO_WINDOW') else 0x08000000
else:
    _SUBPS_FLAGS = 0

# ============================================================================
# 常量定义
# ============================================================================

# 文本文件扩展名及其分类
TEXT_EXTENSIONS = {
    '.txt', '.rtf', '.doc', '.docx', '.odt', '.pdf', '.xls', '.xlsx',
    '.csv', '.ppt', '.pptx', '.html', '.htm', '.xml', '.json', '.md',
    '.log', '.ini', '.cfg', '.conf', '.yaml', '.yml', '.toml',
}

# 视频文件扩展名
VIDEO_EXTENSIONS = {
    '.mp4', '.avi', '.mkv', '.mov', '.wmv', '.flv', '.webm', '.m4v',
    '.mpg', '.mpeg', '.3gp', '.ts', '.rmvb', '.rm', '.vob', '.ogv',
    '.divx', '.asf', '.m2ts', '.mts', '.f4v',
}

# 音频文件扩展名
AUDIO_EXTENSIONS = {
    '.mp3', '.wma', '.wav', '.aac', '.flac', '.ogg', '.oga',
    '.m4a', '.ape', '.wv', '.opus', '.ra', '.mid', '.midi',
    '.aiff', '.aif', '.au', '.amr', '.ac3', '.dts',
}

# 需要提取文本长度的格式（能可靠读取文字内容的）
TEXT_CONTENT_FORMATS = {'.txt', '.rtf', '.docx', '.odt', '.pdf', '.html', '.htm',
                        '.xml', '.json', '.md', '.csv', '.log', '.ini', '.cfg',
                        '.conf', '.yaml', '.yml', '.toml'}

# OLE 格式（旧版 Office）
OLE_FORMATS = {'.doc', '.xls', '.ppt'}

# Open XML 格式（新版 Office）
OPENXML_FORMATS = {'.docx', '.xlsx', '.pptx'}

# 单次文件读取最大大小 (100MB)，超过此大小跳过内容读取
MAX_FILE_READ_SIZE = 100 * 1024 * 1024
# 文本文件内容读取上限 (10MB)，超过标记"文件过大未统计"
TEXT_READ_LIMIT = 10 * 1024 * 1024


# ============================================================================
# 文本提取器
# ============================================================================

def extract_text_txt(filepath: str) -> Optional[str]:
    """提取纯文本文件内容"""
    encodings = ['utf-8', 'gbk', 'gb2312', 'gb18030', 'latin-1', 'cp1252']
    for enc in encodings:
        try:
            with open(filepath, 'r', encoding=enc, errors='strict') as f:
                return f.read()
        except (UnicodeDecodeError, UnicodeError):
            continue
    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            return f.read()
    except Exception:
        return None


def extract_text_rtf(filepath: str) -> Optional[str]:
    """提取 RTF 文件内容"""
    try:
        from striprtf.striprtf import rtf_to_text
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            rtf_content = f.read()
        return rtf_to_text(rtf_content)
    except ImportError:
        # 无 striprtf 库时，用简单正则去除 RTF 标记
        try:
            with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
                content = f.read()
            # 简单去除 RTF 控制字
            content = re.sub(r'\\[a-z]+\d*', '', content)
            content = re.sub(r'\\[{};,]', '', content)
            content = re.sub(r'[{}]', '', content)
            content = re.sub(r'\\\n?', '', content)
            return content
        except Exception:
            return None
    except Exception:
        return None


def extract_text_docx(filepath: str) -> Optional[str]:
    """提取 DOCX 内容（快速 XML 优先，python-docx 回退）"""
    # 1) 快速路径：直接解压 XML，regex 剥离标签（比 python-docx DOM 快 5-10 倍）
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            if 'word/document.xml' in z.namelist():
                xml = z.read('word/document.xml').decode('utf-8', errors='ignore')
                # 提取 <w:t> 标签内容
                texts = []
                for m in re.finditer(r'<w:t[^>]*>([^<]*)</w:t>', xml):
                    if m.group(1):
                        texts.append(m.group(1))
                return '\n'.join(texts)
    except Exception:
        pass

    # 2) 回退 python-docx（处理复杂文档/表格）
    try:
        from docx import Document
        doc = Document(filepath)
        parts = [p.text for p in doc.paragraphs]
        for t in doc.tables:
            for r in t.rows:
                for c in r.cells:
                    parts.append(c.text)
        return '\n'.join(parts)
    except Exception:
        pass
    return None


def extract_text_odt(filepath: str) -> Optional[str]:
    """提取 ODT 文件内容"""
    try:
        # ODT 是 ZIP 包，内容在 content.xml 中
        with zipfile.ZipFile(filepath, 'r') as z:
            if 'content.xml' in z.namelist():
                xml_content = z.read('content.xml')
                root = ET.fromstring(xml_content)
                ns = {
                    'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
                    'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
                }
                texts = []
                for elem in root.iter():
                    if elem.text and elem.tag.endswith('}') is False:
                        texts.append(elem.text)
                    elif elem.text:
                        texts.append(elem.text)
                # 更精确的方式：查找所有 text:p 和 text:span 元素
                texts_clean = []
                for elem in root.iter():
                    tag = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                    if tag in ('p', 'h', 'span', 'a', 'title', 'desc'):
                        if elem.text:
                            texts_clean.append(elem.text)
                result = '\n'.join(texts_clean) if texts_clean else '\n'.join(texts)
                return result
    except Exception:
        pass

    try:
        from odf import text, teletype
        from odf.opendocument import load
        doc = load(filepath)
        paragraphs = doc.getElementsByType(text.P)
        return '\n'.join(teletype.extractText(p) for p in paragraphs)
    except ImportError:
        pass
    except Exception:
        pass

    return None


def extract_text_pdf(filepath: str) -> Optional[str]:
    """提取 PDF 内容（先快速 PyPDF2，无结果再 pdfplumber）"""
    # 1) PyPDF2 快（C 扩展），优先尝试
    try:
        from PyPDF2 import PdfReader
        reader = PdfReader(filepath)
        texts = [p.extract_text() or '' for p in reader.pages[:50]]  # 最多 50 页
        result = '\n'.join(texts)
        if result.strip():
            return result
    except Exception:
        pass

    # 2) pdfplumber（对中文更好，但慢）
    try:
        import pdfplumber
        with pdfplumber.open(filepath) as pdf:
            texts = []
            for page in pdf.pages[:50]:
                t = page.extract_text()
                if t:
                    texts.append(t)
            return '\n'.join(texts)
    except Exception:
        pass

    return None


def extract_text_xlsx(filepath: str) -> Optional[str]:
    """提取 XLSX 内容（快速读 sharedStrings 优先）"""
    # 1) 快速路径：只读 sharedStrings.xml（包含所有文本，跳过单元格坐标解析）
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            if 'xl/sharedStrings.xml' in z.namelist():
                xml = z.read('xl/sharedStrings.xml').decode('utf-8', errors='ignore')
                texts = []
                for m in re.finditer(r'<t[^>]*>([^<]*)</t>', xml):
                    if m.group(1):
                        texts.append(m.group(1))
                if texts:
                    return '\n'.join(texts)
    except Exception:
        pass

    # 2) 回退 openpyxl（读所有单元格，更完整但更慢）
    try:
        from openpyxl import load_workbook
        wb = load_workbook(filepath, read_only=True, data_only=True)
        lines = []
        for sn in wb.sheetnames:
            for row in wb[sn].iter_rows(values_only=True):
                line = ' | '.join(str(c) if c is not None else '' for c in row)
                if line.strip():
                    lines.append(line)
        wb.close()
        return '\n'.join(lines)
    except Exception:
        pass
    return None


def extract_text_xls(filepath: str) -> Optional[str]:
    """提取 XLS (旧版 Excel) 文件内容"""
    try:
        import xlrd
        wb = xlrd.open_workbook(filepath)
        all_text = []
        for sheet in wb.sheets():
            for row_idx in range(sheet.nrows):
                row_values = sheet.row_values(row_idx)
                row_text = ' | '.join(str(v) for v in row_values if v != '')
                if row_text.strip():
                    all_text.append(row_text)
        return '\n'.join(all_text)
    except ImportError:
        pass
    except Exception:
        pass
    return None


def _extract_office_via_com(filepath: str, progid: str, is_ppt: bool = False) -> Optional[str]:
    """Windows: 通过 COM 自动化提取 Office 文字（Word/WPS/PowerPoint）"""
    if not IS_WINDOWS:
        return None
    # Base64 编码路径避免 PowerShell 中文乱码
    import base64
    path_b64 = base64.b64encode(os.path.abspath(filepath).encode('utf-8')).decode('ascii')
    if is_ppt:
        ps_code = f'''$app = New-Object -ComObject {progid} -ErrorAction SilentlyContinue
if (-not $app) {{ exit 2 }}
$app.Visible = $false
$path = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{path_b64}'))
try {{
    $pres = $app.Presentations.Open($path)
    $text = ''
    foreach($s in $pres.Slides) {{ foreach($sh in $s.Shapes) {{ if($sh.HasTextFrame) {{ $text += $sh.TextFrame.TextRange.Text + "`n" }} }} }}
    $pres.Close()
}} catch {{ exit 3 }}
finally {{ $app.Quit() }}
[Console]::OutputEncoding = [Text.Encoding]::UTF8
[Console]::Write($text)
'''
    else:
        ps_code = f'''$app = New-Object -ComObject {progid} -ErrorAction SilentlyContinue
if (-not $app) {{ exit 2 }}
$app.Visible = $false
$path = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{path_b64}'))
try {{
    $doc = $app.Documents.Open($path, $false, $true)
    $text = $doc.Content.Text
    $doc.Close($false)
}} catch {{ exit 3 }}
finally {{ $app.Quit() }}
[Console]::OutputEncoding = [Text.Encoding]::UTF8
[Console]::Write($text)
'''
    try:
        result = subprocess.run(
            ['powershell', '-NoProfile', '-NonInteractive', '-Command', ps_code],
            capture_output=True, text=True, timeout=45,
            encoding='utf-8', errors='replace',
            creationflags=_SUBPS_FLAGS)
        if result.returncode == 0 and result.stdout.strip():
            return result.stdout.strip()
    except subprocess.TimeoutExpired:
        pass
    except Exception:
        pass
    return None


def _detect_com_apps():
    """检测可用的 COM 应用，返回 (word_progids, ppt_progids)"""
    word_apps = []
    ppt_apps = []
    for progid in ('Word.Application', 'WPS.Application', 'KWPS.Application', 'ET.Application',
                    'Ket.Application', 'WPS.Word.1', 'Kingsoft.WPS.Application'):
        try:
            result = subprocess.run(
                ['powershell', '-NoProfile', '-NonInteractive', '-Command',
                 f'$a=New-Object -ComObject {progid} -ErrorAction SilentlyContinue; if($a){{$a.Quit(); exit 0}}else{{exit 1}}'],
                capture_output=True, timeout=10, creationflags=_SUBPS_FLAGS)
            if result.returncode == 0:
                word_apps.append(progid)
        except Exception:
            pass
    for progid in ('PowerPoint.Application',):
        try:
            result = subprocess.run(
                ['powershell', '-NoProfile', '-NonInteractive', '-Command',
                 f'$a=New-Object -ComObject {progid} -ErrorAction SilentlyContinue; if($a){{$a.Quit(); exit 0}}else{{exit 1}}'],
                capture_output=True, timeout=10, creationflags=_SUBPS_FLAGS)
            if result.returncode == 0:
                ppt_apps.append(progid)
        except Exception:
            pass
    return word_apps, ppt_apps


def extract_text_pptx(filepath: str) -> Optional[str]:
    """提取 PPTX 文字（从 slide XML 读 <a:t> 标签）"""
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            slides = sorted([f for f in z.namelist()
                           if f.startswith('ppt/slides/slide') and f.endswith('.xml')])
            if not slides:
                return None
            all_text = []
            for s in slides[:100]:  # 最多 100 张幻灯片
                xml = z.read(s).decode('utf-8', errors='ignore')
                for m in re.finditer(r'<a:t[^>]*>([^<]*)</a:t>', xml):
                    if m.group(1):
                        all_text.append(m.group(1))
            return '\n'.join(all_text)
    except Exception:
        pass
    return None


def extract_text_doc(filepath: str) -> Optional[str]:
    """提取 DOC 内容（office-oxide → Word/WPS COM → antiword）"""
    # 1) office-oxide（跨平台 Rust 库，最快最准，零依赖）
    try:
        from office_oxide import extract_text as oxide_extract
        return oxide_extract(filepath)
    except ImportError:
        pass
    except Exception:
        pass

    # 2) Word/WPS COM（Windows，逐个尝试）
    if IS_WINDOWS and _COM_APPS:
        for progid in _COM_APPS:
            text = _extract_office_via_com(filepath, progid, is_ppt=False)
            if text:
                return text

    # 3) Linux antiword
    if not IS_WINDOWS:
        try:
            result = subprocess.run(
                ['antiword', filepath],
                capture_output=True, text=True, timeout=15,
                encoding='utf-8', errors='ignore',
                creationflags=_SUBPS_FLAGS)
            if result.returncode == 0 and result.stdout.strip():
                return result.stdout
        except Exception:
            pass

    return None


def extract_text_ppt(filepath: str) -> Optional[str]:
    """提取 PPT 内容（PowerPoint COM 或跳过）"""
    if IS_WINDOWS and _COM_PPT:
        for progid in _COM_PPT:
            text = _extract_office_via_com(filepath, progid, is_ppt=True)
            if text:
                return text
    return None


def _extract_utf16le_text(data: bytes) -> Optional[str]:
    """从二进制数据中提取 UTF-16LE 文本（严格过滤，避免二进制噪声）"""
    try:
        decoded = data.decode('utf-16-le', errors='replace')
        # 过滤：替换字符 � 和低比例可打印字符 → 垃圾数据
        legit = sum(1 for c in decoded if c.isprintable() or c in '\n\r\t ')
        if len(decoded) == 0:
            return None
        ratio = legit / len(decoded)
        if ratio < 0.5:  # 至少 50% 是可读字符
            return None
        # 去除替换字符和过多空白
        cleaned = decoded.replace('�', '')
        cleaned = re.sub(r'[ ]{3,}', ' ', cleaned)  # 压缩超长空格
        return cleaned
    except Exception:
        pass
    return None


def _extract_ascii_runs(data: bytes, min_run: int = 4) -> Optional[str]:
    """从二进制数据中提取连续的 ASCII 可读文本段"""
    runs = []
    current = []
    for byte in data:
        if 32 <= byte < 127:
            current.append(chr(byte))
        else:
            if len(current) >= min_run:
                runs.append(''.join(current))
            current = []
    if len(current) >= min_run:
        runs.append(''.join(current))
    return ' '.join(runs) if runs else None


# ============================================================================
# 文本提取器注册表
# ============================================================================

TEXT_EXTRACTORS = {
    '.txt':  extract_text_txt,
    '.rtf':  extract_text_rtf,
    '.docx': extract_text_docx,
    '.doc':  extract_text_doc,
    '.odt':  extract_text_odt,
    '.pdf':  extract_text_pdf,
    '.xlsx': extract_text_xlsx,
    '.xls':  extract_text_xls,
    # 通用纯文本格式都用 txt 提取器
    '.csv':  extract_text_txt,
    '.html': extract_text_txt,
    '.htm':  extract_text_txt,
    '.xml':  extract_text_txt,
    '.json': extract_text_txt,
    '.md':   extract_text_txt,
    '.log':  extract_text_txt,
    '.ini':  extract_text_txt,
    '.cfg':  extract_text_txt,
    '.conf': extract_text_txt,
    '.yaml': extract_text_txt,
    '.yml':  extract_text_txt,
    '.toml': extract_text_txt,
    '.ppt':  extract_text_ppt,   # 旧 PPT（OLE），走 PowerPoint COM 或跳过
    '.pptx': extract_text_pptx,  # PPTX：从 slide XML 读
}


# ============================================================================
# 视频/音频时长提取（纯 Python 快速通道 + ffprobe + Shell API）
# ============================================================================

def _read_duration_mp3(filepath: str) -> Optional[float]:
    """读取 MP3 时长（仅 Xing/Info 头，有则 100% 准确，无则返回 None 走 ffprobe）"""
    try:
        with open(filepath, 'rb') as f:
            head = f.read(10)
            if head[:3] == b'ID3':
                sz = (head[6] << 21) | (head[7] << 14) | (head[8] << 7) | head[9]
                f.seek(10 + sz)
            else:
                f.seek(0)
            pos = f.tell()
            data = f.read(512)
            for i in range(len(data) - 36):
                if data[i] == 0xFF and (data[i+1] & 0xE0) == 0xE0:
                    for xoff in (36, 21, 13):
                        f.seek(pos + i + xoff)
                        tag = f.read(4)
                        if tag in (b'Xing', b'Info'):
                            flags = int.from_bytes(f.read(4), 'big')
                            if flags & 0x01:
                                frames = int.from_bytes(f.read(4), 'big')
                                ver = (data[i+1] >> 3) & 0x03
                                spf = 1152 if ver != 2 else 576
                                sr_idx = (data[i+2] >> 2) & 0x03
                                srates = [44100, 48000, 32000]
                                sr = srates[sr_idx] if sr_idx < 3 else 44100
                                return (frames * spf) / sr
                    return None  # 无 Xing 头，不猜测
    except Exception:
        pass
    return None

def _read_duration_mp4(filepath: str) -> Optional[float]:
    """读取 MP4/M4A/MOV 时长（mvhd atom），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            data = f.read(4096)
        idx = data.find(b'mvhd')
        if idx < 12:
            return None
        # version byte 在 mvhd atom 标识符后 4 字节处（size 4B + type 4B + version 1B）
        ver = data[idx + 8]
        if ver == 1:
            duration = int.from_bytes(data[idx+20:idx+28], 'big')
            timescale = int.from_bytes(data[idx+28:idx+36], 'big')
        else:
            duration = int.from_bytes(data[idx+20:idx+24], 'big')
            timescale = int.from_bytes(data[idx+16:idx+20], 'big')
        if timescale > 0:
            return duration / timescale
    except Exception:
        pass
    return None

def _read_duration_wav(filepath: str) -> Optional[float]:
    """读取 WAV 时长（动态查找 data chunk），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            if f.read(4) != b'RIFF':
                return None
            f.seek(8)
            if f.read(4) != b'WAVE':
                return None
            sr = ch = bits = data_size = 0
            while True:
                ck = f.read(4)
                if len(ck) < 4:
                    break
                ck_size = int.from_bytes(f.read(4), 'little')
                if ck == b'fmt ':
                    fmt = f.read(ck_size)
                    if len(fmt) >= 14:
                        ch = int.from_bytes(fmt[2:4], 'little')
                        sr = int.from_bytes(fmt[4:8], 'little')
                        bits = int.from_bytes(fmt[14:16], 'little') if len(fmt) >= 16 else 0
                elif ck == b'data':
                    data_size = ck_size
                    if sr > 0 and ch > 0 and bits > 0:
                        return data_size / (sr * ch * bits // 8)
                    break
                else:
                    f.seek(ck_size, 1)
    except Exception:
        pass
    return None

def _read_duration_flac(filepath: str) -> Optional[float]:
    """读取 FLAC 时长（STREAMINFO），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            f.seek(4)
            while True:
                bh = f.read(4)
                if len(bh) < 4:
                    break
                is_last = bh[0] >> 7
                btype = bh[0] & 0x7F
                bsize = int.from_bytes(bh[1:4], 'big')
                if btype == 0:
                    info = f.read(bsize)
                    if len(info) >= 18:
                        sr = int.from_bytes(info[10:13], 'big') >> 4
                        samples = int.from_bytes(info[13:18], 'big') & 0x0FFFFFFFFF
                        if sr > 0:
                            return samples / sr
                    break
                else:
                    f.seek(bsize, 1)
                if is_last:
                    break
    except Exception:
        pass
    return None

def _read_duration_ogg(filepath: str) -> Optional[float]:
    """读取 OGG/Opus 时长（最后一页 granule position），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            f.seek(-256, 2)  # 文件末尾
            tail = f.read(256)
        # 从末尾找最后一个 OggS 页头
        idx = tail.rfind(b'OggS')
        if idx >= 0 and len(tail) - idx >= 30:
            # granule position: 8 bytes at offset 6
            gp = int.from_bytes(tail[idx+6:idx+14], 'little')
            # 读第一页取采样率
            with open(filepath, 'rb') as f:
                f.seek(26)  # OggS 头后
                # 读 Opus/Vorbis 识别头取采样率
                head_type = f.read(8)
                if head_type[:7] == b'\x01vorbis':
                    sr = int.from_bytes(f.read(4), 'little')
                elif head_type[:5] == b'OpusH':
                    sr = 48000  # Opus 固定 48kHz
                else:
                    f.seek(0)
                    data = f.read(4096)
                    # 找 vorbis 头
                    v = data.find(b'\x01vorbis')
                    if v >= 0 and len(data) > v + 15:
                        sr = int.from_bytes(data[v+11:v+15], 'little')
                    else:
                        sr = 44100  # 默认回退
            if sr > 0:
                return gp / sr
    except Exception:
        pass
    return None


def _read_duration_aiff(filepath: str) -> Optional[float]:
    """读取 AIFF/AIF 时长（COMM chunk），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            if f.read(4) != b'FORM':
                return None
            f.seek(8)
            if f.read(4) not in (b'AIFF', b'AIFC'):
                return None
            while True:
                ck = f.read(4)
                if len(ck) < 4:
                    break
                ck_size = int.from_bytes(f.read(4), 'big')
                if ck == b'COMM':
                    comm = f.read(ck_size)
                    if len(comm) >= 16:
                        channels = int.from_bytes(comm[0:2], 'big')
                        frames = int.from_bytes(comm[2:6], 'big')
                        bits = int.from_bytes(comm[6:8], 'big')
                        # sample rate: 10-byte extended float, take integer part
                        exp = comm[8]
                        mantissa = int.from_bytes(comm[9:13], 'big')
                        sr = mantissa >> (31 - exp - 63) if exp > 0 else mantissa
                        if sr > 0:
                            return frames / sr
                    break
                else:
                    f.seek(ck_size + (ck_size % 2), 1)
    except Exception:
        pass
    return None


def _read_duration_asf(filepath: str) -> Optional[float]:
    """读取 WMA/WMV/ASF 时长（Play Duration），毫秒级"""
    try:
        with open(filepath, 'rb') as f:
            if f.read(16) != (b'0&\xb2u\x8ef\xcf\x11\xa6\xd9\x00\xaa\x00b\xcel'):
                return None
            hdr_size = int.from_bytes(f.read(8), 'little')
            f.seek(40)  # 跳到第一个 data object
            data_start = 30
            while data_start < hdr_size:
                f.seek(data_start)
                obj_id = f.read(16)
                obj_size = int.from_bytes(f.read(8), 'little')
                if obj_id == (b'@\x9eid\x1b-\xa2\xcf\x11\xa4\xfd\x00\xa0\xc9\x03H '):
                    # Content Description: 找 Play Duration (8 bytes at offset 40)
                    f.seek(data_start + 24)  # 跳过 header
                    titles_len = int.from_bytes(f.read(2), 'little')
                    titles_len2 = int.from_bytes(f.read(2), 'little')
                    titles_len3 = int.from_bytes(f.read(2), 'little')
                    titles_len4 = int.from_bytes(f.read(2), 'little')
                    titles_len5 = int.from_bytes(f.read(2), 'little')
                    # Play Duration is 8 bytes after 5 title lengths
                    play_dur = int.from_bytes(f.read(8), 'little')
                    return play_dur / 10000000.0  # 100ns units
                data_start += obj_size
    except Exception:
        pass
    return None


_FAST_DURATION = {
    '.mp3': _read_duration_mp3,
    '.m4a': _read_duration_mp4, '.mp4': _read_duration_mp4,
    '.mov': _read_duration_mp4, '.m4v': _read_duration_mp4,
    '.wav': _read_duration_wav, '.flac': _read_duration_flac,
    '.ogg': _read_duration_ogg, '.oga': _read_duration_ogg,
    '.opus': _read_duration_ogg, '.ogv': _read_duration_ogg,
    '.aiff': _read_duration_aiff, '.aif': _read_duration_aiff,
    '.wma': _read_duration_asf, '.wmv': _read_duration_asf,
    '.asf': _read_duration_asf,
}

def _get_duration_fast(filepath: str, ext: str) -> Optional[float]:
    """纯 Python 读文件头取时长，覆盖常见格式，毫秒级"""
    reader = _FAST_DURATION.get(ext.lower())
    if reader:
        return reader(filepath)
    return None

def get_video_duration_windows_shell(filepath: str) -> Optional[float]:
    """使用 Windows Shell API 获取视频时长（秒）—— 零依赖，系统原生"""
    if not IS_WINDOWS:
        return None

    try:
        # 方法1: 通过 PowerShell 读取 System.Media.Duration 属性
        # 这是 Windows 资源管理器中显示的时长，无需 ffmpeg
        ps_script = f'''
$path = '{filepath.replace("'", "''")}'
$shell = New-Object -ComObject Shell.Application
$folder = $shell.Namespace((Get-Item $path).DirectoryName)
$file = $folder.ParseName((Get-Item $path).Name)
# 属性索引 27 是时长（Duration），不同 Windows 版本可能不同
# 也可以用 Get-ItemProperty 获取
$mediaInfo = [System.IO.FileInfo]$path
# 通过 Extended Properties 读取
try {{
    $shellFolder = $shell.Namespace(0).Self
}}
catch {{}}
$duration = $folder.GetDetailsOf($file, 27)
Write-Output $duration
'''
        result = subprocess.run(
            ['powershell', '-NoProfile', '-NonInteractive', '-Command', ps_script],
            capture_output=True, text=True, timeout=15,
            encoding='utf-8', errors='ignore'
        , creationflags=_SUBPS_FLAGS)
        if result.returncode == 0 and result.stdout.strip():
            duration_str = result.stdout.strip()
            return _parse_duration_string(duration_str)
    except FileNotFoundError:
        pass
    except subprocess.TimeoutExpired:
        pass
    except Exception:
        pass

    # 方法2: 使用 ffprobe 风格的 PowerShell MediaInfo（更可靠）
    try:
        ps_script2 = f'''
$path = '{filepath.replace("'", "''")}'
$shell = New-Object -ComObject Shell.Application
$dir = $shell.Namespace((Get-Item $path).DirectoryName)
$file = $dir.ParseName((Get-Item $path).Name)
# 遍历属性找出时长（不同的 Windows/文件类型可能用不同索引）
for ($i = 0; $i -lt 320; $i++) {{
    $name = $dir.GetDetailsOf($dir.Items, $i)
    if ($name -match '^(时长|Duration|Length|长度)$') {{
        $val = $dir.GetDetailsOf($file, $i)
        Write-Output "$val"
        break
    }}
}}
'''
        result = subprocess.run(
            ['powershell', '-NoProfile', '-NonInteractive', '-Command', ps_script2],
            capture_output=True, text=True, timeout=15,
            encoding='utf-8', errors='ignore'
        , creationflags=_SUBPS_FLAGS)
        if result.returncode == 0 and result.stdout.strip():
            duration_str = result.stdout.strip()
            parsed = _parse_duration_string(duration_str)
            if parsed is not None:
                return parsed
    except Exception:
        pass

    return None


def _parse_duration_string(duration_str: str) -> Optional[float]:
    """解析各种时长字符串格式，返回秒数"""
    if not duration_str:
        return None

    duration_str = duration_str.strip()

    # 格式: HH:MM:SS 或 H:MM:SS 或 MM:SS
    time_match = re.match(r'(\d+):(\d{2}):(\d{2})', duration_str)
    if time_match:
        h, m, s = int(time_match.group(1)), int(time_match.group(2)), int(time_match.group(3))
        return h * 3600 + m * 60 + s

    time_match = re.match(r'(\d+):(\d{2})', duration_str)
    if time_match:
        m, s = int(time_match.group(1)), int(time_match.group(2))
        return m * 60 + s

    # 格式: 纯数字（已经是秒）
    try:
        val = float(duration_str)
        if val > 0:
            return val
    except ValueError:
        pass

    return None


def _get_ffprobe_path() -> str:
    """查找 ffprobe：优先内嵌 → 同目录 → 系统 PATH"""
    # PyInstaller 打包后，sys._MEIPASS 指向临时解压目录
    if getattr(sys, 'frozen', False):
        bundled = os.path.join(sys._MEIPASS, 'ffprobe')
        if IS_WINDOWS:
            bundled += '.exe'
        if os.path.isfile(bundled):
            return bundled
    # 脚本同目录
    local = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'ffprobe')
    if IS_WINDOWS:
        local += '.exe'
    if os.path.isfile(local):
        return local
    # 系统 PATH
    return 'ffprobe'


def get_video_duration_ffprobe(filepath: str) -> Optional[float]:
    """使用 ffprobe 获取视频/音频时长（秒）"""
    try:
        result = subprocess.run(
            [_get_ffprobe_path(), '-v', 'quiet', '-print_format', 'json',
             '-show_format', '-show_streams', filepath],
            capture_output=True, text=True, timeout=60,
            encoding='utf-8', errors='ignore',
            creationflags=_SUBPS_FLAGS)
        if result.returncode == 0:
            data = json.loads(result.stdout)
            if 'format' in data and 'duration' in data['format']:
                return float(data['format']['duration'])
            if 'streams' in data:
                for stream in data['streams']:
                    if stream.get('duration'):
                        return float(stream['duration'])
    except FileNotFoundError:
        pass
    except Exception:
        pass
    return None


def get_video_duration_moviepy(filepath: str) -> Optional[float]:
    """使用 moviepy 获取视频时长（秒），回退方案"""
    try:
        from moviepy.editor import VideoFileClip
        clip = VideoFileClip(filepath)
        duration = clip.duration
        clip.close()
        return duration
    except ImportError:
        pass
    except Exception:
        pass
    return None


def get_video_duration_opencv(filepath: str) -> Optional[float]:
    """使用 OpenCV 获取视频时长（秒），另一种回退方案"""
    try:
        import cv2
        cap = cv2.VideoCapture(filepath)
        if cap.isOpened():
            fps = cap.get(cv2.CAP_PROP_FPS)
            frame_count = cap.get(cv2.CAP_PROP_FRAME_COUNT)
            cap.release()
            if fps > 0 and frame_count > 0:
                return frame_count / fps
    except ImportError:
        pass
    except Exception:
        pass
    return None


# 启动时检测 ffprobe 是否可用（只查一次，优先查找内嵌/同目录版本）
_FFPROBE_PATH = _get_ffprobe_path()
_FFPROBE_AVAILABLE = False
try:
    _result = subprocess.run([_FFPROBE_PATH, '-version'], capture_output=True,
                             creationflags=_SUBPS_FLAGS, timeout=5)
    _FFPROBE_AVAILABLE = (_result.returncode == 0)
except Exception:
    pass

# 检测 Office COM 是否可用（只测一次）
_COM_APPS = []     # Word/WPS Writer
_COM_PPT = []      # PowerPoint
if IS_WINDOWS:
    _COM_APPS, _COM_PPT = _detect_com_apps()


def get_video_duration(filepath: str) -> Optional[float]:
    """获取视频/音频时长（秒）。优先级：纯Python读头 → ffprobe → Shell API"""
    ext = os.path.splitext(filepath)[1]

    # 1) 纯 Python 读文件头（毫秒级，不启动进程，覆盖 MP3/MP4/WAV/FLAC 等）
    duration = _get_duration_fast(filepath, ext)
    if duration is not None:
        return duration

    # 2) ffprobe（~0.07s/文件，支持所有格式）
    if _FFPROBE_AVAILABLE:
        duration = get_video_duration_ffprobe(filepath)
        if duration is not None:
            return duration

    # 3) Windows Shell API（回退，每文件启动一次 PowerShell，较慢）
    if IS_WINDOWS:
        duration = get_video_duration_windows_shell(filepath)
        if duration is not None:
            return duration

    return None


def format_duration(seconds: float) -> str:
    """格式化时长为 HH:MM:SS 格式"""
    if seconds is None:
        return 'N/A'
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    secs = int(seconds % 60)
    if hours > 0:
        return f'{hours:02d}:{minutes:02d}:{secs:02d}'
    return f'{minutes:02d}:{secs:02d}'


# ============================================================================
# MD5 计算
# ============================================================================

def calculate_md5(filepath: str, chunk_size: int = 8192) -> Optional[str]:
    """计算文件 MD5 哈希值"""
    try:
        md5_hash = hashlib.md5()
        with open(filepath, 'rb') as f:
            while True:
                chunk = f.read(chunk_size)
                if not chunk:
                    break
                md5_hash.update(chunk)
        return md5_hash.hexdigest()
    except PermissionError:
        return 'PERMISSION_DENIED'
    except OSError as e:
        return f'ERROR: {e}'
    except Exception as e:
        return f'ERROR: {e}'


# ============================================================================
# 格式化文件大小
# ============================================================================

def format_file_size(size_bytes: int) -> str:
    """格式化文件大小为人类可读格式"""
    if size_bytes == 0:
        return '0 B'
    units = ['B', 'KB', 'MB', 'GB', 'TB', 'PB']
    i = 0
    size = float(size_bytes)
    while size >= 1024 and i < len(units) - 1:
        size /= 1024
        i += 1
    if i == 0:
        return f'{int(size)} {units[i]}'
    return f'{size:.2f} {units[i]}'


# ============================================================================
# 时间格式化
# ============================================================================

def get_file_times(filepath: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """
    获取文件的创建时间、修改时间、访问时间
    返回: (创建时间, 修改时间, 访问时间) 格式: YYYY-MM-DD HH:MM:SS
    """
    try:
        stat = os.stat(filepath)

        # 修改时间 —— 所有平台一致
        mtime = datetime.datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')

        # 创建时间
        if IS_WINDOWS:
            # Windows: st_ctime 就是创建时间
            ctime = datetime.datetime.fromtimestamp(stat.st_ctime).strftime('%Y-%m-%d %H:%M:%S')
        elif hasattr(stat, 'st_birthtime'):
            # macOS / BSD: st_birthtime 是真正的创建时间
            ctime = datetime.datetime.fromtimestamp(stat.st_birthtime).strftime('%Y-%m-%d %H:%M:%S')
        else:
            # Linux: st_ctime 是状态变更时间，退而求其次用 mtime
            ctime = datetime.datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')

        # 访问时间
        atime = datetime.datetime.fromtimestamp(stat.st_atime).strftime('%Y-%m-%d %H:%M:%S')

        return ctime, mtime, atime
    except Exception:
        return None, None, None


# ============================================================================
# 单个文件处理器
# ============================================================================

def process_single_file(filepath: str, ext: str, calc_md5: bool,
                        text_extensions: Set[str],
                        video_extensions: Set[str],
                        audio_extensions: Set[str] = None,
                        fast_mode: bool = False,
                        skip_text: bool = False,
                        skip_duration: bool = False,
                        skip_doc: bool = False) -> Dict[str, Any]:
    """
    处理单个文件，提取所有元数据
    返回包含文件信息的字典

    Args:
        fast_mode: 快速模式（设置后忽略 skip_text/skip_duration，全部跳过）
        skip_text: 跳过文字提取
        skip_duration: 跳过视频/音频时长提取
    """
    t_start = time.time()
    result = OrderedDict()
    result['文件名'] = os.path.basename(filepath)
    result['文件路径'] = filepath
    result['扩展名'] = ext

    def _record(method, detail=''):
        result['_time_ms'] = round((time.time() - t_start) * 1000)
        result['_method'] = method
        if detail:
            result['_detail'] = detail
        log.debug('[%s] %s (%dms) %s', method, filepath, result['_time_ms'], detail)

    # 文件大小
    try:
        file_size = os.path.getsize(filepath)
        result['文件大小(字节)'] = file_size
        result['文件大小'] = format_file_size(file_size)
    except Exception:
        file_size = 0
        result['文件大小(字节)'] = 0
        result['文件大小'] = 'ERROR'

    # 时间信息
    ctime, mtime, atime = get_file_times(filepath)
    result['创建时间'] = ctime or 'N/A'
    result['修改时间'] = mtime or 'N/A'
    result['访问时间'] = atime or 'N/A'

    # MD5（可选）
    if calc_md5:
        result['MD5'] = calculate_md5(filepath) or 'N/A'

    # 文本类：提取文字长度
    if not fast_mode and not skip_text and ext.lower() in text_extensions:
        # .doc 开关关闭 → 跳过
        if ext.lower() == '.doc' and skip_doc:
            result['字符数'] = '已关闭doc识别'
            result['字符数(不含空白)'] = '已关闭doc识别'
            result['行数'] = '已关闭doc识别'
            result['字数'] = '已关闭doc识别'
            _record('doc_skip', '用户关闭doc识别开关')
        else:
            # 纯文本格式超过 10MB 标记为过大
            simple_text = ext.lower() in {'.txt', '.csv', '.log', '.json', '.xml',
                                           '.html', '.htm', '.md', '.ini', '.cfg',
                                           '.conf', '.yaml', '.yml', '.toml'}
            if simple_text and file_size >= TEXT_READ_LIMIT:
                result['字符数'] = '文件过大未统计'
                result['字符数(不含空白)'] = '文件过大未统计'
                result['行数'] = '文件过大未统计'
                result['字数'] = '文件过大未统计'
                _record('text_oversize', f'文件{file_size}字节超过{TEXT_READ_LIMIT}')
            else:
                text_content = None
                extractor = TEXT_EXTRACTORS.get(ext.lower())
                if extractor and file_size < MAX_FILE_READ_SIZE:
                    text_content = extractor(filepath)

                if text_content is not None:
                    # DOCX/DOC: 段落分隔符不算入字符数（与 WPS 口径一致）
                    if ext.lower() in ('.docx', '.doc'):
                        char_count = len(text_content) - text_content.count('\n') - text_content.count('\r')
                    else:
                        char_count = len(text_content)
                    char_no_space = len(re.sub(r'\s+', '', text_content))
                    # 行数：DOC 用 \r 分段，其他用 \n
                    if ext.lower() == '.doc':
                        line_count = text_content.count('\r') + 1
                    else:
                        line_count = text_content.count('\n') + 1
                    # 字数 ≈ 不含空白 - ASCII标点（与 WPS 字数口径对齐，差<0.1%）
                    word_count = char_no_space - len(re.findall(r'[!-/:-@\[-`{-~]', text_content))
                    result['字符数'] = char_count
                    result['字符数(不含空白)'] = char_no_space
                    result['行数'] = line_count
                    result['字数'] = word_count
                    _record('text_ok', f'{char_count}chars {word_count}words')
                else:
                    if ext.lower() == '.doc':
                        try:
                            from office_oxide import extract_text
                            msg = '.doc提取失败'
                        except ImportError:
                            if _COM_APPS:
                                msg = '该文件无法打开'  # 装了 Word 但打不开
                            else:
                                msg = '需安装Word/office-oxide'
                    elif ext.lower() == '.ppt':
                        msg = '需安装PPT或转pptx' if _COM_PPT else '需安装PPT'
                    else:
                        msg = '无法读取'
                    result['字符数'] = msg
                    result['字符数(不含空白)'] = msg
                    result['行数'] = msg
                    result['字数'] = msg
                    _record('text_fail', msg)

    # 视频类：提取视频时长
    if not fast_mode and not skip_duration and ext.lower() in video_extensions:
        duration_sec = get_video_duration(filepath)
        if duration_sec is not None:
            result['视频时长(秒)'] = round(duration_sec, 2)
            result['视频时长'] = format_duration(duration_sec)
            result['时长(分钟)'] = round(duration_sec / 60, 2)
            _record('duration_ok', f'video {duration_sec:.1f}s')
        else:
            result['视频时长(秒)'] = '无法获取'
            result['视频时长'] = '无法获取'
            _record('duration_fail', '视频时长提取失败')

    # 音频类：提取音频时长
    if not fast_mode and not skip_duration and audio_extensions and ext.lower() in audio_extensions:
        duration_sec = get_video_duration(filepath)
        if duration_sec is not None:
            result['音频时长(秒)'] = round(duration_sec, 2)
            result['音频时长'] = format_duration(duration_sec)
            result['时长(分钟)'] = round(duration_sec / 60, 2)
            _record('duration_ok', f'audio {duration_sec:.1f}s')
        else:
            result['音频时长(秒)'] = '无法获取'
            result['音频时长'] = '无法获取'
            _record('duration_fail', '音频时长提取失败')

    return result


def save_results(results: List[Dict[str, Any]], output_path: str,
                 output_format: str = None):
    """保存结果到文件"""
    if not results:
        print('[警告]  没有结果可保存。')
        return

    # 自动检测格式
    if output_format is None:
        ext = os.path.splitext(output_path)[1].lower()
        output_format = ext.lstrip('.')

    output_format = output_format.lower()

    if output_format == 'csv':
        _save_csv(results, output_path)
    elif output_format == 'json':
        _save_json(results, output_path)
    elif output_format in ('txt', 'text'):
        _save_text(results, output_path)
    elif output_format in ('xlsx', 'xls', 'excel'):
        _save_excel(results, output_path)
    else:
        # 默认用 CSV
        _save_csv(results, output_path)

    print(f'[保存] 结果已保存到: {output_path}')


def _ensure_output_dir(filepath: str):
    """确保输出目录存在"""
    dirname = os.path.dirname(filepath)
    if dirname and not os.path.exists(dirname):
        os.makedirs(dirname, exist_ok=True)


def _save_csv(results: List[Dict[str, Any]], output_path: str):
    """保存为 CSV 格式"""
    _ensure_output_dir(output_path)
    if not results:
        return

    # 收集所有可能的字段名（保持顺序）
    all_keys = []
    seen = set()
    for r in results:
        for k in r.keys():
            if k not in seen:
                all_keys.append(k)
                seen.add(k)

    # 将 '文件名' 和 '文件路径' 放在最前面
    priority_keys = ['文件名', '文件路径', '扩展名', '文件大小', '文件大小(字节)',
                     '创建时间', '修改时间', '访问时间']
    ordered_keys = []
    for pk in priority_keys:
        if pk in seen:
            ordered_keys.append(pk)
            seen.discard(pk)
    ordered_keys.extend([k for k in all_keys if k in seen])

    with open(output_path, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=ordered_keys, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(results)


def _save_json(results: List[Dict[str, Any]], output_path: str):
    """保存为 JSON 格式"""
    _ensure_output_dir(output_path)
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=2)


def _save_text(results: List[Dict[str, Any]], output_path: str):
    """保存为可读文本格式"""
    _ensure_output_dir(output_path)
    with open(output_path, 'w', encoding='utf-8') as f:
        for i, item in enumerate(results, 1):
            f.write(f"{'='*70}\n")
            f.write(f"文件 #{i}\n")
            f.write(f"{'='*70}\n")
            for key, value in item.items():
                f.write(f"  {key}: {value}\n")
            f.write('\n')


def _save_excel(results: List[Dict[str, Any]], output_path: str):
    """保存为 Excel 格式"""
    _ensure_output_dir(output_path)
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment

        wb = Workbook()
        ws = wb.active
        ws.title = '文件统计'

        if not results:
            wb.save(output_path)
            return

        # 收集所有字段
        all_keys = []
        seen = set()
        for r in results:
            for k in r.keys():
                if k not in seen:
                    all_keys.append(k)
                    seen.add(k)

        # 优先级排序
        priority_keys = ['文件名', '文件路径', '扩展名', '文件大小', '文件大小(字节)',
                         '创建时间', '修改时间', '访问时间']
        ordered_keys = []
        for pk in priority_keys:
            if pk in seen:
                ordered_keys.append(pk)
                seen.discard(pk)
        ordered_keys.extend([k for k in all_keys if k in seen])

        # 写表头
        header_font = Font(bold=True, size=11)
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        header_font_white = Font(bold=True, size=11, color='FFFFFF')

        for col, key in enumerate(ordered_keys, 1):
            cell = ws.cell(row=1, column=col, value=key)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')

        # 写数据
        for row, item in enumerate(results, 2):
            for col, key in enumerate(ordered_keys, 1):
                value = item.get(key, '')
                ws.cell(row=row, column=col, value=value)

        # 自动调整列宽
        for col in range(1, len(ordered_keys) + 1):
            max_width = 0
            for row in range(1, len(results) + 2):
                cell_value = str(ws.cell(row=row, column=col).value or '')
                # 中文字符算 2 个宽度
                width = sum(2 if ord(c) > 127 else 1 for c in cell_value)
                max_width = max(max_width, width)
            ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = min(max_width + 4, 60)

        # 冻结首行
        ws.freeze_panes = 'A2'

        wb.save(output_path)
    except ImportError:
        print('[警告]  openpyxl 未安装，回退到 CSV 格式...')
        csv_path = output_path.rsplit('.', 1)[0] + '.csv'
        _save_csv(results, csv_path)



def print_summary(results: List[Dict[str, Any]]):
    """打印统计摘要"""
    if not results:
        return

    total = len(results)

    # 按扩展名统计
    ext_counts = {}
    ext_sizes = {}
    for r in results:
        ext = r.get('扩展名', 'unknown')
        ext_counts[ext] = ext_counts.get(ext, 0) + 1
        size = r.get('文件大小(字节)', 0)
        if isinstance(size, (int, float)):
            ext_sizes[ext] = ext_sizes.get(ext, 0) + size

    # 文本类统计
    text_files = [r for r in results if '字符数' in r and isinstance(r.get('字符数'), int)]
    total_chars = sum(r['字符数'] for r in text_files)

    # 视频类统计
    video_files = [r for r in results if '视频时长(秒)' in r and isinstance(r.get('视频时长(秒)'), (int, float))]
    total_duration = sum(r['视频时长(秒)'] for r in video_files)

    print()
    print('=' * 60)
    print('[摘要] 统计摘要')
    print('=' * 60)
    print(f'  总文件数:     {total}')
    print(f'  文本类文件:   {len(text_files)} 个')
    if text_files:
        print(f'  总字符数:     {total_chars:,}')
    print(f'  视频类文件:   {len(video_files)} 个')
    if video_files:
        print(f'  总视频时长:   {format_duration(total_duration)}')
    print()

    print('  按类型分布:')
    for ext in sorted(ext_counts.keys()):
        count = ext_counts[ext]
        total_size = ext_sizes.get(ext, 0)
        if isinstance(total_size, (int, float)):
            size_str = format_file_size(total_size)
        else:
            size_str = 'N/A'
        print(f'    {ext:10s} {count:6d} 个  总计 {size_str}')
    print('=' * 60)


# ============================================================================
# 命令行接口
# ============================================================================



# ============================================================================
# 主扫描器
# ============================================================================

class FileScanner:
    """文件扫描器主类"""

    def __init__(self, root_path: str, extensions: Optional[List[str]] = None,
                 calc_md5: bool = False, recursive: bool = True,
                 max_depth: int = -1, threads: int = 4,
                 exclude_dirs: Optional[List[str]] = None,
                 exclude_files: Optional[List[str]] = None,
                 min_size: int = 0, max_size: int = -1,
                 fast_mode: bool = False,
                 skip_text: bool = False,
                 skip_duration: bool = False,
                 skip_doc: bool = False,
                 progress_callback: Any = None):
        """
        初始化扫描器

        Args:
            root_path: 要扫描的根目录
            extensions: 要扫描的文件扩展名列表（如 ['txt', 'pdf', 'mp4']），None 表示全部
            calc_md5: 是否计算 MD5
            recursive: 是否递归扫描子目录
            max_depth: 最大递归深度，-1 表示无限制
            threads: 并发线程数
            exclude_dirs: 要排除的目录名列表
            exclude_files: 要排除的文件名模式列表
            min_size: 最小文件大小（字节）
            max_size: 最大文件大小（字节），-1 表示无限制
            fast_mode: 快速模式，仅收集文件元数据，跳过内容提取（字符数/视频时长）
            progress_callback: 进度回调函数 callback(stage, current, total, message)
        """
        self.root_path = os.path.abspath(root_path)
        if not os.path.exists(self.root_path):
            raise FileNotFoundError(f'目录不存在: {self.root_path}')
        if not os.path.isdir(self.root_path):
            raise NotADirectoryError(f'不是目录: {self.root_path}')
        self.calc_md5 = calc_md5
        self.recursive = recursive
        self.max_depth = max_depth
        self.threads = threads
        self.fast_mode = fast_mode
        self.skip_text = skip_text
        self.skip_duration = skip_duration
        self.skip_doc = skip_doc
        self.exclude_dirs = set(exclude_dirs or [])
        self.exclude_files = exclude_files or []
        self.min_size = min_size
        self.max_size = max_size
        self.progress_callback = progress_callback

        # 添加常见的无关目录
        self.exclude_dirs.update({
            '$RECYCLE.BIN', 'System Volume Information', 'RECYCLER',
            '__pycache__', '.git', '.svn', '.hg', 'node_modules',
            'Windows', 'Program Files', 'Program Files (x86)',
            'ProgramData', 'AppData',
        })

        # 确定要扫描的扩展名
        if extensions:
            self.extensions = {f'.{e.lstrip(".").lower()}' for e in extensions}
        else:
            # 默认：文本 + 视频 + 音频
            self.extensions = TEXT_EXTENSIONS | VIDEO_EXTENSIONS | AUDIO_EXTENSIONS

        # 分类扩展名
        self.text_extensions = self.extensions & TEXT_EXTENSIONS
        self.video_extensions = self.extensions & VIDEO_EXTENSIONS
        self.audio_extensions = self.extensions & AUDIO_EXTENSIONS

        # 统计信息
        self.total_files = 0
        self.processed_files = 0
        self.skipped_files = 0
        self.error_files = 0

    def _should_exclude_dir(self, dirname: str) -> bool:
        """判断是否应排除该目录"""
        return dirname in self.exclude_dirs

    def _should_exclude_file(self, filename: str) -> bool:
        """判断是否应排除该文件"""
        if not self.exclude_files:
            return False
        for pattern in self.exclude_files:
            if pattern in filename:
                return True
        return False

    def _should_include_file(self, filepath: str, ext: str) -> bool:
        """判断文件是否应该被包含"""
        # 检查扩展名
        if ext.lower() not in self.extensions:
            return False

        # 检查排除模式
        if self._should_exclude_file(os.path.basename(filepath)):
            return False

        # 检查文件大小
        try:
            size = os.path.getsize(filepath)
            if size < self.min_size:
                return False
            if self.max_size > 0 and size > self.max_size:
                return False
        except Exception:
            return False

        return True

    def _collect_files(self) -> List[Tuple[str, str]]:
        """收集所有需要处理的文件"""
        files = []
        print(f'[搜索] 正在扫描目录: {self.root_path}')
        print(f'   目标类型: {", ".join(sorted(self.extensions))}')
        print()

        start_time = time.time()
        last_report_time = start_time
        found_count = 0

        for root, dirs, filenames in os.walk(self.root_path):
            # 计算当前深度
            depth = root.replace(self.root_path, '').count(os.sep)
            if self.max_depth >= 0 and depth > self.max_depth:
                dirs.clear()
                continue

            # 排除目录
            dirs[:] = [d for d in dirs if not self._should_exclude_dir(d)]

            for filename in filenames:
                ext = os.path.splitext(filename)[1]
                filepath = os.path.join(root, filename)

                if self._should_include_file(filepath, ext):
                    files.append((filepath, ext))
                    found_count += 1

                self.total_files += 1

            # 每 2 秒报告一次进度（如果安装了 tqdm 则使用 tqdm）
            current_time = time.time()
            if current_time - last_report_time > 0.5:
                elapsed = current_time - start_time
                if self.progress_callback:
                    self.progress_callback('scanning', found_count, 0,
                                           f'已扫描 {self.total_files} 个文件，找到 {found_count} 个目标文件')
                else:
                    print(f'\r   已扫描 {self.total_files} 个文件，找到 {found_count} 个目标文件 '
                          f'(耗时 {elapsed:.0f}s)', end='', flush=True)
                last_report_time = current_time

        # 慢文件排最后（.doc 走 COM 需 6-8s/个），进度条更真实
        slow_exts = {'.doc', '.ppt'}
        files.sort(key=lambda x: (x[1].lower() in slow_exts, x[0]))

        elapsed = time.time() - start_time
        print(f'\r   扫描完成: 共 {self.total_files} 个文件，找到 {found_count} 个目标文件 '
              f'(耗时 {elapsed:.1f}s)')
        print()
        return files

    def scan(self, cancel_event=None, result_callback=None) -> List[Dict[str, Any]]:
        """执行扫描。result_callback(dict) 逐文件回调；cancel_event 可中止"""
        files_to_process = self._collect_files()

        if not files_to_process:
            if not self.progress_callback:
                print('[警告]  没有找到匹配的文件。')
            return []

        if cancel_event and cancel_event.is_set():
            return []

        total = len(files_to_process)
        is_gui = self.progress_callback is not None
        if is_gui:
            self.progress_callback('processing', 0, total, f'开始处理 {total} 个文件...')
        else:
            print(f'[统计] 开始处理 {total} 个文件 (使用 {self.threads} 个线程)...')
            print()

        results = []
        processed = 0
        errors = 0
        start_time = time.time()
        last_progress_time = start_time

        with ThreadPoolExecutor(max_workers=self.threads) as executor:
            future_to_file = {
                executor.submit(
                    process_single_file,
                    filepath, ext, self.calc_md5,
                    self.text_extensions, self.video_extensions,
                    self.audio_extensions,
                    self.fast_mode,
                    self.skip_text,
                    self.skip_duration,
                    self.skip_doc
                ): filepath
                for filepath, ext in files_to_process
            }

            for future in as_completed(future_to_file):
                if cancel_event and cancel_event.is_set():
                    executor.shutdown(wait=False, cancel_futures=True)
                    break
                filepath = future_to_file[future]
                processed += 1
                try:
                    result = future.result(timeout=120)
                except TimeoutError:
                    if not is_gui:
                        print(f'[警告]  超时: {filepath}')
                    result = {'文件名': os.path.basename(filepath), '文件路径': filepath, '错误': '处理超时'}
                    errors += 1
                except Exception as e:
                    if not is_gui:
                        print(f'[错误] 错误: {filepath} - {e}')
                    result = {'文件名': os.path.basename(filepath), '文件路径': filepath, '错误': str(e)}
                    errors += 1

                results.append(result)
                if result_callback:
                    result_callback(result)

                # 进度限流
                now = time.time()
                if processed % 100 == 0 or processed == total or now - last_progress_time > 2:
                    elapsed = now - start_time
                    rate = processed / elapsed if elapsed > 0 else 0
                    eta = (total - processed) / rate if rate > 0 else 0
                    if is_gui:
                        self.progress_callback('processing', processed, total,
                                               f'{processed}/{total}  速度: {rate:.1f}/s  剩余: {eta:.0f}s')
                    else:
                        print(f'\r   进度: {processed}/{total} '
                              f'({processed*100//total}%) '
                              f'速度: {rate:.1f} 文件/秒 '
                              f'预计剩余: {eta:.0f}s  '
                              f'错误: {errors}',
                              end='', flush=True)
                    last_progress_time = now

        elapsed = time.time() - start_time
        if is_gui:
            self.progress_callback('complete', total, total,
                                   f'完成! {total} 个文件 (耗时 {elapsed:.1f}s)')
        else:
            print(f'\n\n[完成] 处理完成! 共 {total} 个文件，成功 {total - errors} 个，'
                  f'失败 {errors} 个 (总耗时 {elapsed:.1f}s)')
            print()

        self.processed_files = total
        self.error_files = errors
        return results




def main():
    parser = argparse.ArgumentParser(
        description='文件统计工具 - 扫描文件夹，统计文件元数据',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 扫描当前目录下所有 txt 和 pdf 文件
  python file_scanner.py . --types txt pdf

  # 扫描 D 盘视频文件，包含 MD5
  python file_scanner.py D:\\ --types mp4 mkv avi --md5 --output videos.csv

  # 扫描文档文件夹，输出 Excel 格式，使用 8 线程
  python file_scanner.py "C:\\Users\\MyDocs" --types txt doc docx pdf --output result.xlsx --threads 8

  # 扫描整个硬盘，排除某些目录，仅统计大于 1KB 的文件
  python file_scanner.py C:\\ --min-size 1024 --exclude-dirs node_modules .git temp
        """
    )

    parser.add_argument('path', help='要扫描的目录路径')
    parser.add_argument('--types', '-t', nargs='+',
                        help='文件扩展名（不含点号），如: txt pdf docx mp4。不指定则包含所有支持的类型')
    parser.add_argument('--output', '-o', default='file_scan_result.csv',
                        help='输出文件路径 (支持 .csv, .json, .txt, .xlsx)。默认: file_scan_result.csv')
    parser.add_argument('--md5', action='store_true', default=False,
                        help='计算文件 MD5 哈希值（较耗时）')
    parser.add_argument('--threads', '-w', type=int, default=8,
                        help='并发线程数 (默认: 8)')
    parser.add_argument('--no-recursive', action='store_true', default=False,
                        help='不递归扫描子目录')
    parser.add_argument('--max-depth', type=int, default=-1,
                        help='最大递归深度 (默认: 无限制)')
    parser.add_argument('--min-size', type=int, default=0,
                        help='最小文件大小 (字节)，默认: 0')
    parser.add_argument('--max-size', type=int, default=-1,
                        help='最大文件大小 (字节)，默认: 无限制')
    parser.add_argument('--exclude-dirs', nargs='*', default=[],
                        help='要排除的目录名')
    parser.add_argument('--exclude-files', nargs='*', default=[],
                        help='要排除的文件名关键字')
    parser.add_argument('--text-only', action='store_true', default=False,
                        help='仅扫描文本类文件')
    parser.add_argument('--video-only', action='store_true', default=False,
                        help='仅扫描视频类文件')
    parser.add_argument('--summary-only', action='store_true', default=False,
                        help='仅打印摘要，不保存详细结果')
    parser.add_argument('--fast', action='store_true', default=False,
                        help='快速模式：仅收集文件元数据（文件名/路径/大小/时间/MD5），'
                             '跳过文本内容提取和视频时长获取')
    parser.add_argument('--log', default=None,
                        help='日志文件路径（记录每个文件的处理详情）')
    parser.add_argument('--list-types', action='store_true', default=False,
                        help='列出所有支持的文件类型')

    args = parser.parse_args()

    # 配置日志
    if args.log:
        fh = logging.FileHandler(args.log, encoding='utf-8')
        fh.setFormatter(logging.Formatter('%(asctime)s %(message)s'))
        log.addHandler(fh)
        log.setLevel(logging.DEBUG)
        log.info('FileScanner started')

    # 列出支持的类型
    if args.list_types:
        print('支持的文本类型:')
        for ext in sorted(TEXT_EXTENSIONS):
            print(f'  {ext}')
        print()
        print('支持的视频类型:')
        for ext in sorted(VIDEO_EXTENSIONS):
            print(f'  {ext}')
        return

    # 检查路径
    if not os.path.exists(args.path):
        print(f'[错误] 错误: 路径不存在 - {args.path}')
        sys.exit(1)

    # 确定扩展名
    extensions = None
    if args.text_only:
        extensions = [e.lstrip('.') for e in TEXT_EXTENSIONS]
    elif args.video_only:
        extensions = [e.lstrip('.') for e in VIDEO_EXTENSIONS]
    elif args.types:
        extensions = args.types

    # 创建扫描器
    scanner = FileScanner(
        root_path=args.path,
        extensions=extensions,
        calc_md5=args.md5,
        recursive=not args.no_recursive,
        max_depth=args.max_depth,
        threads=args.threads,
        exclude_dirs=args.exclude_dirs,
        exclude_files=args.exclude_files,
        min_size=args.min_size,
        max_size=args.max_size,
        fast_mode=args.fast,
        skip_text=args.skip_text if hasattr(args,'skip_text') else False,
        skip_duration=args.skip_duration if hasattr(args,'skip_duration') else False,
    )

    # 执行扫描
    results = scanner.scan()

    if not results:
        return

    # 打印摘要
    print_summary(results)

    # 保存结果
    if not args.summary_only:
        save_results(results, args.output)


if __name__ == '__main__':
    main()
