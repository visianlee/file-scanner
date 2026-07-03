#!/bin/bash
# ============================================================
#  文件统计工具 - Linux 构建脚本
# ============================================================

set -e

echo "============================================================"
echo " 文件统计工具 - Linux 可执行文件构建脚本"
echo "============================================================"
echo ""

# 检查 Python
if ! command -v python3 &> /dev/null; then
    echo "[错误] 未找到 Python3，请先安装 Python 3.8+"
    exit 1
fi

echo "[1/3] 安装依赖..."
pip3 install -r requirements.txt

echo ""
echo "[2/3] 清理旧的构建文件..."
rm -rf build dist *.spec

echo ""
echo "[3/3] 使用 PyInstaller 构建..."
pyinstaller --onefile \
    --name "file-scanner" \
    --console \
    --clean \
    --hidden-import=docx \
    --hidden-import=openpyxl \
    --hidden-import=PyPDF2 \
    --hidden-import=pdfplumber \
    --hidden-import=striprtf \
    --hidden-import=xlrd \
    --hidden-import=odfpy \
    --hidden-import=olefile \
    --hidden-import=json \
    --hidden-import=csv \
    --hidden-import=html \
    --hidden-import=xml \
    --hidden-import=zipfile \
    --exclude-module=tkinter \
    --exclude-module=matplotlib \
    --exclude-module=numpy \
    --exclude-module=PIL \
    --exclude-module=cv2 \
    file_scanner.py

if [ $? -eq 0 ]; then
    echo ""
    echo "============================================================"
    echo " 构建成功！"
    echo " 可执行文件位于: dist/file-scanner"
    echo "============================================================"
    echo ""
    echo "使用示例:"
    echo "   ./dist/file-scanner ~/Documents --types txt pdf docx"
    echo "   ./dist/file-scanner /mnt/d/Videos --types mp4 mkv --md5"
    echo "   ./dist/file-scanner . --text-only --output result.xlsx"
else
    echo ""
    echo "[错误] 构建失败，请检查上方错误信息"
    exit 1
fi
