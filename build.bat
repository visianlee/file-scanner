@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ============================================================
echo  文件统计工具 - Windows EXE 构建脚本
echo ============================================================
echo.
echo   [说明] 此脚本将 Python 脚本打包为独立 EXE
echo         无需安装 Python 即可在任意 Windows 电脑运行
echo.

REM ============================================================
REM 检查 Python
REM ============================================================
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未找到 Python，请先安装 Python 3.8+
    echo        下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

REM ============================================================
REM 选择版本
REM ============================================================
echo 请选择构建版本:
echo   [1] GUI 完整版 - 可视化界面，支持所有格式 (约 55MB)
echo   [2] GUI 精简版 - 可视化界面，仅 txt/docx/xlsx/视频 (约 30MB)
echo   [3] CLI 完整版 - 命令行版，支持所有格式 (约 50MB)
echo   [4] CLI 精简版 - 命令行版，仅核心功能 (约 15MB)
echo.
set /p BUILD_MODE="请输入选项 (1/2/3/4，默认 1): "
if "%BUILD_MODE%"=="" set BUILD_MODE=1

echo.

REM ============================================================
REM 安装依赖
REM ============================================================
echo [1/4] 安装依赖...

REM CLI 版本不需要 tkinter (自带)
if "%BUILD_MODE%"=="3" (
    pip install pyinstaller python-docx openpyxl PyPDF2 pdfplumber striprtf xlrd olefile odfpy
) else if "%BUILD_MODE%"=="4" (
    pip install pyinstaller olefile openpyxl
) else if "%BUILD_MODE%"=="2" (
    pip install pyinstaller python-docx openpyxl xlrd striprtf olefile odfpy
) else (
    pip install -r requirements.txt
)

if %errorlevel% neq 0 (
    echo [警告] 部分依赖安装失败，继续构建...
)

echo.

REM ============================================================
REM 清理
REM ============================================================
echo [2/4] 清理旧的构建文件...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist "*.spec" del /q "*.spec"

echo.

REM ============================================================
REM PyInstaller 构建
REM ============================================================
echo [3/4] 使用 PyInstaller 构建 EXE...

REM 确定入口文件
if "%BUILD_MODE%"=="1" set ENTRY=file_scanner_gui.py
if "%BUILD_MODE%"=="2" set ENTRY=file_scanner_gui.py
if "%BUILD_MODE%"=="3" set ENTRY=file_scanner.py
if "%BUILD_MODE%"=="4" set ENTRY=file_scanner.py

REM 基础配置
set PYI_OPTS=--onefile --console --clean --name "file-scanner"

REM GUI 版本使用 --noconsole (Windows 下不显示命令行黑窗)
if "%BUILD_MODE%"=="1" set PYI_OPTS=--onefile --windowed --clean --name "文件统计工具"
if "%BUILD_MODE%"=="2" set PYI_OPTS=--onefile --windowed --clean --name "文件统计工具"

REM 排除项（减小体积）
set PYI_OPTS=%PYI_OPTS% --exclude-module=matplotlib
set PYI_OPTS=%PYI_OPTS% --exclude-module=numpy
set PYI_OPTS=%PYI_OPTS% --exclude-module=cv2
set PYI_OPTS=%PYI_OPTS% --exclude-module=scipy
set PYI_OPTS=%PYI_OPTS% --exclude-module=pandas
set PYI_OPTS=%PYI_OPTS% --exclude-module=IPython
set PYI_OPTS=%PYI_OPTS% --exclude-module=setuptools
set PYI_OPTS=%PYI_OPTS% --exclude-module=pip

REM 精简版排除 PDF 库
if "%BUILD_MODE%"=="2" (
    set PYI_OPTS=%PYI_OPTS% --exclude-module=pdfplumber --exclude-module=pdfminer --exclude-module=PyPDF2
)
if "%BUILD_MODE%"=="4" (
    set PYI_OPTS=%PYI_OPTS% --exclude-module=pdfplumber --exclude-module=pdfminer --exclude-module=PyPDF2
    set PYI_OPTS=%PYI_OPTS% --exclude-module=docx --exclude-module=striprtf --exclude-module=odf
    set PYI_OPTS=%PYI_OPTS% --exclude-module=xlrd --exclude-module=openpyxl
)

REM 隐藏导入
set PYI_OPTS=%PYI_OPTS% --hidden-import=json --hidden-import=csv --hidden-import=html
set PYI_OPTS=%PYI_OPTS% --hidden-import=xml.etree.ElementTree --hidden-import=zipfile
set PYI_OPTS=%PYI_OPTS% --hidden-import=platform --hidden-import=subprocess
set PYI_OPTS=%PYI_OPTS% --hidden-import=concurrent.futures
set PYI_OPTS=%PYI_OPTS% --hidden-import=queue --hidden-import=threading

REM GUI 额外导入
if "%BUILD_MODE%"=="1" set PYI_OPTS=%PYI_OPTS% --hidden-import=tkinter --hidden-import=tkinter.ttk --hidden-import=tkinter.filedialog --hidden-import=tkinter.messagebox
if "%BUILD_MODE%"=="2" set PYI_OPTS=%PYI_OPTS% --hidden-import=tkinter --hidden-import=tkinter.ttk --hidden-import=tkinter.filedialog --hidden-import=tkinter.messagebox

REM 完整版额外导入
if "%BUILD_MODE%"=="1" (
    set PYI_OPTS=%PYI_OPTS% --hidden-import=docx --hidden-import=openpyxl
    set PYI_OPTS=%PYI_OPTS% --hidden-import=PyPDF2 --hidden-import=pdfplumber
    set PYI_OPTS=%PYI_OPTS% --hidden-import=striprtf --hidden-import=xlrd
    set PYI_OPTS=%PYI_OPTS% --hidden-import=odfpy --hidden-import=olefile
)
if "%BUILD_MODE%"=="3" (
    set PYI_OPTS=%PYI_OPTS% --hidden-import=docx --hidden-import=openpyxl
    set PYI_OPTS=%PYI_OPTS% --hidden-import=PyPDF2 --hidden-import=pdfplumber
    set PYI_OPTS=%PYI_OPTS% --hidden-import=striprtf --hidden-import=xlrd
    set PYI_OPTS=%PYI_OPTS% --hidden-import=odfpy --hidden-import=olefile
)

REM 合集：file_scanner 模块（GUI 引用 CLI 引擎）
if "%BUILD_MODE%"=="1" set PYI_OPTS=%PYI_OPTS% --add-data "file_scanner.py;."

REM 执行构建
echo 正在构建: %ENTRY%
pyinstaller %PYI_OPTS% %ENTRY%

echo.

REM ============================================================
REM 结果
REM ============================================================
if %errorlevel% equ 0 (
    echo [4/4] 构建成功!
    echo.
    if exist "dist\文件统计工具.exe" (
        for %%F in (dist\文件统计工具.exe) do set EXE_SIZE=%%~zF
        set /a EXE_SIZE_MB=!EXE_SIZE! / 1048576
        echo ============================================================
        echo  EXE 文件: dist\文件统计工具.exe
        echo  文件大小: !EXE_SIZE_MB! MB
        echo  类型:     GUI 可视化界面
        echo ============================================================
    ) else if exist "dist\file-scanner.exe" (
        for %%F in (dist\file-scanner.exe) do set EXE_SIZE=%%~zF
        set /a EXE_SIZE_MB=!EXE_SIZE! / 1048576
        echo ============================================================
        echo  EXE 文件: dist\file-scanner.exe
        echo  文件大小: !EXE_SIZE_MB! MB
        echo  类型:     命令行
        echo ============================================================
    )
    echo.
    echo 使用示例:
    echo   GUI: 直接双击 文件统计工具.exe
    echo   CLI: file-scanner.exe C:\Docs --types pdf docx
    echo.
    echo 提示: 可重命名为任意名称，复制到 U 盘在其他电脑直接运行
) else (
    echo [错误] 构建失败，请检查上方错误信息
    echo 常见问题:
    echo   1. 尝试以管理员身份运行
    echo   2. pip install --upgrade pyinstaller
    echo   3. 关闭杀毒软件后重试
)

pause
