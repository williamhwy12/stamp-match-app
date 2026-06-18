@echo off
chcp 65001 >nul
title 智能盖章页匹配

echo.
echo    🔖 智能盖章页匹配
echo    ==================
echo.

REM ----- 检查 Python -----
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo    ❌ 未找到 Python，请先安装 Python 3
    echo    下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

REM ----- 安装依赖（首次运行）-----
echo    📦 检查运行环境...
pip install python-docx Pillow lxml PyMuPDF imagehash docx2pdf pytesseract -q 2>nul
echo    ✅ 环境就绪
echo.

REM ----- 提示 -----
echo    ⚠️ 需要安装 Tesseract-OCR（仅首次）
echo    下载: https://github.com/UB-Mannheim/tesseract/wiki
echo    安装时勾选「Chinese Simplified」语言包
echo.
echo    📄 请将盖章页 PDF 和 Word 文件夹准备好
echo.

REM ----- 输入参数 -----
set /p PDF_PATH=    盖章页 PDF 路径（或拖入文件）:
set /p WORD_DIR=    Word 文档文件夹路径（或拖入文件夹）:

REM 去掉路径两端的引号
set PDF_PATH=%PDF_PATH:"=%
set WORD_DIR=%WORD_DIR:"=%

if not exist "%PDF_PATH%" (
    echo    ❌ PDF 文件不存在
    pause
    exit /b 1
)
if not exist "%WORD_DIR%" (
    echo    ❌ Word 文件夹不存在
    pause
    exit /b 1
)

echo.
echo    🚀 开始匹配...
echo    ==================
echo.

python "%~dp0stamp_match.py" --pdf "%PDF_PATH%" --words "%WORD_DIR%"

echo.
echo    ✅ 完成！结果在 Word 文件夹旁边的「盖章页匹配结果」中
echo.

REM 打开结果文件夹
for %%F in ("%WORD_DIR%") do set PARENT_DIR=%%~dpF
set OUTPUT_DIR=%PARENT_DIR%盖章页匹配结果
if exist "%OUTPUT_DIR%" (
    start "" "%OUTPUT_DIR%"
)

pause
