@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

:: WordFormulaPro - 快速启动脚本
:: 功能：自动检测环境、安装依赖并启动转换器

title WordFormulaPro - 专业公式转换器

echo.
echo ========================================
echo  WordFormulaPro 专业版
echo  (支持 LaTeX/MathML/UnicodeMath)
echo ========================================
echo.

:: ==========================================
:: 1. 智能检测 Python 环境
:: ==========================================
echo 🔍 正在检测 Python 环境...
set "PYTHON_CMD="

:: 方法 A: 检查系统 PATH
where python >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_CMD=python"
    goto :PYTHON_FOUND
)

:: 方法 B: 检查 py launcher
py --version >nul 2>&1
if not errorlevel 1 (
    set "PYTHON_CMD=py"
    goto :PYTHON_FOUND
)

:: 方法 C: 暴力搜索常见安装路径
echo ⚠️  系统 PATH 中未找到 Python，正在搜索常见目录...
set "SEARCH_PATHS=%USERPROFILE%\miniconda3;%USERPROFILE%\anaconda3;%LOCALAPPDATA%\Programs\Python\Python3*;C:\ProgramData\miniconda3;C:\ProgramData\anaconda3;C:\Anaconda3;C:\Miniconda3;C:\Python3*"

for %%p in ("%SEARCH_PATHS:;=" "%") do (
    if exist "%%~p\python.exe" (
        set "PYTHON_CMD=%%~p\python.exe"
        goto :PYTHON_FOUND
    )
)

:: 未找到 Python
echo.
echo ❌ 错误：未找到 Python 环境
echo.
echo 💡 解决方案：
echo    1. 请安装 Python (推荐 3.8+)
echo       下载地址：https://www.python.org/downloads/
echo    2. 安装时请勾选 "Add Python to PATH"
echo.
pause
exit /b 1

:PYTHON_FOUND
echo ✅ 已找到 Python: !PYTHON_CMD!

:: ==========================================
:: 2. 自动检查并安装依赖
:: ==========================================
if exist "%~dp0requirements.txt" (
    echo.
    echo 📦 正在检查依赖库...
    "%PYTHON_CMD%" -m pip install -r "%~dp0requirements.txt" --disable-pip-version-check
    if errorlevel 1 (
        echo.
        echo ⚠️  依赖安装可能出现问题，尝试继续运行...
    ) else (
        echo ✅ 依赖检查通过
    )
)

:: ==========================================
:: 3. 准备文件路径
:: ==========================================
set "INPUT_FILE=%~1"

if "%INPUT_FILE%"=="" (
    echo.
    echo 💡 提示：可以直接拖拽 Word 文档到此脚本图标上
    echo.
    set /p "INPUT_FILE=📂 请输入 Word 文档路径: "
)

:: 去除引号
set "INPUT_FILE=%INPUT_FILE:"=%"

:: 检查文件是否存在
if not exist "%INPUT_FILE%" (
    echo.
    echo ❌ 错误：文件不存在
    echo 路径：%INPUT_FILE%
    pause
    exit /b 1
)

:: 检查是否为 docx 文件
if /i not "%INPUT_FILE:~-5%"==".docx" (
    echo.
    echo ❌ 错误：只支持 .docx 格式的 Word 文档
    echo 当前文件：%INPUT_FILE%
    pause
    exit /b 1
)

:: 生成输出文件路径
for %%F in ("%INPUT_FILE%") do (
    set "FILE_DIR=%%~dpF"
    set "FILE_NAME=%%~nF"
    set "FILE_EXT=%%~xF"
)
set "OUTPUT_FILE=%FILE_DIR%%FILE_NAME%_converted%FILE_EXT%"

:: ==========================================
:: 4. 启动主程序
:: ==========================================
echo.
echo 🚀 正在启动转换引擎...
echo.

set "PYTHONIOENCODING=utf-8"
"%PYTHON_CMD%" "%~dp0main.py" "%INPUT_FILE%" -o "%OUTPUT_FILE%" --auto-install

if errorlevel 1 (
    echo.
    echo ❌ 程序运行出错！
    pause
    exit /b 1
)

echo.
echo ========================================
echo ✅ 所有任务已完成
echo ========================================
echo.
pause
