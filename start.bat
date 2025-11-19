@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

:: Word LaTeX公式转换器 - 快速启动脚本
:: 功能：转换 $...$ 为公式对象，可选自动渲染为专业格式

title Word LaTeX公式转换器

echo.
echo ========================================
echo  Word LaTeX公式转换器
echo  (支持自动渲染为专业格式)
echo ========================================
echo.

:: 检查Python是否可用
set "PYTHON_CMD=python"

:: 1. 尝试直接运行 python
%PYTHON_CMD% --version >nul 2>&1
if not errorlevel 1 goto :PYTHON_FOUND

:: 2. 尝试查找 conda 环境中的 python
echo ⚠️  系统路径中未找到Python，尝试查找Conda...
for /d %%i in ("%USERPROFILE%\miniconda3" "%USERPROFILE%\anaconda3" "C:\ProgramData\miniconda3" "C:\ProgramData\anaconda3") do (
    if exist "%%~i\python.exe" (
        set "PYTHON_CMD=%%~i\python.exe"
        goto :PYTHON_FOUND
    )
)

:: 3. 均未找到，报错
echo ❌ 错误：未找到Python环境
echo 💡 请确保已安装Python并添加到环境变量，或安装了Conda
pause
exit /b 1

:PYTHON_FOUND

echo ✅ Python检测通过

:: 获取拖放的文件或手动输入
set "INPUT_FILE=%~1"

if "%INPUT_FILE%"=="" (
    echo 💡 提示：可以直接拖拽Word文档到此脚本
    echo.
    set /p "INPUT_FILE=📂 请输入Word文档路径: "
)

:: 去除引号
set "INPUT_FILE=%INPUT_FILE:"=%"

:: 检查文件是否存在
if not exist "%INPUT_FILE%" (
    echo ❌ 错误：文件不存在
    echo 路径：%INPUT_FILE%
    pause
    exit /b 1
)

:: 检查是否为docx文件
if /i not "%INPUT_FILE:~-5%"==".docx" (
    echo ❌ 错误：只支持 .docx 格式的Word文档
    echo 当前文件：%INPUT_FILE%
    pause
    exit /b 1
)

:: 生成输出文件路径（原文件名_converted.docx）
for %%F in ("%INPUT_FILE%") do (
    set "FILE_DIR=%%~dpF"
    set "FILE_NAME=%%~nF"
    set "FILE_EXT=%%~xF"
)
set "OUTPUT_FILE=%FILE_DIR%%FILE_NAME%_converted%FILE_EXT%"

echo.
echo 📄 输入文件: %INPUT_FILE%
echo 📄 输出文件: %OUTPUT_FILE%
echo.
echo 🚀 开始处理...
echo.

:: 运行Python脚本
set "PYTHONIOENCODING=utf-8"
%PYTHON_CMD% "%~dp0main.py" "%INPUT_FILE%" -o "%OUTPUT_FILE%" --auto-install

if errorlevel 1 (
    echo.
    echo ❌ 处理失败！
    pause
    exit /b 1
)

echo.
echo ========================================
echo ✅ 处理完成！
echo ========================================
echo.
echo � 提示：程序会询问是否自动渲染公式
echo    • 选择 y：自动打开Word并渲染为专业格式
echo    • 选择 n：只生成文档，稍后手动操作
echo.

pause
