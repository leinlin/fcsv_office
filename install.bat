@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

:: ══════════════════════════════════════════════════════════════════════════════
:: FcsvHandler 安装程序
:: ══════════════════════════════════════════════════════════════════════════════

echo ============================================================
echo FcsvHandler 安装程序
echo ============================================================
echo.

:: 设置脚本目录
set "SCRIPT_DIR=%~dp0"
if "%SCRIPT_DIR:~-1%"=="\" set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"

:: 查找 LibreOffice 安装路径
set "LO_PATH="

:: 方式1: 从注册表 UNO\InstallPath 查找
for /f "tokens=2*" %%a in ('reg query "HKLM\SOFTWARE\LibreOffice\UNO\InstallPath" /ve 2^>nul') do (
    if exist "%%b" (
        set "LO_PATH=%%b"
        goto :found_lo
    )
)

:: 方式2: 从注册表 Path 查找
for /f "tokens=2*" %%a in ('reg query "HKLM\SOFTWARE\LibreOffice" /v Path 2^>nul ^| findstr /i "Path.*REG"') do (
    if exist "%%b\.." (
        for %%x in ("%%b\..") do set "LO_PATH=%%~fx"
        goto :found_lo
    )
)

:: 方式3: 默认路径
if exist "C:\Program Files\LibreOffice" set "LO_PATH=C:\Program Files\LibreOffice"
if exist "C:\Program Files (x86)\LibreOffice" set "LO_PATH=C:\Program Files (x86)\LibreOffice"

:found_lo
if not defined LO_PATH (
    echo 错误: 未找到 LibreOffice
    pause
    exit /b 1
)

echo LibreOffice: %LO_PATH%

:: 查找 python.exe
set "PYTHON_EXE="
if exist "%LO_PATH%\program\python.exe" (
    set "PYTHON_EXE=%LO_PATH%\program\python.exe"
) else if exist "%LO_PATH%\program\python-core\python.exe" (
    set "PYTHON_EXE=%LO_PATH%\program\python-core\python.exe"
) else (
    for /r "%LO_PATH%" %%f in (python.exe) do (
        set "PYTHON_EXE=%%f"
        goto :found_python
    )
)

:found_python
if not defined PYTHON_EXE (
    echo 错误: 未找到 LibreOffice 内置的 python.exe
    pause
    exit /b 1
)

echo Python: %PYTHON_EXE%
echo.

:: 安装 lxml
echo [1/2] 安装 lxml...
"%PYTHON_EXE%" -m pip install lxml --quiet 2>nul
if errorlevel 1 (
    echo       [warn] lxml 安装失败，可能已安装
) else (
    echo       lxml 已安装
)

:: 执行 install_macro.py
echo [2/2] 执行安装脚本...
"%PYTHON_EXE%" "%SCRIPT_DIR%\install_macro.py"

echo.
pause
