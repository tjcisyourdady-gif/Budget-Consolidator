@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PYCMD="
py -3 --version >nul 2>&1
if %errorlevel%==0 (
    set "PYCMD=py -3"
) else (
    python --version >nul 2>&1
    if %errorlevel%==0 (
        set "PYCMD=python"
    )
)

if "%PYCMD%"=="" (
    echo [提示] 未检测到 Python 运行环境。
    echo 请先安装 Python 3.10 及以上版本（安装时请勾选 "Add python.exe to PATH"），
    echo 安装完成后重新双击本文件即可启动。
    pause
    exit /b 1
)

%PYCMD% -c "import openpyxl" >nul 2>&1
if not %errorlevel%==0 (
    echo 首次运行：正在自动安装依赖组件 openpyxl，请稍候...
    %PYCMD% -m pip install openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
    if not %errorlevel%==0 (
        echo [错误] 自动安装 openpyxl 失败，请检查网络连接后重试。
        pause
        exit /b 1
    )
)

echo 正在启动预算合并工具（浏览器将自动打开）...
%PYCMD% selector_ui.py "%~1"
pause
