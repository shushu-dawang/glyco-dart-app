@echo off
rem ============================================================
rem  用本机 Python 直接运行 src/ 里的源码，不经过 exe。
rem  改了 src/ 下的 .py 后跑这个，改动立刻生效，不用重新打包。
rem  谱库用程序版根目录的 db/glyco_ms.sqlite。
rem  首次使用先装依赖：python -m pip install -r src\web\requirements.txt
rem ============================================================
cd /d "%~dp0"
set "GLYCO_DB=%~dp0..\db\glyco_ms.sqlite"
title 多糖鉴别平台 - 源码运行

if defined GLYCO_PY (set "PY=%GLYCO_PY%") else (set "PY=python")
"%PY%" --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo   [失败] 找不到 Python。请先安装 Python 3.10+，
    echo          或把 GLYCO_PY 环境变量设成 python.exe 的全路径。
    echo.
    pause
    exit /b 1
)

echo.
echo   以源码方式运行（src/ 里的改动即时生效）
echo   谱库：%GLYCO_DB%
echo   首次运行若提示缺包，先执行：
echo     %PY% -m pip install -r "%~dp0web\requirements.txt"
echo.
"%PY%" web\launch.py
echo.
echo   服务已停止。
pause
