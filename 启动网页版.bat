@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    where py >nul 2>&1
    if errorlevel 1 (
        python -m venv ".venv"
    ) else (
        py -3.12 -m venv ".venv"
    )
    if errorlevel 1 goto error
)
".venv\Scripts\python.exe" -c "from PIL import Image" >nul 2>&1
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto error
)
".venv\Scripts\python.exe" server.py --open %*
if errorlevel 1 goto error
exit /b 0
:error
echo 无法启动。请确认已安装 Python 3.12 并可通过 py 或 python 调用，首次安装依赖需要网络。
pause
exit /b 1
