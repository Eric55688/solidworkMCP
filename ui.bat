@echo off
chcp 65001 >nul
cd /d %~dp0
if not exist .venv\Scripts\python.exe (
    echo 找不到 .venv，請先雙擊 setup.bat
    pause
    exit /b 1
)
where claude >nul 2>nul || echo 注意：找不到 claude 指令，AI 指令要先安裝並登入 Claude Code。工具表單仍可使用。
echo 正在啟動 SOLIDWORKS 操作介面，瀏覽器會自動打開 http://127.0.0.1:8765
echo 用完直接關掉這個視窗即可。
.venv\Scripts\python.exe ui.py %*
if errorlevel 1 pause
