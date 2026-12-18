@echo off
chcp 65001 >nul
cd /d %~dp0
echo 正在檢查並更新 SOLIDWORKS MCP 伺服器 ...
echo （建議先關掉 VS Code，避免套件檔案被鎖住）
echo.
if exist .venv\Scripts\python.exe (
    .venv\Scripts\python.exe updater.py --deps %*
) else (
    echo 找不到 .venv，請先執行 setup.bat
)
echo.
pause
