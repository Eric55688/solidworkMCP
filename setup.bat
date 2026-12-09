@echo off
chcp 65001 >nul
cd /d %~dp0
echo [1/2] 建立虛擬環境 .venv ...
py -3 -m venv .venv || python -m venv .venv
echo [2/2] 安裝套件 ...
.venv\Scripts\python.exe -m pip install --upgrade pip
.venv\Scripts\python.exe -m pip install -r requirements.txt
echo.
echo 完成！用 VS Code 開啟這個資料夾即可使用。
pause
