@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
title Form 3 Routine Report - 內網網頁服務 (Port 8768)

if not exist ".venv\Scripts\python.exe" (
  echo 正在建立 Python 虛擬環境...
  py -3.12 -m venv .venv 2>nul || py -3.14 -m venv .venv 2>nul || py -3.13 -m venv .venv 2>nul || py -3 -m venv .venv || python -m venv .venv
)

echo 正在確認套件...
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt

REM 搭配 intranet-portal v2（Port 80 單一入口反向代理）時，預設僅監聽本機 127.0.0.1:8768，
REM 避免同事繞過統籌頁帳號與權限鎖直接連線。如需獨立開放內網測試，可改設 HOST=0.0.0.0。
if "%HOST%"=="" set HOST=127.0.0.1
if "%PORT%"=="" set PORT=8768
if "%PORTAL_INTERNAL_URL%"=="" set PORTAL_INTERNAL_URL=http://127.0.0.1:80
REM 與統籌頁共用統一資料目錄（讀取 portal_secret.key 以驗證 SSO、輸出位置與任務日誌）：
if "%INTRANET_DATA_DIR%"=="" if exist "C:\IntranetData\portal_secret.key" set "INTRANET_DATA_DIR=C:\IntranetData"
if "%INTRANET_DATA_DIR%"=="" if exist "..\intranet-portal\portal_data\portal_secret.key" set "INTRANET_DATA_DIR=%~dp0..\intranet-portal\portal_data"

echo.
echo 正在啟動「Form 3 Routine Report」內網網頁服務（%HOST%:%PORT%，請保持此視窗開啟）...
echo.
".venv\Scripts\python.exe" web_app.py
pause
