@echo off
rem md-sheet launcher: 依存がなければインストールし、ローカルサーバーを起動
cd /d "%~dp0.."
python -c "import pymupdf, openpyxl" 2>nul || python -m pip install -r requirements.txt
if errorlevel 1 (
  echo Python と pip が必要です。https://python.org からインストールしてください。
  pause
  exit /b 1
)
start "" python -m md_sheet
timeout /t 2 /nobreak >nul
