@echo off
chcp 65001 >nul
cd /d D:\AI-Codex\invoice_auto

if exist "D:\AI-Codex\invoice_auto\.venv\Scripts\python.exe" (
  "D:\AI-Codex\invoice_auto\.venv\Scripts\python.exe" -m automation.taobao_download
) else (
  python -m automation.taobao_download
)

echo.
echo Log path: D:\AI-Codex\invoice_auto\logs\taobao_download_log.txt
echo Screenshot dir: D:\AI-Codex\invoice_auto\logs\screenshots
echo.
pause
