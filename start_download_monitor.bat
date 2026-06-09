@echo off
chcp 65001 >nul
cd /d D:\AI-Codex\invoice_auto
powershell -NoProfile -ExecutionPolicy Bypass -File D:\AI-Codex\invoice_auto\start_download_monitor_once.ps1
echo.
pause
