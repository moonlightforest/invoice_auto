@echo off
chcp 65001 >nul
cd /d D:\AI-Codex\invoice_auto
D:\AI-Codex\invoice_auto\.venv\Scripts\python.exe -m automation.test_browser_profile
echo.
pause
