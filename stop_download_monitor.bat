@echo off
chcp 65001 >nul
cd /d D:\AI-Codex\invoice_auto
if not exist download_monitor.pid (
  echo 未找到监听进程 PID 文件。
  pause
  exit /b 0
)
set /p MONITOR_PID=<download_monitor.pid
taskkill /PID %MONITOR_PID% /F
del download_monitor.pid
echo 已停止下载监听。
pause
