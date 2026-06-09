$ErrorActionPreference = "SilentlyContinue"

$ProjectDir = "D:\AI-Codex\invoice_auto"
$PidFile = Join-Path $ProjectDir "download_monitor.pid"
$LogFile = Join-Path $ProjectDir "download_monitor.log"

function Write-MonitorLog($Message) {
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Message
    Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
}

if (Test-Path -LiteralPath $PidFile) {
    $pidText = Get-Content -LiteralPath $PidFile -Raw
    $monitorPid = 0
    if ([int]::TryParse($pidText.Trim(), [ref]$monitorPid)) {
        $process = Get-Process -Id $monitorPid -ErrorAction SilentlyContinue
        if ($process) {
            Write-MonitorLog "Download monitor already running. PID: $monitorPid"
            exit 0
        }
    }
    Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
}

Start-Process -FilePath "python" -ArgumentList "monitor_downloads.py" -WorkingDirectory $ProjectDir -WindowStyle Hidden
Write-MonitorLog "Download monitor auto-start requested."
