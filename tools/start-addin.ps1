# Ensure the local HTTPS server for the add-in is running.
# The Word add-in only loads while https://localhost:3000 is reachable;
# if the server is down Word shows "加载加载项时出错".
param([switch]$Restart)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$port = 3000

function Test-Port {
    param([int]$Port)
    return [bool](Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue)
}

if ($Restart) {
    Get-Process node -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and $_.Path -like "*node.exe"
    } | ForEach-Object {
        try { Stop-Process -Id $_.Id -Force -ErrorAction Stop } catch {}
    }
    Start-Sleep -Seconds 1
}

if (-not (Test-Port $port)) {
    Write-Host "Starting HTTPS server on port $port ..."
    Start-Process -FilePath "node" `
        -ArgumentList "tools/serve-https.mjs" `
        -WorkingDirectory $root `
        -WindowStyle Hidden
    Start-Sleep -Seconds 2
}

if (Test-Port $port) {
    Write-Host "LaTeX Suite server is running: https://localhost:$port/src/taskpane/index.html"
} else {
    Write-Error "Server did not start. Run 'node tools/serve-https.mjs' in $root to see the error."
}

Write-Host ""
Write-Host "If the Word pane still shows a load error: close Word, run"
Write-Host "  npx office-addin-debugging start manifest.xml desktop --app word --no-debug --dev-server-port 3000"
Write-Host "and reopen the add-in from 插入 > 我的加载项."
