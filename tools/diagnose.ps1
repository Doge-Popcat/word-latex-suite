# Diagnose Word LaTeX Suite installation problems.
$ErrorActionPreference = "SilentlyContinue"
Write-Host "== Word LaTeX Suite diagnostics =="

$key = "HKCU:\Software\Microsoft\Office\Word\Addins\WordLatexVsto"
if (Test-Path $key) {
    Write-Host "[ok] add-in registered"
    (Get-ItemProperty $key) | Select-Object FriendlyName, LoadBehavior, Manifest | Format-List
} else {
    Write-Host "[FAIL] add-in registry key missing"
}

if (Test-Path "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R") {
    Write-Host "[ok] VSTO runtime v4R present"
} else {
    Write-Host "[FAIL] VSTO runtime missing - install vstor_redist.exe"
}

$node = Get-Command node -ErrorAction SilentlyContinue
if ($node) { Write-Host "[ok] node: $($node.Source)" } else { Write-Host "[warn] node not in PATH" }

try {
    $r = Invoke-WebRequest -Uri "http://localhost:3001/src/taskpane/index.html" -UseBasicParsing -TimeoutSec 5
    Write-Host "[ok] pane server HTTP $($r.StatusCode)"
} catch {
    Write-Host "[FAIL] pane server not reachable on 3001"
}

$webview = Get-ItemProperty "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" -ErrorAction SilentlyContinue
if ($webview) { Write-Host "[ok] WebView2 runtime present" } else { Write-Host "[warn] WebView2 runtime not detected" }

$log = Join-Path $env:APPDATA "WordLatexVsto\addin.log"
if (Test-Path $log) {
    Write-Host ""
    Write-Host "== last log lines =="
    Get-Content $log -Tail 15
} else {
    Write-Host "[warn] no add-in log at $log"
}
