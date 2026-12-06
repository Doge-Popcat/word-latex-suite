# Collect Word LaTeX Suite diagnostics into a text file on the Desktop.
$ErrorActionPreference = "SilentlyContinue"
$out = Join-Path ([Environment]::GetFolderPath("Desktop")) "WordLatexSuite-diag.txt"
function W($t) { Write-Host $t; [IO.File]::AppendAllText($out, [string]$t + [Environment]::NewLine, (New-Object Text.UTF8Encoding($false))) }

W ("== Word LaTeX Suite diagnostics " + (Get-Date) + " ==")

W "--- add-in registry ---"
$key = "HKCU:\Software\Microsoft\Office\Word\Addins\WordLatexVsto"
if (Test-Path $key) {
    $p = Get-ItemProperty $key
    W ("FriendlyName=" + $p.FriendlyName)
    W ("LoadBehavior=" + $p.LoadBehavior)
    W ("Manifest=" + $p.Manifest)
    $path = ($p.Manifest -replace '^file:///','' -replace '\|vstolocal$','') -replace '%20',' '
    W ("Manifest file exists=" + (Test-Path $path) + " path=" + $path)
} else { W "FAIL: add-in key missing" }

W "--- Office bitness ---"
$platform = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration").Platform
W ("ClickToRun Platform=" + $platform)
W ("Current process 64-bit=" + [Environment]::Is64BitProcess)

W "--- VSTO runtime ---"
foreach ($k in @(
  "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R",
  "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4",
  "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R",
  "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4")) {
    W ($k + " = " + (Test-Path $k))
}

W "--- .NET Framework ---"
$rel = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full").Release
W ("Release=" + $rel + " (528040+ means 4.8)")

W "--- certificate stores ---"
$cer = "C:\Users\Public\WordLatexSuite.cer"
foreach ($store in @("TrustedPublisher","Root")) {
    W ("--- $store ---")
    certutil -store $store 2>&1 | Select-String "WordLatexVsto|CN=" | Select-Object -First 5 | ForEach-Object { W $_ }
}

W "--- Word disabled items ---"
foreach ($v in @("16.0","15.0")) {
    $r = "HKCU:\Software\Microsoft\Office\$v\Word\Resiliency"
    if (Test-Path $r) { W ($r + " DisabledItems=" + ((Get-ItemProperty $r).DisabledItems -ne $null)) }
}

W "--- pane server ---"
try { W ("HTTP " + (Invoke-WebRequest "http://localhost:3001/src/taskpane/index.html" -UseBasicParsing -TimeoutSec 5).StatusCode) } catch { W "server not reachable" }

W "--- add-in log ---"
$log = Join-Path $env:APPDATA "WordLatexVsto\addin.log"
if (Test-Path $log) { Get-Content $log -Tail 30 | ForEach-Object { W $_ } } else { W "no addin.log" }

W "--- install log ---"
$ilog = Join-Path $env:LOCALAPPDATA "WordLatexSuite\install.log"
if (Test-Path $ilog) { Get-Content $ilog -Tail 20 | ForEach-Object { W $_ } } else { W "no install.log" }

Write-Host ""
Write-Host "Report saved to $out"

