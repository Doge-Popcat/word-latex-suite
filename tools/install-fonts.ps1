# Install bundled math fonts (run as administrator).
$dir = Join-Path (Split-Path $PSScriptRoot -Parent) "assets\fonts"
$fonts = Join-Path $env:WINDIR "Fonts"
Get-ChildItem $dir -Filter *.otf | ForEach-Object {
  Copy-Item $_.FullName (Join-Path $fonts $_.Name) -Force
  New-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts" -Name ($_.BaseName + " (TrueType)") -Value $_.Name -PropertyType String -Force | Out-Null
}
Write-Host "Fonts installed. Restart Word."

