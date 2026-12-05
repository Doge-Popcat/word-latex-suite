# Remove the old Office.js (web) LaTeX Suite add-in cache so only the VSTO
# pane remains. Run with -Force to actually delete.
param([switch]$Force)

$root = Join-Path $env:LOCALAPPDATA "Microsoft\Office\16.0\Wef\AddinInfo"
if (-not (Test-Path $root)) { Write-Host "No WEF AddinInfo folder."; exit 0 }

$hits = @()
Get-ChildItem $root -Recurse -Filter boot.json -ErrorAction SilentlyContinue | ForEach-Object {
    $text = Get-Content $_.FullName -Raw -ErrorAction SilentlyContinue
    if ($text -match "localhost:3000|localhost:3001|LaTeX") { $hits += $_ }
}

if (-not $hits) { Write-Host "No LaTeX web add-in found."; exit 0 }

foreach ($hit in $hits) {
    $dir = $hit.Directory
    while ($dir -and $dir.Name -notmatch "^[0-9a-fA-F-]{36}") { $dir = $dir.Parent }
    if (-not $dir) { continue }
    Write-Host "Found: $($dir.FullName)"
    if ($Force) {
        Remove-Item $dir.FullName -Recurse -Force -ErrorAction SilentlyContinue
        Write-Host "Removed."
    }
}
if (-not $Force) { Write-Host "Dry run. Re-run with -Force to delete." }

# The web add-in may also be registered through a shared-folder trusted
# catalog (seen on this machine as \\localhost\C$\WordAddinCatalog).
$catalogs = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs"
if (Test-Path $catalogs) {
    Get-ChildItem $catalogs -ErrorAction SilentlyContinue | ForEach-Object {
        $url = (Get-ItemProperty $_.PSPath).Url
        if ($url -match "WordAddinCatalog") {
            Write-Host "Catalog: $($_.PSChildName) -> $url"
            if ($Force) {
                Remove-Item $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
                Write-Host "Removed catalog entry."
            }
        }
    }
}
if ((Test-Path "C:\WordAddinCatalog") -and $Force) {
    Rename-Item "C:\WordAddinCatalog" "C:\WordAddinCatalog.bak" -ErrorAction SilentlyContinue
    Write-Host "Renamed C:\WordAddinCatalog to .bak"
}
