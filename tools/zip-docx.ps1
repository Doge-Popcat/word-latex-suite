# Package build/omml-doc into build/omml-test.docx using forward-slash zip entries.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$src = (Resolve-Path (Join-Path $root "build\omml-doc")).Path
$out = Join-Path $root "build\omml-test.docx"
if (Test-Path $out) { Remove-Item $out -Force }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$zip = [System.IO.Compression.ZipFile]::Open($out, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    Get-ChildItem $src -Recurse -File | ForEach-Object {
        $name = $_.FullName.Substring($src.Length + 1).Replace('\', '/')
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $name) | Out-Null
    }
}
finally {
    $zip.Dispose()
}
Write-Host "Wrote $out"
