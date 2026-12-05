# Render the generated OMML into a real .docx and open it with Word.
# Requires: Word desktop (Windows), Node.js.
param([switch]$Pdf)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot

Push-Location $root
try {
    node tools/emit-docx.mjs
    & (Join-Path $PSScriptRoot "zip-docx.ps1")
}
finally {
    Pop-Location
}

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$docx = Join-Path $root "build\omml-test.docx"

try {
    $doc = $word.Documents.Open($docx, $false, $true)
    $count = $doc.OMaths.Count
    Write-Host "OMaths: $count"
    Write-Host "Paragraphs: $($doc.Paragraphs.Count)"

    if ($Pdf) {
        $pdf = Join-Path $root "build\omml-test.pdf"
        if (Test-Path $pdf) { Remove-Item $pdf -Force }
        $doc.ExportAsFixedFormat($pdf, 17)
        Write-Host "Exported $pdf"
    }

    $doc.Close(0)
    if ($count -lt 10) {
        throw "Expected 10 native equations, got $count"
    }
    Write-Host "PASS"
}
finally {
    $word.Quit()
}
