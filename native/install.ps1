# Register WordLatexNative as a per-user COM add-in (no admin required).
$ErrorActionPreference = "Stop"

$guid = "{6F2E7A54-3C1B-4F9A-9E7D-2B5C8A1D4E30}"
$progId = "WordLatexNative.Connect"
$dll = (Resolve-Path "$PSScriptRoot\bin\WordLatexNative.dll").Path -replace '\\', '/'
$codeBase = "file:///$dll"

New-Item -Path "HKCU:\Software\Classes\CLSID\$guid" -Force | Out-Null
Set-ItemProperty -Path "HKCU:\Software\Classes\CLSID\$guid" -Name "(Default)" -Value $progId

$inproc = "HKCU:\Software\Classes\CLSID\$guid\InprocServer32"
New-Item -Path $inproc -Force | Out-Null
Set-ItemProperty -Path $inproc -Name "(Default)" -Value "C:\Windows\System32\mscoree.dll"
Set-ItemProperty -Path $inproc -Name "ThreadingModel" -Value "Both"
Set-ItemProperty -Path $inproc -Name "Class" -Value $progId
Set-ItemProperty -Path $inproc -Name "Assembly" -Value "WordLatexNative, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty -Path $inproc -Name "Version" -Value "1.0.0.0"
Set-ItemProperty -Path $inproc -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty -Path $inproc -Name "CodeBase" -Value $codeBase

New-Item -Path "HKCU:\Software\Classes\$progId\CLSID" -Force | Out-Null
Set-ItemProperty -Path "HKCU:\Software\Classes\$progId\CLSID" -Name "(Default)" -Value $guid

$addin = "HKCU:\Software\Microsoft\Office\Word\Addins\$progId"
New-Item -Path $addin -Force | Out-Null
Set-ItemProperty -Path $addin -Name "LoadBehavior" -Value 3 -Type DWord
Set-ItemProperty -Path $addin -Name "FriendlyName" -Value "Word LaTeX Native"
Set-ItemProperty -Path $addin -Name "Description" -Value "LaTeX Suite style math input inside the document"
Set-ItemProperty -Path $addin -Name "CommandLineSafe" -Value 0 -Type DWord

Write-Output "registered $progId -> $codeBase"

