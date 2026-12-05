# Word LaTeX Suite - one-shot installer (current user)
# Usage:  powershell -ExecutionPolicy Bypass -File install.ps1 [-InstallFonts]

param([switch]$InstallFonts)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$bin = Join-Path $root "native-vsto\WordLatexVsto\bin\Debug"
$vsto = Join-Path $bin "WordLatexVsto.vsto"

if (-not (Test-Path $vsto)) {
    Write-Error "找不到 $vsto，请先解压完整压缩包。"
}

Write-Host "注册加载项..."
$key = "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto"
reg add $key /v Description /d "Word LaTeX Suite" /f | Out-Null
reg add $key /v FriendlyName /d "Word LaTeX Suite" /f | Out-Null
reg add $key /v LoadBehavior /t REG_DWORD /d 3 /f | Out-Null
$manifest = "file:///" + ($vsto -replace '\\', '/') + "|vstolocal"
reg add $key /v Manifest /d $manifest /f | Out-Null

Write-Host "检查 Node.js..."
if (Get-Command node -ErrorAction SilentlyContinue) {
    Write-Host "启动面板服务器（端口 3001）..."
    Start-Process -FilePath "node" -ArgumentList "`"$root\tools\serve.mjs`" 3001" -WorkingDirectory $root -WindowStyle Minimized
} else {
    Write-Warning "未找到 Node.js，请安装后手动运行: node tools\serve.mjs 3001"
}

if ($InstallFonts) {
    Write-Host "安装公式字体（需要管理员权限）..."
    & powershell -ExecutionPolicy Bypass -File (Join-Path $root "tools\install-fonts.ps1")
}

Write-Host ""
Write-Host "完成。重启 Word 后：正文输入 mk / dm，或点击 LaTeX Suite 工具栏。"
