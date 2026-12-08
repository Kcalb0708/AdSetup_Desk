param([string]$Python = 'python')

$ErrorActionPreference = "Stop"

$AppName = "四平台广告自动申报"
Write-Host "开始打包 $AppName ..." -ForegroundColor Cyan

$OutputDir = Join-Path $PSScriptRoot 'build'
$WorkDir = Join-Path ([IO.Path]::GetTempPath()) 'AdSetup_Desk-PyInstaller'
& $Python -X utf8 -B -m PyInstaller `
  --noconfirm `
  --distpath $OutputDir `
  --workpath $WorkDir `
  (Join-Path $PSScriptRoot "$AppName.spec")
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "打包完成 $(Join-Path $OutputDir "$AppName.exe")" -ForegroundColor Green
