# 四平台广告自动申报 Windows 桌面软件打包脚本（PyInstaller --onedir --windowed）
$ErrorActionPreference = "Stop"

$AppName = "四平台广告自动申报"
Write-Host "开始打包 $AppName ..." -ForegroundColor Cyan

python -B -m PyInstaller `
  --noconfirm `
  --clean `
  --onedir `
  --windowed `
  --name $AppName `
  --add-data "ad_shenbao\ui;ad_shenbao\ui" `
  --collect-data playwright `
  --collect-data webview `
  --collect-submodules webview `
  --hidden-import playwright.async_api `
  --hidden-import openpyxl `
  --hidden-import PIL `
  --exclude-module numpy `
  --exclude-module pandas `
  --exclude-module scipy `
  --exclude-module matplotlib `
  --exclude-module lxml `
  --exclude-module tkinter `
  --exclude-module PyQt5 `
  --exclude-module PyQt6 `
  --exclude-module PySide6 `
  --exclude-module wx `
  app.py

$DistDir = Join-Path $PSScriptRoot "dist\$AppName"
Write-Host "`n打包完成！绿色分发目录：$DistDir" -ForegroundColor Green
Write-Host "运行入口：$(Join-Path $DistDir "$AppName.exe")" -ForegroundColor Green
