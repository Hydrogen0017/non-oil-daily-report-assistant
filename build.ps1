# 一键打包脚本（Windows PowerShell）
# 用法：在激活含 PySide6-Essentials、openpyxl、pyinstaller 的 Python 环境后运行 .\build.ps1

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path

pyinstaller `
  --noconfirm `
  --clean `
  --onefile `
  --windowed `
  --name "非油品日报助手" `
  --icon "$Root\src\assets\app_icon.ico" `
  --add-data "$Root\src\assets;assets" `
  --paths "$Root\src" `
  --distpath "$Root" `
  --workpath "$Root\build" `
  --exclude-module PySide6.QtWebEngine `
  --exclude-module PySide6.QtWebEngineCore `
  --exclude-module PySide6.QtWebEngineWidgets `
  --exclude-module PySide6.Qt3DCore `
  --exclude-module PySide6.Qt3DRender `
  --exclude-module PySide6.QtQuick `
  --exclude-module PySide6.QtQml `
  --exclude-module PySide6.QtMultimedia `
  --exclude-module PySide6.QtCharts `
  --exclude-module PySide6.QtNetwork `
  --exclude-module PySide6.QtSql `
  --exclude-module PySide6.QtOpenGL `
  --exclude-module PySide6.QtSvg `
  --exclude-module PySide6.QtPrintSupport `
  "$Root\src\main.py"

Write-Host "Build completed: $Root\非油品日报助手.exe" -ForegroundColor Green
