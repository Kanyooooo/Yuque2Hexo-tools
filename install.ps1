# Yuque2Hexo-tools 依赖安装脚本
# Author: Kanyo
# Version: 1.0.0

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Yuque2Hexo-tools 依赖安装脚本" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# 检查 Node.js
Write-Host "检查 Node.js..." -ForegroundColor Green
try {
    $nodeVersion = node --version
    Write-Host "✅ Node.js 已安装: $nodeVersion" -ForegroundColor Green
} catch {
    Write-Host "❌ Node.js 未安装，请先安装 Node.js 16.0+" -ForegroundColor Red
    Write-Host "下载地址: https://nodejs.org/" -ForegroundColor Yellow
    exit 1
}

# 检查 Python
Write-Host "检查 Python..." -ForegroundColor Green
try {
    $pythonVersion = python --version
    Write-Host "✅ Python 已安装: $pythonVersion" -ForegroundColor Green
} catch {
    Write-Host "❌ Python 未安装，请先安装 Python 3.7+" -ForegroundColor Red
    Write-Host "下载地址: https://python.org/" -ForegroundColor Yellow
    exit 1
}

# 安装 Node.js 依赖
Write-Host ""
Write-Host "安装 Node.js 依赖..." -ForegroundColor Green
Set-Location "modules\1-yuque-exporter"
npm install --registry=https://registry.npmmirror.com
if ($LASTEXITCODE -ne 0) {
    Write-Host "❌ Node.js 依赖安装失败!" -ForegroundColor Red
    exit 1
}
Write-Host "✅ Node.js 依赖安装完成" -ForegroundColor Green

# 安装 Python 依赖
Write-Host ""
Write-Host "安装 Python 依赖..." -ForegroundColor Green
Set-Location "..\.."
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if ($LASTEXITCODE -ne 0) {
    Write-Host "❌ Python 依赖安装失败!" -ForegroundColor Red
    exit 1
}
Write-Host "✅ Python 依赖安装完成" -ForegroundColor Green

# 创建必要目录
Write-Host ""
Write-Host "创建必要目录..." -ForegroundColor Green
New-Item -ItemType Directory -Path "temp\exported" -Force | Out-Null
New-Item -ItemType Directory -Path "temp\converted" -Force | Out-Null
Write-Host "✅ 目录创建完成" -ForegroundColor Green

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "安装完成！" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "下一步:" -ForegroundColor Yellow
Write-Host "1. 复制配置文件: Copy-Item config.example.json config.json" -ForegroundColor Gray
Write-Host "2. 编辑配置文件: notepad config.json" -ForegroundColor Gray
Write-Host "3. 运行工具: .\run.ps1" -ForegroundColor Gray
Write-Host ""