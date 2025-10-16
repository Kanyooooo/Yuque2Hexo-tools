# Hexo Deployment Script
# For cleaning, generating and deploying Hexo blog

param(
    [switch]$Preview = $false,
    [switch]$Deploy = $false,
    [switch]$Clean = $true
)

# Load configuration
$configPath = Join-Path $PSScriptRoot "..\..\config.json"
$config = Get-Content $configPath | ConvertFrom-Json

$hexoRoot = $config.hexo.rootDir

Write-Host "======================================" -ForegroundColor Cyan
Write-Host "Hexo Deployment Tool" -ForegroundColor Cyan
Write-Host "======================================" -ForegroundColor Cyan
Write-Host "Hexo Directory: $hexoRoot" -ForegroundColor Yellow
Write-Host ""

# Switch to Hexo directory
Set-Location $hexoRoot

# Clean cache
if ($Clean) {
    Write-Host "Cleaning cache..." -ForegroundColor Green
    hexo clean
    if ($LASTEXITCODE -ne 0) {
        Write-Host "ERROR: Clean failed!" -ForegroundColor Red
        exit 1
    }
    Write-Host "Clean completed!" -ForegroundColor Green
    Write-Host ""
}

# Generate static files
Write-Host "Generating static files..." -ForegroundColor Green
hexo generate
if ($LASTEXITCODE -ne 0) {
    Write-Host "ERROR: Generate failed!" -ForegroundColor Red
    exit 1
}
Write-Host "Generate completed!" -ForegroundColor Green
Write-Host ""

# Preview
if ($Preview) {
    Write-Host "Starting local preview..." -ForegroundColor Green
    Write-Host "Visit http://localhost:4000 to view" -ForegroundColor Yellow
    Write-Host "Press Ctrl+C to stop preview" -ForegroundColor Yellow
    Write-Host ""
    hexo server
}

# Deploy
if ($Deploy) {
    Write-Host "Deploying to remote..." -ForegroundColor Green
    hexo deploy
    if ($LASTEXITCODE -ne 0) {
        Write-Host "ERROR: Deploy failed!" -ForegroundColor Red
        exit 1
    }
    Write-Host "Deploy completed!" -ForegroundColor Green
}

Write-Host ""
Write-Host "======================================" -ForegroundColor Cyan
Write-Host "Operation completed!" -ForegroundColor Cyan
Write-Host "======================================" -ForegroundColor Cyan