# Yuque2Hexo-tools 主运行脚本
# Author: Kanyo
# Version: 1.0.0

param(
    [Parameter(Mandatory=$false)]
    [ValidateSet("full", "export", "convert", "word", "deploy")]
    [string]$Mode = "full",
    
    [Parameter(Mandatory=$false)]
    [string]$Username = "",
    
    [Parameter(Mandatory=$false)]
    [string]$Password = ""
)

# 颜色输出函数
function Write-ColorOutput {
    param(
        [string]$Message,
        [string]$Color = "White"
    )
    Write-Host $Message -ForegroundColor $Color
}

# 打印标题
function Print-Header {
    param([string]$Title)
    Write-ColorOutput "`n========================================" "Cyan"
    Write-ColorOutput $Title "Cyan"
    Write-ColorOutput "========================================`n" "Cyan"
}

# 加载配置
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$configPath = Join-Path $scriptDir "config.json"

if (-not (Test-Path $configPath)) {
    Write-ColorOutput "❌ 配置文件未找到: $configPath" "Red"
    Write-ColorOutput "请先复制配置文件: Copy-Item config.example.json config.json" "Yellow"
    exit 1
}

$config = Get-Content $configPath | ConvertFrom-Json

# 设置路径
$yuqueExporterDir = Join-Path $scriptDir "modules\1-yuque-exporter"
$hexoConverterDir = Join-Path $scriptDir "modules\2-hexo-converter"
$deploymentDir = Join-Path $scriptDir "modules\3-deployment"
$tempExportedDir = Join-Path $scriptDir "temp\exported"

Print-Header "Yuque2Hexo-tools v1.0.0"

Write-ColorOutput "运行模式: $Mode" "Yellow"
Write-ColorOutput "配置文件: $configPath" "Gray"
Write-ColorOutput ""

# ==================== 模块 1: 导出语雀文档 ====================
if ($Mode -eq "full" -or $Mode -eq "export") {
    Print-Header "模块 1: 导出语雀文档"
    
    Set-Location $yuqueExporterDir
    
    # 检查依赖
    if (-not (Test-Path "node_modules")) {
        Write-ColorOutput "安装 Node.js 依赖..." "Green"
        npm install --registry=https://registry.npmmirror.com
        if ($LASTEXITCODE -ne 0) {
            Write-ColorOutput "❌ 依赖安装失败!" "Red"
            exit 1
        }
    }
    
    # 设置环境变量
    if ($Username -ne "" -and $Password -ne "") {
        $env:USER = $Username
        $env:PASSWORD = $Password
        Write-ColorOutput "使用提供的用户名和密码" "Green"
    } elseif ($config.yuque.username -ne "" -and $config.yuque.password -ne "") {
        $env:USER = $config.yuque.username
        $env:PASSWORD = $config.yuque.password
        Write-ColorOutput "使用配置文件中的用户名和密码" "Green"
    } else {
        Write-ColorOutput "使用保存的 Cookie 登录" "Yellow"
    }
    
    $env:EXPORT_PATH = $tempExportedDir
    
    # 运行导出
    Write-ColorOutput "`n开始导出语雀文档...`n" "Green"
    node main.js
    
    if ($LASTEXITCODE -ne 0) {
        Write-ColorOutput "`n❌ 导出失败!" "Red"
        exit 1
    }
    
    # 下载图片
    Write-ColorOutput "`n下载图片...`n" "Green"
    $env:MARKDOWN_DIR = $tempExportedDir
    $env:DOWNLOAD_IMAGE = if ($config.converter.downloadImages) { "true" } else { "false" }
    $env:UPDATE_MDIMG_URL = if ($config.converter.updateImageUrl) { "true" } else { "false" }
    $env:REPLACE_IMAGE_HOST = $config.converter.replaceImageHost
    
    python export-image.py
    
    if ($LASTEXITCODE -ne 0) {
        Write-ColorOutput "`n❌ 图片下载失败!" "Red"
        exit 1
    }
    
    Write-ColorOutput "`n✅ 语雀文档导出完成!" "Green"
    Set-Location $scriptDir
}

# ==================== 模块 2: 转换为 Hexo 格式 ====================
if ($Mode -eq "full" -or $Mode -eq "convert") {
    Print-Header "模块 2: 转换为 Hexo 格式"
    
    Set-Location $hexoConverterDir
    
    # 检查 Python 依赖
    Write-ColorOutput "检查 Python 依赖..." "Green"
    $requiredPackages = @("requests", "Pillow")
    foreach ($package in $requiredPackages) {
        $installed = pip show $package 2>$null
        if (-not $installed) {
            Write-ColorOutput "  安装 $package..." "Yellow"
            pip install $package -i https://pypi.tuna.tsinghua.edu.cn/simple
        }
    }
    
    Write-ColorOutput "`n开始转换 Markdown 文件...`n" "Green"
    python markdown_converter.py
    
    if ($LASTEXITCODE -ne 0) {
        Write-ColorOutput "`n❌ 转换失败!" "Red"
        exit 1
    }
    
    Write-ColorOutput "`n✅ Markdown 转换完成!" "Green"
    Set-Location $scriptDir
}

# ==================== 模块 2.5: 处理 Word 文档 ====================
if ($Mode -eq "word") {
    Print-Header "模块 2.5: 处理 Word 文档"
    
    Set-Location $hexoConverterDir
    
    # 检查 Python 依赖
    Write-ColorOutput "检查 Python 依赖..." "Green"
    $requiredPackages = @("python-docx", "Pillow", "requests")
    foreach ($package in $requiredPackages) {
        $installed = pip show $package 2>$null
        if (-not $installed) {
            Write-ColorOutput "  安装 $package..." "Yellow"
            pip install $package -i https://pypi.tuna.tsinghua.edu.cn/simple
        }
    }
    
    Write-ColorOutput "`n开始处理 Word 文档...`n" "Green"
    
    # 询问源目录
    Write-ColorOutput "请输入包含 .docx 和 .md 文件的目录路径:" "Yellow"
    Write-ColorOutput "(按 Enter 使用当前目录)" "Gray"
    $sourceDir = Read-Host "路径"
    
    if ($sourceDir -eq "") {
        $sourceDir = Get-Location
    }
    
    python word_img_processor.py $sourceDir
    
    if ($LASTEXITCODE -ne 0) {
        Write-ColorOutput "`n❌ Word 文档处理失败!" "Red"
        exit 1
    }
    
    Write-ColorOutput "`n✅ Word 文档处理完成!" "Green"
    Set-Location $scriptDir
}

# ==================== 模块 3: 部署到 Hexo ====================
if ($Mode -eq "full" -or $Mode -eq "deploy") {
    Print-Header "模块 3: 部署到 Hexo"
    
    Set-Location $deploymentDir
    
    if ($config.deployment.previewFirst) {
        Write-ColorOutput "将先启动预览，确认后请手动运行部署" "Yellow"
        Write-ColorOutput ""
        
        # 启动预览
        .\deploy.ps1 -Preview -Clean:($config.deployment.cleanBefore)
    } elseif ($config.deployment.autoDeploy) {
        Write-ColorOutput "自动部署模式" "Green"
        Write-ColorOutput ""
        
        # 自动部署
        .\deploy.ps1 -Deploy -Clean:($config.deployment.cleanBefore)
    } else {
        Write-ColorOutput "仅生成静态文件" "Green"
        Write-ColorOutput ""
        
        # 仅生成
        .\deploy.ps1 -Clean:($config.deployment.cleanBefore)
    }
    
    Set-Location $scriptDir
}

# 完成
Print-Header "所有操作完成!"

Write-ColorOutput "统计信息:" "Cyan"
Write-ColorOutput "  - 导出目录: $tempExportedDir" "Gray"
Write-ColorOutput "  - Hexo 文章目录: $($config.hexo.postsDir)" "Gray"
Write-ColorOutput "  - Hexo 图片目录: $($config.hexo.imagesDir)" "Gray"
Write-ColorOutput ""

Write-ColorOutput "使用提示:" "Yellow"
Write-ColorOutput "  - 使用 -Mode export   只导出语雀文档" "Gray"
Write-ColorOutput "  - 使用 -Mode convert  只转换文档" "Gray"
Write-ColorOutput "  - 使用 -Mode word     只处理 Word 文档" "Gray"
Write-ColorOutput "  - 使用 -Mode deploy   只部署 Hexo" "Gray"
Write-ColorOutput "  - 使用 -Mode full     运行完整流程 (默认)" "Gray"
Write-ColorOutput ""

Write-ColorOutput "🎉 使用愉快!" "Green"