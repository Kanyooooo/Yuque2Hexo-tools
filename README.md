# Yuque2Hexo-tools

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Node.js](https://img.shields.io/badge/Node.js-16+-green.svg)](https://nodejs.org/)
[![Python](https://img.shields.io/badge/Python-3.7+-blue.svg)](https://python.org/)

Yuque2Hexo-tools 是一套完整的自动化工具，用于将语雀（Yuque）知识库文档批量导出并转换为 Hexo 博客格式。该工具集成了语雀文档导出、Markdown 格式转换、图片处理和 Hexo 部署等完整流程。

## ✨ 功能特点

### 🔄 完整自动化流程
- **一键运行** - 支持完整的导出→转换→部署流程
- **模块化设计** - 每个模块可独立运行，灵活组合
- **智能处理** - 自动识别数学公式、处理图片链接、重写文档链接

### 📚 语雀导出功能
- ✅ 自动登录语雀账号（支持账号密码登录）
- ✅ 批量导出所有知识库的 Markdown 文档
- ✅ 保持知识库目录结构
- ✅ 支持下载并替换图片链接
- ✅ 失败自动重试机制
- ✅ 知识库和文档级别过滤

### 🔧 Hexo 转换功能
- ✅ 处理 Word 文档中的内嵌图片
- ✅ 下载外部图片链接到本地
- ✅ 自动添加 Hexo Front-Matter
- ✅ 重写语雀链接为 Hexo 兼容格式
- ✅ 智能识别数学公式，避免误替换
- ✅ 批量处理多个文档

### 🚀 部署功能
- ✅ 自动清理 Hexo 缓存
- ✅ 生成静态文件
- ✅ 本地预览
- ✅ 自动部署到 GitHub Pages

## 📋 系统要求

- **Node.js** 16.0+ 
- **Python** 3.7+
- **PowerShell** 5.1+ (Windows) 或 **Bash** (Linux/Mac)
- **Chrome/Chromium** 浏览器

## 🚀 快速开始

### 1. 克隆项目

```bash
git clone https://github.com/Kanyooooo/Yuque2Hexo-tools.git
cd Yuque2Hexo-tools
```

### 2. 安装依赖

```powershell
# Windows PowerShell
.\install.ps1

# Linux/Mac
chmod +x install.sh
./install.sh
```

### 3. 配置工具

复制配置文件模板并编辑：

```bash
cp config.example.json config.json
```

编辑 `config.json` 文件：

```json
{
  "yuque": {
    "username": "你的语雀用户名",
    "password": "你的语雀密码",
    "exportPath": "./temp/exported",
    "excludeBooks": [],
    "skipDocPatterns": ["【未完成】", "【草稿】"]
  },
  "hexo": {
    "rootDir": "../",
    "postsDir": "../source/_posts",
    "imagesDir": "../themes/butterfly/source/img/filesimg",
    "baseUrl": "/img/filesimg",
    "defaultTags": ["默认标签"],
    "defaultCategories": ["默认分类"]
  }
}
```

### 4. 运行工具

```powershell
# Windows PowerShell - 完整流程
.\run.ps1

# 或者分模块运行
.\run.ps1 -Mode export    # 只导出语雀文档
.\run.ps1 -Mode convert   # 只转换文档
.\run.ps1 -Mode deploy    # 只部署 Hexo
```

```bash
# Linux/Mac
./run.sh full "用户名" "密码"
```

## 📖 详细使用说明

### 配置选项详解

#### 语雀配置 (yuque)
- `username`: 语雀用户名（手机号或邮箱）
- `password`: 语雀密码
- `exportPath`: 导出文件保存路径
- `excludeBooks`: 排除的知识库列表（使用 slug）
- `includeBooks`: 只导出指定的知识库（留空则导出全部）
- `skipDocPatterns`: 跳过包含这些关键词的文档

#### Hexo 配置 (hexo)
- `rootDir`: Hexo 项目根目录
- `postsDir`: Hexo 文章目录
- `imagesDir`: Hexo 图片目录
- `baseUrl`: 图片 URL 前缀
- `defaultTags`: 默认标签
- `defaultCategories`: 默认分类

#### 转换配置 (converter)
- `downloadImages`: 是否下载外部图片
- `updateImageUrl`: 是否更新图片链接
- `replaceImageHost`: 自定义图床域名
- `processWordImages`: 是否处理 Word 文档图片
- `smartFormulaDetection`: 智能公式检测

### 过滤功能

#### 知识库级别过滤

```json
{
  "yuque": {
    "excludeBooks": ["personal", "draft"],  // 排除这些知识库
    "includeBooks": ["tech", "blog"]        // 只导出这些知识库
  }
}
```

#### 文档级别过滤

```json
{
  "yuque": {
    "skipDocPatterns": ["【未完成】", "【草稿】", "test"]
  }
}
```

### 分模块使用

#### 模块 1: 导出语雀文档

```powershell
cd modules/1-yuque-exporter
npm install
node main.js
```

#### 模块 2: 转换为 Hexo 格式

```powershell
cd modules/2-hexo-converter
python markdown_converter.py
```

#### 模块 3: 部署到 Hexo

```powershell
cd modules/3-deployment
.\deploy.ps1
```

## 🛠️ 高级功能

### 自定义图床

```json
{
  "converter": {
    "downloadImages": true,
    "updateImageUrl": true,
    "replaceImageHost": "https://cdn.yourdomain.com/images"
  }
}
```

### 定时自动同步

创建 Windows 任务计划或 Linux Cron 任务：

```bash
# 每天凌晨 2 点自动同步
0 2 * * * cd /path/to/Yuque2Hexo-tools && ./run.sh full
```

### 增量同步

工具支持增量同步，只处理新增或修改的文档，提高效率。

## 🔧 故障排除

### 常见问题

#### 1. 找不到 Chrome/Chromium

修改 `modules/1-yuque-exporter/main.js` 第 40 行：

```javascript
const browser = await puppeteer.launch({ 
    headless: true,
    executablePath: "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe"
});
```

#### 2. 某些文档导出失败

- 纯表格/思维导图类型的文档无法导出为 Markdown（语雀限制）
- 大型文档可能超时，工具会自动重试 3 次
- 可以手动导出该文档或添加到跳过列表

#### 3. 图片链接失效

确保配置正确：
- `downloadImages` 设置为 `true`
- `updateImageUrl` 设置为 `true`
- 图片目录路径正确

#### 4. 中文过滤不生效

由于编码问题，建议：
- 使用知识库的 slug（英文标识符）而不是中文名称
- 文档过滤中的中文关键词通常可以正常工作

### 日志查看

```powershell
# 查看过滤效果
.\run.ps1 -Mode export 2>&1 | Select-String "Skipping"

# 查看详细日志
.\run.ps1 -Mode full -Verbose
```

## 📁 项目结构

```
Yuque2Hexo-tools/
├── README.md                    # 项目说明文档
├── config.json                  # 配置文件
├── config.example.json          # 配置文件模板
├── run.ps1                      # Windows 运行脚本
├── install.ps1                  # 依赖安装脚本
├── requirements.txt             # Python 依赖
├── modules/
│   ├── 1-yuque-exporter/       # 语雀导出模块
│   │   ├── main.js             # 主程序
│   │   ├── export-image.py     # 图片下载脚本
│   │   ├── package.json        # Node.js 依赖
│   │   └── src/                # 源代码
│   ├── 2-hexo-converter/       # Hexo 转换模块
│   │   ├── markdown_converter.py
│   │   └── word_img_processor.py
│   └── 3-deployment/           # 部署模块
│       └── deploy.ps1
└── temp/                       # 临时文件目录
    ├── exported/               # 语雀导出的原始文件
    └── converted/              # 转换后的文件
```

## 🤝 贡献指南

欢迎提交 Issue 和 Pull Request！

### 开发环境设置

```bash
# 克隆项目
git clone https://github.com/Kanyooooo/Yuque2Hexo-tools.git
cd Yuque2Hexo-tools

# 安装依赖
npm install
pip install -r requirements.txt

# 运行测试
npm test
python -m pytest
```

### 提交规范

- 使用清晰的提交信息
- 遵循现有的代码风格
- 添加必要的测试用例
- 更新相关文档

## 📄 许可证

本项目采用 MIT 许可证 - 查看 [LICENSE](LICENSE) 文件了解详情。

## 🙏 致谢

### 特别感谢以下开源项目

- **[renyunkang/yuque-exporter](https://github.com/renyunkang/yuque-exporter)** - 提供了语雀导出的核心逻辑和浏览器自动化实现
- **[语雀官方 API](https://www.yuque.com/yuque/developer)** - 语雀平台提供的丰富 API 接口
- **[Puppeteer](https://github.com/puppeteer/puppeteer)** - 强大的浏览器自动化工具
- **[python-docx](https://github.com/python-openxml/python-docx)** - Word 文档处理库
- **[Pillow](https://github.com/python-pillow/Pillow)** - Python 图像处理库

### 感谢所有语雀知识库下载相关的开发者

感谢所有为语雀文档导出、知识库迁移、Markdown 转换等工具做出贡献的开发者们。正是有了你们的开源贡献，才让这个项目得以实现。特别感谢：

- 所有语雀相关工具的开源贡献者
- 浏览器自动化技术的开发者
- Markdown 处理库的维护者
- 文档转换工具的创造者

你们的努力让知识迁移变得更加简单和高效！

## 📞 支持与反馈

- 🐛 **Bug 报告**: [GitHub Issues](https://github.com/Kanyooooo/Yuque2Hexo-tools/issues)
- 💡 **功能建议**: [GitHub Discussions](https://github.com/Kanyooooo/Yuque2Hexo-tools/discussions)
- 📧 **联系作者**: 通过 GitHub 联系

## 📈 更新日志

### v1.0.0 (2025-01-16)
- 🎉 首次发布
- ✅ 完整的语雀到 Hexo 转换流程
- ✅ 模块化设计，支持独立运行
- ✅ 智能图片处理和链接重写
- ✅ 知识库和文档级别过滤
- ✅ 详细的配置选项和文档

---

<div align="center">

**如果这个项目对你有帮助，请给个 ⭐ Star 支持一下！**

Made with ❤️ by [Kanyo](https://github.com/Kanyooooo)

</div>