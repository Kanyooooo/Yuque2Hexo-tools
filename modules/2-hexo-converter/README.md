# Hexo 转换模块

这个模块负责将语雀导出的 Markdown 转换为 Hexo Butterfly 主题兼容的格式。

## 🎯 主要功能

### markdown_converter.py

将标准 Markdown 转换为 Hexo 格式：

1. **处理 Front-Matter**
   - 移除语雀的 Front-Matter
   - 添加 Hexo 标准的 Front-Matter
   - 支持自定义标签和分类

2. **图片处理**
   - 下载外部图片链接
   - 保存到 Hexo 图片目录
   - 更新图片路径为本地路径

3. **链接重写**
   - 语雀链接 → Hexo 链接
   - 相对路径 → 绝对路径
   - URL 编码处理

4. **数学公式保护**
   - 智能识别 LaTeX 公式
   - 标记公式区域
   - 避免公式被当作图片处理

### word_img_processor.py

处理 Word 文档中的图片：

1. **图片提取**
   - 从 .docx 提取所有嵌入图片
   - 智能识别公式图片（通过长宽比）
   - 保存到 Hexo 图片目录

2. **图片替换**
   - 替换 Markdown 中的图片占位符
   - 使用正确的图片路径
   - 保护数学公式区域

3. **Front-Matter 添加**
   - 自动生成标题
   - 添加标签和分类
   - 设置发布日期

## 🚀 使用方法

### 方式 1: 通过主脚本运行

```powershell
# 从项目根目录
.\run.ps1 -Mode convert       # 只转换 Markdown
.\run.ps1 -Mode word          # 只处理 Word 文档
```

### 方式 2: 直接运行

```powershell
cd modules\2-hexo-converter

# 转换 Markdown
python markdown_converter.py

# 处理 Word 文档
python word_img_processor.py "C:\path\to\docx\files"
```

## ⚙️ 配置

编辑项目根目录的 `config.json`：

```json
{
  "hexo": {
    "postsDir": "C:/Users/kanyo/Hexo/source/_posts",
    "imagesDir": "C:/Users/kanyo/Hexo/themes/butterfly/source/img/filesimg",
    "baseUrl": "/img/filesimg",
    "defaultTags": ["标签1"],
    "defaultCategories": ["分类1"]
  },
  "converter": {
    "downloadImages": true,
    "updateImageUrl": true,
    "replaceImageHost": "",
    "smartFormulaDetection": true
  }
}
```

## 📝 Front-Matter 格式

生成的 Front-Matter 格式：

```yaml
---
title: "文档标题"
tags:
    - "标签1"
    - "标签2"
categories:
    - "分类1"
date: "2025-01-16 12:00:00"
---
```

## 🔧 自定义转换

### 动态设置标签

修改 `markdown_converter.py`：

```python
def get_tags_for_file(filename: str) -> list:
    """根据文件名动态设置标签"""
    if "pwn" in filename.lower():
        return ["PWN", "二进制安全"]
    elif "web" in filename.lower():
        return ["Web", "渗透测试"]
    else:
        return config['hexo']['defaultTags']

# 在 create_front_matter 中使用
tags = get_tags_for_file(title)
```

### 添加文章摘要

```python
def extract_excerpt(content: str, length: int = 200) -> str:
    """提取文章摘要"""
    # 移除 Markdown 标记
    text = re.sub(r'[#*`\[\]()]', '', content)
    # 提取前 N 个字符
    return text[:length].strip() + "..."

# 在 Front-Matter 中添加
excerpt = extract_excerpt(content)
front_matter += f'excerpt: "{excerpt}"\n'
```

### 自定义图片处理

```python
def custom_image_handler(img_url: str) -> str:
    """自定义图片处理逻辑"""
    # 例如：只下载特定域名的图片
    if "cdn.yuque.com" in img_url:
        return download_image(img_url)
    else:
        return img_url  # 保持原链接
```

## 🐛 常见问题

### 问题 1: 公式被当作图片处理

**原因**: 公式检测失败

**解决**: 调整 `word_img_processor.py` 中的长宽比阈值：

```python
# 第 72 行
is_formula = (width / height > 3) or (height / width > 3)  # 原来是 5
```

### 问题 2: 图片路径错误

**原因**: `baseUrl` 配置不正确

**解决**: 确保 `config.json` 中的 `baseUrl` 与 Hexo 配置一致：

```json
{
  "hexo": {
    "baseUrl": "/img/filesimg"  // 应该以 / 开头，不以 / 结尾
  }
}
```

### 问题 3: Front-Matter 格式错误

**原因**: YAML 格式不规范

**解决**: 检查生成的文件，确保：
- 使用三个短横线 `---`
- 冒号后有空格
- 数组项正确缩进（4 个空格）

### 问题 4: 中文文件名乱码

**原因**: 编码问题

**解决**: 确保文件以 UTF-8 编码保存：

```python
with open(path, 'w', encoding='utf-8') as f:
    f.write(content)
```

## 📊 处理流程

### Markdown 转换流程

```
原始 Markdown
    ↓
移除旧 Front-Matter
    ↓
标记数学公式 (⚡FORMULA⚡...⚡FORMULA_END⚡)
    ↓
下载外部图片
    ↓
重写链接
    ↓
清理公式标记
    ↓
添加新 Front-Matter
    ↓
保存到 Hexo 目录
```

### Word 图片处理流程

```
Word 文档 (.docx)
    ↓
提取所有图片
    ↓
识别公式图片（长宽比）
    ↓
保存到 Hexo 图片目录
    ↓
读取对应的 Markdown
    ↓
标记数学公式区域
    ↓
替换图片链接（跳过公式区域）
    ↓
清理标记
    ↓
添加 Front-Matter
    ↓
保存
```

## 🧪 测试

### 测试转换单个文件

```python
# test_converter.py
from markdown_converter import process_markdown_file

# 测试单个文件
process_markdown_file(
    "test.md",
    output_dir="./test_output"
)
```

### 批量测试

```powershell
# 准备测试文件
mkdir test_files
# 放入测试的 .md 文件

# 修改配置指向测试目录
# 然后运行
python markdown_converter.py
```

## 📦 依赖

```
requests>=2.28.0    # HTTP 请求，下载图片
Pillow>=9.0.0       # 图片处理
python-docx>=0.8.11 # Word 文档处理
```

安装：

```powershell
pip install -r ../../requirements.txt
```

## 🎨 扩展功能建议

1. **代码块语言检测**: 自动识别代码块语言
2. **表格优化**: 美化 Markdown 表格
3. **TOC 生成**: 自动生成文章目录
4. **SEO 优化**: 添加 keywords、description
5. **阅读时间估算**: 计算预计阅读时间
6. **相关文章推荐**: 根据标签推荐相关文章

## 📚 参考资料

- [Hexo Front-Matter 文档](https://hexo.io/docs/front-matter.html)
- [Butterfly 主题文档](https://butterfly.js.org/)
- [Python-docx 文档](https://python-docx.readthedocs.io/)

---

**需要帮助？查看 [主文档](../../README.md) 或提交 Issue！**

