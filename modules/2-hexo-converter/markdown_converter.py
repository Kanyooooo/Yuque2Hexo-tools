"""
Hexo Markdown 转换器
用于将语雀导出的 Markdown 转换为 Hexo Butterfly 主题兼容的格式
"""

import os
import re
import shutil
import json
import urllib.parse
from datetime import datetime
import requests
from pathlib import Path

# Load configuration file
def load_config():
    config_path = Path(__file__).parent.parent.parent / "config.json"
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except FileNotFoundError:
        print(f"ERROR: Configuration file not found: {config_path}")
        exit(1)
    except json.JSONDecodeError as e:
        print(f"ERROR: Invalid JSON in configuration file: {e}")
        exit(1)
    except Exception as e:
        print(f"ERROR: Failed to load configuration: {e}")
        exit(1)

config = load_config()
PROJECT_ROOT = Path(__file__).parent.parent.parent

# Configuration parameters
def _resolve_path(p: str) -> str:
    try:
        if not os.path.isabs(p):
            return str((PROJECT_ROOT / p).resolve())
        return p
    except Exception:
        return p

MARKDOWN_SOURCE_DIR = _resolve_path(config['yuque']['exportPath'])
OUTPUT_HEXO_MD_DIR = config['hexo']['postsDir']
OUTPUT_HEXO_IMG_DIR = config['hexo']['imagesDir']
BASE_URL = config['hexo']['baseUrl']
TAGS = config['hexo']['defaultTags']
CATEGORIES = config['hexo']['defaultCategories']

DOWNLOAD_IMAGES = config['converter']['downloadImages']
UPDATE_IMAGE_URL = config['converter']['updateImageUrl']
REPLACE_IMAGE_HOST = config['converter']['replaceImageHost']

FORMULA_MARKER = "⚡FORMULA⚡"
FORMULA_END_MARKER = "⚡FORMULA_END⚡"


CODE_BLOCK_START = "⚡CODE_BLOCK_START⚡"
CODE_BLOCK_END = "⚡CODE_BLOCK_END⚡"
CODE_INLINE_START = "⚡CODE_INLINE_START⚡"
CODE_INLINE_END = "⚡CODE_INLINE_END⚡"


def protect_code_regions(md_text: str) -> str:
    """使用标记保护代码块与行内代码，避免后续正则误处理"""
    # 代码块（三反引号）
    md_text = re.sub(r"```[\s\S]*?```",
                     lambda m: f"{CODE_BLOCK_START}{m.group(0)}{CODE_BLOCK_END}",
                     md_text)
    # 行内代码（单反引号）
    md_text = re.sub(r"`[^`\n]+`",
                     lambda m: f"{CODE_INLINE_START}{m.group(0)}{CODE_INLINE_END}",
                     md_text)
    return md_text


def restore_code_regions(md_text: str) -> str:
    """移除代码区域标记，恢复原始代码内容"""
    md_text = md_text.replace(CODE_BLOCK_START, "").replace(CODE_BLOCK_END, "")
    md_text = md_text.replace(CODE_INLINE_START, "").replace(CODE_INLINE_END, "")
    return md_text


def normalize_markdown_syntax(md_text: str) -> str:
    """规范常见 Markdown 语法问题：
    - 修复语雀导出中过度转义的加粗/斜体/反引号
    - 修复标题 # 后缺少空格
    - 去掉所有的 ----------- 分隔符
    - 清理多余的空白行和格式问题
    """
    # 去掉所有的 ----------- 分隔符和表格分隔符
    md_text = re.sub(r'-{3,}', '', md_text)
    md_text = re.sub(r'\|-+\|', '', md_text)
    md_text = re.sub(r'^-+\s*$', '', md_text, flags=re.MULTILINE)
    
    # 去掉多余的空白行（超过2个连续换行符）
    md_text = re.sub(r'\n{3,}', '\n\n', md_text)
    
    # 清理行首行尾的空白字符
    lines = md_text.split('\n')
    cleaned_lines = []
    for line in lines:
        # 保留空行，但清理其他行的首尾空白
        if line.strip() == '':
            cleaned_lines.append('')
        else:
            cleaned_lines.append(line.strip())
    md_text = '\n'.join(cleaned_lines)
    
    # 标题 # 后补空格：##Title -> ## Title
    md_text = re.sub(r"^(#{1,6})([^\s#])", r"\1 \2", md_text, flags=re.MULTILINE)

    # 还原被转义的加粗：\*\*text\*\* -> **text**
    md_text = re.sub(r"\\\*\\\*([^\n*][\s\S]*?[^\n*])\\\*\\\*", r"**\1**", md_text)

    # 还原被转义的斜体：\*text\* -> *text*
    md_text = re.sub(r"(?<!\\)\\\*([^\n*]+)\\\*", r"*\1*", md_text)

    # 还原被转义的行内代码：\`code\` -> `code`
    md_text = re.sub(r"\\`([^`\n]+)\\`", r"`\1`", md_text)

    # 在加粗或斜体结束后自动补空格，避免与紧随其后的文字粘连
    md_text = re.sub(r"(\*\*[^*]+?\*\*)(?=[A-Za-z0-9_\u4e00-\u9fff])", r"\1 ", md_text)
    md_text = re.sub(r"(\*[^*]+?\*)(?=[A-Za-z0-9_\u4e00-\u9fff])", r"\1 ", md_text)

    # 项目符号与有序列表：确保标记后有空格
    md_text = re.sub(r"^(\s*[-+*])(?!\s)(?=\S)", r"\1 ", md_text, flags=re.MULTILINE)
    md_text = re.sub(r"^(\s*\d+\.)(?!\s)(?=\S)", r"\1 ", md_text, flags=re.MULTILINE)
    
    # 清理代码块中的多余空白
    md_text = re.sub(r'```\s*\n\s*\n', '```\n', md_text)
    md_text = re.sub(r'\n\s*\n```', '\n```', md_text)
    
    # 清理表格格式问题
    md_text = re.sub(r'\|\s*\|\s*\|', '| |', md_text)
    
    # 清理孤立的竖线字符
    md_text = re.sub(r'^\s*\|\s*$', '', md_text, flags=re.MULTILINE)
    
    # 清理数字行（可能是行号）
    md_text = re.sub(r'^\s*\d+\s*$', '', md_text, flags=re.MULTILINE)
    
    # 清理孤立的竖线
    md_text = re.sub(r'^\s*\|\s*$', '', md_text, flags=re.MULTILINE)
    
    # 清理表格分隔符的残留
    md_text = re.sub(r'\|-+\|', '', md_text)
    md_text = re.sub(r'^-+\s*$', '', md_text, flags=re.MULTILINE)
    
    # 清理空行中的特殊字符
    md_text = re.sub(r'^\s*[|]\s*$', '', md_text, flags=re.MULTILINE)
    
    # 再次清理多余的空白行
    md_text = re.sub(r'\n{3,}', '\n\n', md_text)

    return md_text


def rewrite_links(content: str, folder_name: str) -> str:
    """重写语雀链接和本地链接为 Hexo 兼容格式"""
    
    def rewrite_yuque_links(md_text: str, folder_name: str) -> str:
        pattern = re.compile(r"\[([^\]]+)\]\((https?://www\.yuque\.com/[^\)]+)\)")
        
        def repl(m: re.Match) -> str:
            text = m.group(1)
            encoded_folder = urllib.parse.quote(folder_name, safe='')
            return f"[{text}](/docx/{encoded_folder}/)"
        
        return pattern.sub(repl, md_text)
    
    def rewrite_local_links(md_text: str) -> str:
        pattern = re.compile(r"\[([^\]]+)\]\((?!https?://)(?!.*?\.(png|jpg|jpeg|gif|bmp))[^)]*\)")
        
        def repl(m: re.Match) -> str:
            text = m.group(1)
            encoded = urllib.parse.quote(text, safe='')
            return f"[{text}](/docx/{encoded}/)"
        
        return pattern.sub(repl, md_text)
    
    content = rewrite_yuque_links(content, folder_name)
    content = rewrite_local_links(content)
    return content


def download_external_images(content: str, folder_name: str) -> tuple:
    """Download external images and replace links"""
    img_pattern = re.compile(r'!\[(.*?)\]\((https?://[^\)]+)\)')
    downloaded_images = []
    img_counter = 0
    
    local_img_dir = os.path.join(OUTPUT_HEXO_IMG_DIR, folder_name)
    os.makedirs(local_img_dir, exist_ok=True)
    
    def replace_external_image(match):
        nonlocal img_counter
        alt_text = match.group(1)
        img_url = match.group(2)
        
        try:
            response = requests.get(img_url, stream=True, timeout=10)
            response.raise_for_status()
            
            ext = os.path.splitext(img_url)[1].lower()
            if not ext or ext not in ['.png', '.jpg', '.jpeg', '.gif', '.svg']:
                ext = '.png'
            
            image_name = f"{folder_name}_external_{img_counter}{ext}"
            img_counter += 1
            
            local_path = os.path.join(local_img_dir, image_name)
            with open(local_path, 'wb') as f:
                for chunk in response.iter_content(8192):
                    f.write(chunk)
            
            downloaded_images.append((image_name, False))
            
            img_url = f"{BASE_URL}/{folder_name}/{image_name}"
            encoded_url = img_url.replace(' ', '%20')
            return f"![{alt_text}]({encoded_url})"
        
        except requests.exceptions.RequestException as e:
            print(f"  WARNING: Failed to download image {img_url} ({str(e)})")
            return match.group(0)
        except Exception as e:
            print(f"  ERROR: Unexpected error downloading {img_url} ({str(e)})")
            return match.group(0)
    
    if DOWNLOAD_IMAGES:
        processed_content = img_pattern.sub(replace_external_image, content)
        return processed_content, downloaded_images
    else:
        return content, []


def mark_formulas(content: str) -> str:
    """标记数学公式，避免被误处理"""
    # 块级公式：$$...$$
    content = re.sub(r'(\$\$(.*?)\$\$)',
                     lambda m: f"{FORMULA_MARKER}{m.group(0)}{FORMULA_END_MARKER}",
                     content, flags=re.DOTALL)
    
    # 行内公式：$...$
    content = re.sub(r'(\$(.*?)\$)',
                     lambda m: f"{FORMULA_MARKER}{m.group(0)}{FORMULA_END_MARKER}",
                     content)
    
    # LaTeX环境公式
    latex_environments = ['equation', 'align', 'gather', 'aligned']
    for env in latex_environments:
        pattern = rf'(\s*\\begin{{{env}}}.*?\\end{{{env}}}\s*)'
        content = re.sub(pattern,
                         lambda m: f"{FORMULA_MARKER}{m.group(0)}{FORMULA_END_MARKER}",
                         content, flags=re.DOTALL)
    
    return content


def replace_formula_markers(content: str) -> str:
    """清除公式标记"""
    content = content.replace(FORMULA_MARKER, "")
    return content.replace(FORMULA_END_MARKER, "")


def extract_categories_and_tags_from_path(file_path: str) -> tuple:
    """Extract categories and tags from file path"""
    # Get relative path from source directory
    rel_path = os.path.relpath(file_path, MARKDOWN_SOURCE_DIR)
    path_parts = rel_path.split(os.sep)
    
    # Check if this file should be excluded based on path
    excluded_keywords = ['个人信息', '曲库', '烟草', 'Personal Info', 'Music Library', 'Tobacco Catalog']
    for part in path_parts:
        if any(excluded in part for excluded in excluded_keywords):
            print(f"  跳过排除的文件: {rel_path}")
            return None, None  # Return None to skip this file
    
    categories = []
    tags = []
    
    # Map path parts to categories and tags
    for part in path_parts[:-1]:  # Exclude filename
        if part:
            # Clean up the part name
            clean_part = part.replace('😭', '').replace('【', '').replace('】', '').strip()
            if clean_part:
                # Check for main categories first (more specific)
                if 'PWN不出来' in clean_part or ('PWN' in clean_part and 'pwn' in clean_part.lower()):
                    categories.append('PWN不出来')
                    tags.append('PWN')
                elif 'CSAPP' in clean_part or '计算机' in clean_part:
                    categories.append('CSAPP-深入了解计算机系统')
                    tags.append('计算机原理')
                elif 'CTF' in clean_part and 'pwn' not in clean_part.lower():
                    categories.append('CTF')
                    tags.append('CTF')
                else:
                    # Use the part as a tag if it's not a main category
                    if clean_part not in ['pwn题笔记', 'pwn原理笔记', '工具笔记', '逆向题笔记', '比赛', '老笔记']:
                        tags.append(clean_part)
    
    # If no categories found, use default
    if not categories:
        categories = CATEGORIES
    if not tags:
        tags = TAGS
    
    return categories, tags


def create_front_matter(title: str, tags: list = None, categories: list = None) -> str:
    """Create Hexo Front-Matter"""
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    
    if tags is None:
        tags = TAGS
    if categories is None:
        categories = CATEGORIES
    
    front_matter = [
        "---",
        f'title: "{title}"',
        f'date: {now}',
        "tags:"
    ]
    for tag in tags:
        front_matter.append(f'  - "{tag}"')
    front_matter.append("categories:")
    for category in categories:
        front_matter.append(f'  - "{category}"')
    front_matter.append("---\n")
    
    return "\n".join(front_matter)


def process_markdown_file(md_path: str, output_dir: str = None):
    """处理单个 Markdown 文件"""
    if output_dir is None:
        output_dir = OUTPUT_HEXO_MD_DIR
    
    print(f"\n处理文件: {os.path.basename(md_path)}")
    
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 获取文件名（不含扩展名）作为标题
    base_name = os.path.splitext(os.path.basename(md_path))[0]
    
    # 从文件路径提取分类和标签
    categories, tags = extract_categories_and_tags_from_path(md_path)
    
    # 如果返回None，说明这个文件应该被排除
    if categories is None and tags is None:
        print(f"  跳过排除的文件: {os.path.basename(md_path)}")
        return False
    
    print(f"  提取的分类: {categories}")
    print(f"  提取的标签: {tags}")
    
    # 移除现有的 Front-Matter
    fm_pattern = re.compile(r'^---\n(.*?\n)---\n', re.DOTALL)
    match = fm_pattern.search(content)
    if match:
        content = content.replace(match.group(0), '', 1)
        print("  已移除现有的 Front-Matter")
    
    # 标记公式
    print("  标记数学公式...")
    content = mark_formulas(content)
    
    # 下载并替换外部图片
    if DOWNLOAD_IMAGES:
        print("  下载外部图片...")
        content, external_images = download_external_images(content, base_name)
        print(f"  已下载 {len(external_images)} 张外部图片")
    
    # 重写链接
    print("  重写链接...")
    content = rewrite_links(content, base_name)
    
    # 保护代码区域并规范 Markdown 语法
    content = protect_code_regions(content)
    content = normalize_markdown_syntax(content)
    content = restore_code_regions(content)

    # 清理公式标记
    content = replace_formula_markers(content)
    
    # 创建 Front-Matter
    front_matter = create_front_matter(base_name, tags, categories)
    final_content = front_matter + content
    
    # 保存到 Hexo 目录
    output_path = os.path.join(output_dir, os.path.basename(md_path))
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(final_content)
    
    print(f"  成功保存到: {output_path}")
    
    return True


def batch_process_markdown(source_dir: str = None):
    """批量处理 Markdown 文件"""
    if source_dir is None:
        source_dir = MARKDOWN_SOURCE_DIR
    
    print("\n" + "="*60)
    print("开始批量处理 Markdown 文件")
    print("="*60)
    print(f"源目录: {source_dir}")
    print(f"目标目录: {OUTPUT_HEXO_MD_DIR}")
    print(f"图片目录: {OUTPUT_HEXO_IMG_DIR}")
    
    processed_count = 0
    failed_count = 0
    
    # 递归查找所有 .md 文件
    for root, dirs, files in os.walk(source_dir):
        for file in files:
            if file.endswith('.md'):
                md_path = os.path.join(root, file)
                try:
                    process_markdown_file(md_path)
                    processed_count += 1
                except Exception as e:
                    print(f"  处理失败: {str(e)}")
                    failed_count += 1
    
    print("\n" + "="*60)
    print("处理完成!")
    print(f"成功: {processed_count} 个文件")
    print(f"失败: {failed_count} 个文件")
    print("="*60 + "\n")


if __name__ == '__main__':
    import sys
    # 确保目录存在
    os.makedirs(OUTPUT_HEXO_IMG_DIR, exist_ok=True)
    os.makedirs(OUTPUT_HEXO_MD_DIR, exist_ok=True)

    # CLI: 支持传入单个 Markdown 文件或目录
    if len(sys.argv) > 1:
        target = sys.argv[1]
        # 解析相对路径为绝对路径（基于当前工作目录），避免重复拼接项目根
        if not os.path.isabs(target):
            from pathlib import Path as _P
            target = str(_P(target).resolve())

        if os.path.isfile(target) and target.lower().endswith('.md'):
            print("\n" + "="*60)
            print(f"单文件转换: {target}")
            print("="*60)
            process_markdown_file(target)
            print("\n转换完成\n")
        elif os.path.isdir(target):
            batch_process_markdown(target)
        else:
            print(f"未找到目标: {target}")
    else:
        # 批量处理默认导出目录
        batch_process_markdown()

