"""
Word 文档图片处理器
用于从 Word 文档中提取图片并保存到 Hexo 图片目录
"""

import os
import re
import shutil
import json
import urllib.parse
from datetime import datetime
from docx import Document
from io import BytesIO
from PIL import Image
from pathlib import Path

# 加载配置文件
def load_config():
    config_path = Path(__file__).parent.parent.parent / "config.json"
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)

config = load_config()

# 配置参数
OUTPUT_HEXO_IMG_DIR = config['hexo']['imagesDir']
BASE_URL = config['hexo']['baseUrl']
OUTPUT_HEXO_MD_DIR = config['hexo']['postsDir']
TAGS = config['hexo']['defaultTags']
CATEGORIES = config['hexo']['defaultCategories']

FORMULA_MARKER = "⚡FORMULA⚡"
FORMULA_END_MARKER = "⚡FORMULA_END⚡"


CODE_BLOCK_START = "⚡CODE_BLOCK_START⚡"
CODE_BLOCK_END = "⚡CODE_BLOCK_END⚡"
CODE_INLINE_START = "⚡CODE_INLINE_START⚡"
CODE_INLINE_END = "⚡CODE_INLINE_END⚡"


def protect_code_regions(md_text: str) -> str:
    """使用标记保护代码块与行内代码，避免后续正则误处理"""
    md_text = re.sub(r"```[\s\S]*?```",
                     lambda m: f"{CODE_BLOCK_START}{m.group(0)}{CODE_BLOCK_END}",
                     md_text)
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
    - 列表标记后强制空格
    - 加粗/斜体后若紧跟文字则补空格
    """
    md_text = re.sub(r"^(#{1,6})([^\s#])", r"\1 \2", md_text, flags=re.MULTILINE)
    md_text = re.sub(r"\\\*\\\*([^\n*][\s\S]*?[^\n*])\\\*\\\*", r"**\1**", md_text)
    md_text = re.sub(r"(?<!\\)\\\*([^\n*]+)\\\*", r"*\1*", md_text)
    md_text = re.sub(r"\\`([^`\n]+)\\`", r"`\1`", md_text)
    md_text = re.sub(r"(\*\*[^*]+?\*\*)(?=[A-Za-z0-9_\u4e00-\u9fff])", r"\1 ", md_text)
    md_text = re.sub(r"(\*[^*]+?\*)(?=[A-Za-z0-9_\u4e00-\u9fff])", r"\1 ", md_text)
    md_text = re.sub(r"^(\s*[-+*])(?!\s)(?=\S)", r"\1 ", md_text, flags=re.MULTILINE)
    md_text = re.sub(r"^(\s*\d+\.)(?!\s)(?=\S)", r"\1 ", md_text, flags=re.MULTILINE)
    return md_text


def extract_images_from_word(docx_path: str, folder_name: str) -> list:
    """从 Word 文档中提取图片"""
    print(f"\n处理 Word 文档: {docx_path}")
    
    hexo_img_dir = os.path.join(OUTPUT_HEXO_IMG_DIR, folder_name)
    os.makedirs(hexo_img_dir, exist_ok=True)
    
    doc = Document(docx_path)
    image_info = []
    img_counter = 0
    
    # 通过文档关系查找图片
    for rel_id, part in doc.part.related_parts.items():
        if hasattr(part, 'content_type') and part.content_type.startswith('image/'):
            image_data = part.blob
            
            try:
                with BytesIO(image_data) as img_stream:
                    img = Image.open(img_stream)
                    width, height = img.size
                    # 公式通常长宽比异常
                    is_formula = (width / height > 5) or (height / width > 5)
            except Exception as e:
                print(f"  解析图片出错: {str(e)}")
                is_formula = False
            
            prefix = "formula" if is_formula else "image"
            image_name = f"{prefix}_{folder_name}_{img_counter}.png"
            img_counter += 1
            
            # 保存到 Hexo 图片目录
            hexo_path = os.path.join(hexo_img_dir, image_name)
            with open(hexo_path, 'wb') as f:
                f.write(image_data)
            
            image_info.append((image_name, is_formula))
    
    print(f"  已提取 {len(image_info)} 张图片")
    return image_info


def mark_formulas(content: str) -> str:
    """标记数学公式"""
    # 块级公式
    content = re.sub(r'(\$\$(.*?)\$\$)',
                     lambda m: f"{FORMULA_MARKER}{m.group(0)}{FORMULA_END_MARKER}",
                     content, flags=re.DOTALL)
    
    # 行内公式
    content = re.sub(r'(\$(.*?)\$)',
                     lambda m: f"{FORMULA_MARKER}{m.group(0)}{FORMULA_END_MARKER}",
                     content)
    
    # LaTeX 环境
    latex_environments = ['equation', 'align', 'gather']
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


def replace_image_links(content: str, folder_name: str, image_info: list) -> str:
    """替换 Markdown 中的图片链接"""
    formula_ranges = []
    start_idx = 0
    
    # 查找公式范围
    while start_idx < len(content):
        start_marker = content.find(FORMULA_MARKER, start_idx)
        if start_marker == -1:
            break
        
        end_marker = content.find(FORMULA_END_MARKER, start_marker)
        if end_marker == -1:
            break
        
        end_pos = end_marker + len(FORMULA_END_MARKER)
        formula_ranges.append((start_marker, end_pos))
        start_idx = end_pos
    
    # 分离公式图片和普通图片
    non_formula_images = [img for img, is_formula in image_info if not is_formula]
    
    # 替换图片链接
    img_pattern = re.compile(r'!\[(.*?)\]\(([^)]+)\)')
    img_count = 0
    skipped_formulas = 0
    
    def replace_image(match):
        nonlocal img_count, skipped_formulas
        match_start = match.start()
        
        # 检查是否在公式范围内
        for start, end in formula_ranges:
            if start <= match_start < end:
                skipped_formulas += 1
                return match.group(0)
        
        # 替换普通图片
        if img_count < len(non_formula_images):
            alt_text = match.group(1)
            img_name = non_formula_images[img_count]
            img_count += 1
            img_url = f"{BASE_URL}/{folder_name}/{img_name}"
            encoded_url = img_url.replace(' ', '%20')
            return f"![{alt_text}]({encoded_url})"
        
        return match.group(0)
    
    content = img_pattern.sub(replace_image, content)
    print(f"  ✓ 替换了 {img_count} 张图片链接, 跳过了 {skipped_formulas} 个公式位置")
    
    return content


def process_word_and_markdown(docx_path: str, md_path: str):
    """处理 Word 文档和对应的 Markdown 文件"""
    base_name = os.path.splitext(os.path.basename(docx_path))[0]
    
    print("\n" + "="*60)
    print(f"处理: {base_name}")
    print("="*60)
    
    # 提取图片
    image_info = extract_images_from_word(docx_path, base_name)
    
    if not os.path.exists(md_path):
        print(f"  ⚠️  找不到对应的 Markdown 文件: {md_path}")
        return False
    
    # 读取 Markdown 文件
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 移除现有的 Front-Matter
    fm_pattern = re.compile(r'^---\n(.*?\n)---\n', re.DOTALL)
    match = fm_pattern.search(content)
    if match:
        content = content.replace(match.group(0), '', 1)
    
    # 标记公式
    content = mark_formulas(content)
    
    # 替换图片链接
    print("  替换图片链接...")
    content = replace_image_links(content, base_name, image_info)
    
    # 保护代码区域并规范 Markdown 语法
    content = protect_code_regions(content)
    content = normalize_markdown_syntax(content)
    content = restore_code_regions(content)

    # 清理公式标记
    content = replace_formula_markers(content)
    
    # 创建 Front-Matter
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    front_matter = [
        "---",
        f'title: "{base_name}"',
        "tags:"
    ]
    for tag in TAGS:
        front_matter.append(f'    - "{tag}"')
    front_matter.append("categories:")
    for category in CATEGORIES:
        front_matter.append(f'    - "{category}"')
    front_matter.append(f'date: "{now}"')
    front_matter.append("---\n")
    
    final_content = "\n".join(front_matter) + content
    
    # 保存到 Hexo 目录
    hexo_md_path = os.path.join(OUTPUT_HEXO_MD_DIR, os.path.basename(md_path))
    os.makedirs(os.path.dirname(hexo_md_path), exist_ok=True)
    with open(hexo_md_path, 'w', encoding='utf-8') as f:
        f.write(final_content)
    
    print(f"  已保存到: {hexo_md_path}")
    return True


def batch_process_word_documents(source_dir: str):
    """批量处理 Word 文档"""
    print("\n" + "="*60)
    print("开始批量处理 Word 文档和 Markdown 文件")
    print("="*60)
    print(f"源目录: {source_dir}")
    
    processed_count = 0
    failed_count = 0
    
    for file_name in os.listdir(source_dir):
        if not file_name.lower().endswith('.docx'):
            continue
        
        base_name = os.path.splitext(file_name)[0]
        md_file = f"{base_name}.md"
        
        docx_path = os.path.join(source_dir, file_name)
        md_path = os.path.join(source_dir, md_file)
        
        if not os.path.exists(md_path):
            print(f"\n跳过 {file_name}，未找到对应的 Markdown 文件")
            continue
        
        try:
            if process_word_and_markdown(docx_path, md_path):
                processed_count += 1
            else:
                failed_count += 1
        except Exception as e:
            print(f"  处理失败: {str(e)}")
            import traceback
            traceback.print_exc()
            failed_count += 1
    
    print("\n" + "="*60)
    print("处理完成!")
    print(f"成功: {processed_count} 个文档")
    print(f"失败: {failed_count} 个文档")
    print("="*60 + "\n")


if __name__ == '__main__':
    import sys
    
    # 确保目录存在
    os.makedirs(OUTPUT_HEXO_IMG_DIR, exist_ok=True)
    os.makedirs(OUTPUT_HEXO_MD_DIR, exist_ok=True)
    
    if len(sys.argv) > 1:
        source_dir = sys.argv[1]
    else:
        source_dir = os.getcwd()
    
    batch_process_word_documents(source_dir)

