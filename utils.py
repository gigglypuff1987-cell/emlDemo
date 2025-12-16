#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
工具函数模块
提供通用的工具函数，避免代码重复
"""

import os
import re
import logging
import hashlib
from pathlib import Path
from typing import List, Dict, Any, Optional, Union
from datetime import datetime
import html

# 预编译正则表达式，提高性能
HTML_WHITESPACE_PATTERN = re.compile(r'[ \t]+')
HTML_MULTI_NEWLINE_PATTERN = re.compile(r'\n\s*\n\s*\n+')
# 增强的base64图片匹配，支持多种格式
DATA_IMAGE_PATTERN = re.compile(r'data:image/[^;]+;base64,[a-zA-Z0-9+/=\s]+', re.IGNORECASE)
# 匹配所有data: URI scheme
DATA_URI_PATTERN = re.compile(r'data:[^,]*;base64,[a-zA-Z0-9+/=\s]+', re.IGNORECASE)
CID_REF_PATTERN = re.compile(r'cid:[^\s)>"]+', re.IGNORECASE)
FALLBACK_TAG_PATTERN = re.compile(r'<[^>]+>', re.IGNORECASE)
# 匹配script标签及其内容（用于正则回退）
SCRIPT_TAG_PATTERN = re.compile(r'<script[^>]*>.*?</script>', re.IGNORECASE | re.DOTALL)
# 匹配style标签及其内容
STYLE_TAG_PATTERN = re.compile(r'<style[^>]*>.*?</style>', re.IGNORECASE | re.DOTALL)
THINK_TAGS_PATTERN = re.compile(r"<think>.*?</think>", re.DOTALL)

def remove_think_tags(text: str) -> str:
    """移除思考标签"""
    return THINK_TAGS_PATTERN.sub("", text).strip()

def clean_html_text(html_content: str) -> str:
    """
    增强版：清理HTML内容，仅提取纯文字部分
    - 完全移除script、style标签及其内容
    - 移除所有图片、媒体标签
    - 移除base64编码内容（图片、数据URI等）
    - 移除内联JavaScript事件处理器（onclick等）
    - 移除cid引用
    - 保留文本结构（段落、列表、表格）
    """
    if not html_content or not html_content.strip():
        return ""
    
    try:
        from bs4 import BeautifulSoup
        
        # 预处理：在解析前先移除大块的base64内容和script/style，减少内存占用
        html_content = DATA_URI_PATTERN.sub('[已移除Base64内容]', html_content)
        html_content = SCRIPT_TAG_PATTERN.sub('', html_content)
        html_content = STYLE_TAG_PATTERN.sub('', html_content)
        
        soup = BeautifulSoup(html_content, 'html.parser')
        
        # 移除script、style、img、video、audio等媒体标签及其内容
        for tag in soup(['script', 'style', 'img', 'video', 'audio', 'embed', 'object', 'iframe', 'canvas', 'svg']):
            tag.decompose()  # 完全删除标签及其内容
        
        # 移除所有标签的内联JavaScript事件处理器
        for tag in soup.find_all(True):  # 查找所有标签
            # 移除所有on*事件属性
            attrs_to_remove = [attr for attr in tag.attrs if attr.startswith('on')]
            for attr in attrs_to_remove:
                del tag[attr]
            
            # 移除包含javascript:的href和src属性
            if tag.get('href', '').strip().lower().startswith('javascript:'):
                del tag['href']
            if tag.get('src', '').strip().lower().startswith('javascript:'):
                del tag['src']
        
        # 处理块级元素，添加换行
        for tag in soup.find_all(['div', 'p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'br', 'hr']):
            if tag.name == 'br':
                tag.insert_after(soup.new_string('\n'))
            else:
                if tag.previous_sibling:
                    tag.insert_before(soup.new_string('\n'))
                tag.insert_after(soup.new_string('\n'))
        
        # 处理列表：添加 "- " 前缀并换行
        for li in soup.find_all('li'):
            li.insert_before(soup.new_string('- '))
            li.insert_after(soup.new_string('\n'))
        
        # 处理表格：转换为简单文本表示
        for table in soup.find_all('table'):
            for tr in table.find_all('tr'):
                row_text = ' | '.join(td.get_text(strip=True) for td in tr.find_all(['td', 'th']))
                tr.replace_with(soup.new_string(row_text + '\n'))
        
        # 提取纯文本
        clean_text = soup.get_text(separator='\n')
        
        # 反转义HTML实体（如 &amp; -> &, &lt; -> <）
        clean_text = html.unescape(clean_text)
        
        # 再次清理可能残留的base64图片和cid引用
        clean_text = DATA_IMAGE_PATTERN.sub('', clean_text)
        clean_text = DATA_URI_PATTERN.sub('', clean_text)
        clean_text = CID_REF_PATTERN.sub('', clean_text)
        
        # 移除base64相关的标记文本
        clean_text = clean_text.replace('[已移除Base64内容]', '')
        
        # 清理多余空白
        clean_text = HTML_WHITESPACE_PATTERN.sub(' ', clean_text)
        clean_text = HTML_MULTI_NEWLINE_PATTERN.sub('\n\n', clean_text)
        clean_text = '\n'.join(line.strip() for line in clean_text.split('\n') if line.strip())
        
        return clean_text.strip()
    
    except Exception as e:
        # 兜底：如果BeautifulSoup失败，使用增强的正则处理
        logging.warning(f"HTML解析失败，回退到正则处理: {e}")
        
        # 先移除script和style标签
        clean_text = SCRIPT_TAG_PATTERN.sub('', html_content)
        clean_text = STYLE_TAG_PATTERN.sub('', clean_text)
        
        # 移除所有base64内容
        clean_text = DATA_URI_PATTERN.sub('', clean_text)
        clean_text = DATA_IMAGE_PATTERN.sub('', clean_text)
        
        # 移除所有HTML标签
        clean_text = FALLBACK_TAG_PATTERN.sub('', clean_text)
        
        # 反转义HTML实体
        clean_text = html.unescape(clean_text)
        
        # 移除cid引用
        clean_text = CID_REF_PATTERN.sub('', clean_text)
        
        # 清理多余空白
        clean_text = HTML_WHITESPACE_PATTERN.sub(' ', clean_text)
        clean_text = HTML_MULTI_NEWLINE_PATTERN.sub('\n\n', clean_text)
        clean_text = '\n'.join(line.strip() for line in clean_text.split('\n') if line.strip())
        
        return clean_text.strip()

def safe_filename(filename: str, max_length: int = 50) -> str:
    """生成安全的文件名"""
    # 清理特殊字符
    safe_name = re.sub(r'[<>:"/\\|?*]', '_', filename)
    # 限制长度
    if len(safe_name) > max_length:
        safe_name = safe_name[:max_length]
    return safe_name

def generate_file_hash(file_path: str) -> str:
    """生成文件哈希值，用于检测文件变化"""
    try:
        with open(file_path, 'rb') as f:
            return hashlib.md5(f.read()).hexdigest()
    except Exception:
        return ""

def ensure_directory(path: Union[str, Path]) -> Path:
    """确保目录存在"""
    path = Path(path)
    path.mkdir(parents=True, exist_ok=True)
    return path

def get_file_size_mb(file_path: str) -> float:
    """获取文件大小（MB）"""
    try:
        return os.path.getsize(file_path) / (1024 * 1024)
    except Exception:
        return 0.0

def format_duration(seconds: float) -> str:
    """格式化时间长度"""
    hours, remainder = divmod(seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    
    if hours > 0:
        return f"{int(hours)}小时{int(minutes)}分钟{seconds:.2f}秒"
    elif minutes > 0:
        return f"{int(minutes)}分钟{seconds:.2f}秒"
    else:
        return f"{seconds:.2f}秒"

def chunk_text(text: str, chunk_size: int = 2000) -> List[str]:
    """将长文本分割成适合处理的块"""
    if not text or len(text) <= chunk_size:
        return [text]
    
    chunks = []
    current_chunk = ""
    
    # 按段落分割
    paragraphs = text.split('\n')
    
    for paragraph in paragraphs:
        if len(current_chunk) + len(paragraph) <= chunk_size:
            current_chunk += paragraph + '\n'
        else:
            if current_chunk:
                chunks.append(current_chunk.strip())
            current_chunk = paragraph + '\n'
    
    if current_chunk:
        chunks.append(current_chunk.strip())
    
    return chunks

def extract_sender_name(from_header: str) -> str:
    """从发件人信息中提取用户名"""
    if not from_header:
        return "unknown_user"
    
    # 尝试提取邮箱地址前的名称
    match = re.search(r'"?([^"<@]+)"?\s*<?[^@]+@[^>]+>?', from_header)
    if match:
        name = match.group(1).strip()
        # 清理特殊字符
        name = re.sub(r'[^\w\s\u4e00-\u9fff]', '', name)
        return name if name else "unknown_user"
    
    # 如果没有找到名称，尝试提取邮箱用户名
    match = re.search(r'([^@]+)@', from_header)
    if match:
        return match.group(1)
    
    return "unknown_user"

def validate_file_path(file_path: str, allowed_extensions: set) -> bool:
    """验证文件路径和扩展名"""
    try:
        path = Path(file_path)
        return path.exists() and path.suffix.lower() in allowed_extensions
    except Exception:
        return False

def safe_print(text: str, encoding: str = None) -> None:
    """安全打印文本，处理编码问题"""
    try:
        print(text)
    except UnicodeEncodeError:
        # 如果遇到编码错误，尝试使用ASCII兼容的字符
        safe_text = text.encode('ascii', errors='replace').decode('ascii')
        print(safe_text)
    except Exception as e:
        # 如果还有其他错误，打印错误信息
        print(f"打印错误: {e}")

def safe_console_output(text: str) -> str:
    """将文本转换为控制台安全的格式"""
    try:
        # 尝试编码为当前控制台编码
        import sys
        console_encoding = sys.stdout.encoding or 'utf-8'
        text.encode(console_encoding)
        return text
    except UnicodeEncodeError:
        # 如果编码失败，替换Unicode字符
        replacements = {
            '✓': '[OK]',
            '❌': '[X]',
            '⚠️': '[WARNING]',
            'ℹ️': '[INFO]',
            '✉️': '[EMAIL]',
            '📄': '[DOC]',
            '🌐': '[TRANSLATE]',
            '📋': '[SUMMARY]',
            '📎': '[ATTACH]'
        }
        
        safe_text = text
        for unicode_char, replacement in replacements.items():
            safe_text = safe_text.replace(unicode_char, replacement)
        
        return safe_text

def get_system_info() -> Dict[str, Any]:
    """获取系统信息"""
    import sys
    import platform
    
    return {
        'python_version': f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}",
        'platform': platform.platform(),
        'architecture': platform.architecture()[0],
        'cpu_count': os.cpu_count(),
        'current_time': datetime.now().isoformat()
    }
