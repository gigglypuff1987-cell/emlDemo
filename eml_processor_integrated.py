#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
邮件处理集成模块
支持EML、PST格式邮件的智能翻译、摘要生成和结构化输出
"""

import os
import sys
import platform
import email
import pandas as pd
import csv
import fitz
import logging
import time
from docx import Document
import requests
from tqdm import tqdm
from pptx import Presentation
import re
import multiprocessing
from packaging import version
from tenacity import retry, stop_after_attempt, wait_exponential
from PIL import Image, ImageFilter, ImageOps
import io
from email import policy
from email.utils import parsedate_to_datetime
from email import message_from_file
import uuid
from datetime import timezone
from openpyxl.utils import get_column_letter
from pathlib import Path
import html
from bs4 import BeautifulSoup
import asyncio
import aiohttp

# 导入配置和工具模块
from config import config
from utils import remove_think_tags, clean_html_text, chunk_text, safe_filename, format_duration, safe_print

# 使用统一的配置（避免重复定义）
OLLAMA_URL = config.OLLAMA_URL
MODEL_NAME = config.MODEL_NAME
OCR_CONFIG = config.get_ocr_config()

logging.basicConfig(level=logging.INFO)

# 对于超时错误，不重试直接失败；其他错误重试2次
from tenacity import retry_if_not_exception_type

@retry(
    stop=stop_after_attempt(2),
    wait=wait_exponential(multiplier=1, min=2, max=5),
    retry=retry_if_not_exception_type(asyncio.TimeoutError)
)
async def ollama_generate_async(session, prompt, model=MODEL_NAME, timeout=None):
    """异步调用Ollama API生成文本
    
    Args:
        session: aiohttp会话
        prompt: 提示词
        model: 模型名称
        timeout: 超时时间（秒），默认使用配置文件中的OLLAMA_TIMEOUT
    """
    if timeout is None:
        timeout = config.OLLAMA_TIMEOUT
    
    data = {"model": model, "prompt": prompt, "stream": False}
    
    # 创建超时对象
    timeout_obj = aiohttp.ClientTimeout(total=timeout)
    
    try:
        async with session.post(OLLAMA_URL, json=data, timeout=timeout_obj) as response:
            response.raise_for_status()
            json_response = await response.json()
            return json_response["response"].strip()
    except asyncio.TimeoutError:
        logging.warning(f"Ollama API 调用超时 ({timeout}秒)，将不重试")
        raise
    except Exception as e:
        logging.error(f"Ollama API 调用失败: {e}")
        raise

async def translate_text_async(session, text):
    """异步翻译文本为中文"""
    if not text or not text.strip():
        return ""
    prompt = (
        "将以下内容翻译成中文，只输出中文翻译，不要输出任何解释、格式、说明，输出必须为纯中文：\n"
        f"{text}"
    )
    return await ollama_generate_async(session, prompt)

async def summarize_text_async(session, text):
    """异步生成文本摘要"""
    if not text or not text.strip():
        return ""
    
    # 读取文档摘要提示词
    try:
        with open('文档摘要提示词.txt', 'r', encoding='utf-8') as f:
            prompt_template = f.read()
    except FileNotFoundError:
        # 如果文件不存在，使用默认提示词
        prompt_template = """你是一名资深文档分析专家。请根据以下内容生成详细的分析报告：

###1. 文章标题
- **标题**：【请根据内容提炼或者直接使用原文标题】

###2. 文章基本信息分析
- **类型/体裁**：【例如：技术文档、系统日志、新闻报导、说明文等】
- **分类**：【例如：信息技术、文件管理、国际关系、网络安全等】
- **涉及国家和人物**：【列出文章中出现的国家、组织、人物姓名及其职务或身份】

###3. 文章涉密程度
- **涉密程度**：【根据文章中是否出现"机密"、"秘密"、"非涉密"等字样进行判断，无则填写"未提及"】

###4. 文章概述
- **简介**：【简要概括文章的核心要素：任务、时间、地点、事件】
- **核心内容**：【分点详细阐述文章内容】
- **核心观点/结论**：【总结文章表达的主要观点、立场或得出的结论】

###5. 重点国家/实体分析
- **涉及的主要国家/实体**：【文档最核心的国家或组织】
- **相关内容分析**：【详细说明该国家/实体在文中的具体行为、角色和影响】

###6. 相关方分析（仅当涉及多个国家或实体时填写）
- **未来行动预测**：【基于文章内容，推断相关方未来可能采取的行动或策略】
- **关系走向分析**：【分析文章内容对相关方之间关系的潜在影响】
- **涉及中美**：【分析文章内容对中国和美国的影响】

###7. 专业名词解释
- **【术语1】**：【解释】
- **【术语2】**：【解释】

###8. 补充说明
- **分析逻辑**：【简要说明你得出以上结论的推理过程和分析依据】
- **假设与局限**：【说明本次分析基于哪些假设，以及存在哪些局限性】"""

    prompt = f"{prompt_template}\n\n请分析以下内容：\n{text}"
    return await ollama_generate_async(session, prompt)

# 注意：remove_think_tags 和 clean_html_text 函数已从 utils 模块导入，避免重复定义

def extract_body(msg):
    """提取邮件正文，仅输出纯文本（优化版）。处理嵌套邮件、特殊格式和HTML内容。"""
    def decode_part(part):
        charset = part.get_content_charset() or 'utf-8'
        try:
            return part.get_payload(decode=True).decode(charset, errors='ignore')
        except Exception:
            return (part.get_payload(decode=True) or b'').decode('utf-8', errors='ignore')
    
    def extract_html_from_text(text):
        """从文本中提取并清理HTML内容"""
        if not text:
            return None
        
        # 尝试多种HTML模式
        patterns = [
            r'<!DOCTYPE\s+html[^>]*>.*?</html>',  # 完整的DOCTYPE + HTML
            r'<html[^>]*>.*?</html>',  # 标准HTML
            r'<HTML[^>]*>.*?</HTML>',  # 大写HTML
        ]
        
        for pattern in patterns:
            try:
                html_match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
                if html_match:
                    html_content = html_match.group(0)
                    cleaned = clean_html_text(html_content)
                    if cleaned and len(cleaned) > 50:
                        return cleaned
            except Exception:
                continue
        
        return None

    if msg.is_multipart():
        plain_text = None
        html_text = None
        for part in msg.walk():
            content_type = part.get_content_type().lower()
            
            # 跳过附件和非文本内容
            if part.get_content_disposition() and 'attachment' in part.get_content_disposition().lower():
                continue
                
            if content_type == 'text/plain' and plain_text is None:
                plain_text = decode_part(part)
            elif content_type == 'text/html' and html_text is None:
                html_text = decode_part(part)
        
        # 优先使用HTML（因为它通常更完整），但要清理
        if html_text and html_text.strip():
            cleaned_html = clean_html_text(html_text)
            if cleaned_html and len(cleaned_html) > 50:  # 确保有实质内容
                return cleaned_html
        
        # 回退到纯文本，但先尝试提取其中的HTML
        if plain_text and plain_text.strip():
            # 尝试从文本中提取HTML（处理嵌套邮件或特殊格式）
            extracted_html = extract_html_from_text(plain_text)
            if extracted_html:
                return extracted_html
            
            # 检查是否是邮件服务器格式或嵌套邮件的原始格式
            if (plain_text.lstrip().startswith(('V8\n', 'From ', '>From ', 'From:', 'Return-Path:')) 
                or 'Content-Type:' in plain_text[:500]):
                # 这可能是邮件源码，尝试提取HTML
                extracted_html = extract_html_from_text(plain_text)
                if extracted_html:
                    return extracted_html
            
            return plain_text.strip()
        
        return ""
    else:
        # 单part邮件
        content_type = msg.get_content_type().lower()
        body = decode_part(msg)
        
        if not body:
            return ""
        
        # 如果声明为HTML，直接清理
        if content_type == 'text/html':
            return clean_html_text(body)
        
        # 即使声明为text/plain，也可能包含HTML（特殊格式的EML）
        # 先尝试提取HTML
        extracted_html = extract_html_from_text(body)
        if extracted_html:
            return extracted_html
        
        # 检查是否是邮件源码格式
        if (body.lstrip().startswith(('V8\n', 'From ', '>From ', 'From:', 'Return-Path:'))
            or 'Content-Type:' in body[:500]):
            # 这是邮件源码，尝试提取HTML
            extracted_html = extract_html_from_text(body)
            if extracted_html:
                return extracted_html
        
        return body.strip()

def post_process_ocr_text(text):
    """OCR文本后处理"""
    if not text or not text.strip():
        return ""
    # 移除多余的空白字符
    text = re.sub(r'\s+', ' ', text.strip())
    
    # 修复常见的OCR错误
    ocr_fixes = {
        '0': 'O',  # 数字0误识别为字母O
        '1': 'l',  # 数字1误识别为字母l
        '5': 'S',  # 数字5误识别为字母S
        '8': 'B',  # 数字8误识别为字母B
        '|': 'I',  # 竖线误识别为字母I
        'rn': 'm',  # rn误识别为m
        'cl': 'd',  # cl误识别为d
    }
    
    for wrong, correct in ocr_fixes.items():
        text = text.replace(wrong, correct)
    
    # 移除孤立的字符
    text = re.sub(r'\b[a-zA-Z]\b', '', text)
    
    return text.strip()

async def generate_final_summary_async(session, summary_parts):
    """异步生成最终摘要（对分页摘要进行二次总结）"""
    if not summary_parts:
        return "无法生成摘要"
    
    # 读取文档摘要提示词
    try:
        with open('文档摘要提示词.txt', 'r', encoding='utf-8') as f:
            prompt_template = f.read()
    except FileNotFoundError:
        # 如果文件不存在，使用默认提示词
        prompt_template = """你是一名资深文档分析专家。请根据以下内容生成详细的分析报告：

###1. 文章标题
- **标题**：【请根据内容提炼或者直接使用原文标题】

###2. 文章基本信息分析
- **类型/体裁**：【例如：技术文档、系统日志、新闻报导、说明文等】
- **分类**：【例如：信息技术、文件管理、国际关系、网络安全等】
- **涉及国家和人物**：【列出文章中出现的国家、组织、人物姓名及其职务或身份】

###3. 文章涉密程度
- **涉密程度**：【根据文章中是否出现"机密"、"秘密"、"非涉密"等字样进行判断，无则填写"未提及"】

###4. 文章概述
- **简介**：【简要概括文章的核心要素：任务、时间、地点、事件】
- **核心内容**：【分点详细阐述文章内容】
- **核心观点/结论**：【总结文章表达的主要观点、立场或得出的结论】

###5. 重点国家/实体分析
- **涉及的主要国家/实体**：【文档最核心的国家或组织】
- **相关内容分析**：【详细说明该国家/实体在文中的具体行为、角色和影响】

###6. 相关方分析（仅当涉及多个国家或实体时填写）
- **未来行动预测**：【基于文章内容，推断相关方未来可能采取的行动或策略】
- **关系走向分析**：【分析文章内容对相关方之间关系的潜在影响】
- **涉及中美**：【分析文章内容对中国和美国的影响】

###7. 专业名词解释
- **【术语1】**：【解释】
- **【术语2】**：【解释】

###8. 补充说明
- **分析逻辑**：【简要说明你得出以上结论的推理过程和分析依据】
- **假设与局限**：【说明本次分析基于哪些假设，以及存在哪些局限性】"""

    # 合并所有分页摘要
    combined_summary = '\n\n'.join(summary_parts)
    
    # 生成二次总结的提示词
    final_prompt = f"""{prompt_template}

请对以下分页摘要进行综合分析，生成一份完整的文档分析报告。这些摘要来自同一文档的不同页面，请整合所有信息，确保报告的一致性和完整性：

{combined_summary}

请严格按照上述模板格式生成最终的分析报告。"""
    
    return remove_think_tags(await ollama_generate_async(session, final_prompt))

async def process_page_data_async(session, page_data):
    """异步处理单个页面数据（用于并行扩展）"""
    text = page_data['text']
    tables = page_data.get('tables', [])
    is_ocr_content = page_data.get('is_ocr', False)
    
    if not text.strip():
        return {'translated_text': "", 'summary': "", 'translated_tables': [], 'is_ocr': is_ocr_content}
    
    try:
        translated_text = remove_think_tags(await translate_text_async(session, text))
        
        # 如果是OCR内容且配置为跳过摘要，则不生成摘要
        if is_ocr_content and OCR_CONFIG['skip_ocr_summary']:
            summary = ""
        else:
            summary = remove_think_tags(await summarize_text_async(session, text))
        
        # 异步翻译表格
        translated_tables = []
        for table in tables:
            translated_table = []
            for row in table:
                translated_row_tasks = [translate_text_async(session, cell) if isinstance(cell, str) and cell.strip() else asyncio.sleep(0, result=cell) for cell in row]
                translated_row_results = await asyncio.gather(*translated_row_tasks)
                translated_row = [remove_think_tags(res) if isinstance(res, str) else res for res in translated_row_results]
                translated_table.append(translated_row)
            translated_tables.append(translated_table)
        
        return {
            'translated_text': translated_text, 
            'summary': summary, 
            'translated_tables': translated_tables,
            'is_ocr': is_ocr_content
        }
    except Exception as e:
        logging.error(f"处理页面数据出错: {e}")
        return {'translated_text': "", 'summary': "", 'translated_tables': [], 'is_ocr': is_ocr_content}

def process_text_chunks(text, chunk_size=2000):
    """将长文本分割成适合翻译的块"""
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

async def process_text_chunk_async(session, chunk_data):
    """异步处理单个文本块（用于并行扩展）"""
    chunk = chunk_data['text']
    chunk_type = chunk_data['type']
    if not chunk.strip():
        return {'translated_text': "", 'summary': "", 'type': chunk_type}
    try:
        translated_text = remove_think_tags(await translate_text_async(session, chunk))
        summary = remove_think_tags(await summarize_text_async(session, chunk))
        return {'translated_text': translated_text, 'summary': summary, 'type': chunk_type}
    except Exception as e:
        logging.error(f"处理文本块出错: {e}")
        return {'translated_text': "", 'summary': "", 'type': chunk_type}

def safe_parse_date(date_str):
    """安全解析日期并转换为无时区datetime"""
    try:
        if not date_str:
            return None
        dt = parsedate_to_datetime(date_str)
        return dt.astimezone(timezone.utc).replace(tzinfo=None)
    except Exception as e:
        print(f"日期解析失败: {date_str} - {str(e)}")
        return None

def extract_sender_name(from_header):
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

async def parse_eml_async(eml_path, output_base_dir):
    """异步解析单个EML文件"""
    with open(eml_path, 'rb') as f:
        msg = email.message_from_binary_file(f, policy=policy.default)
    
    print(f"正在处理: {eml_path}")
    mail_id = str(uuid.uuid4())
    
    headers = {
        'Subject': msg.get('Subject', ''),
        'From': msg.get('From', ''),
        'To': msg.get('To', ''),
        'Cc': msg.get('Cc', ''),
        'Bcc': msg.get('Bcc', ''),
        'Date': safe_parse_date(msg.get('Date')),
        'Message-ID': mail_id,
        'Attachments': []
    }
    
    filename = os.path.basename(eml_path)
    
    # 提取发件人名称作为文件夹名
    sender_name = extract_sender_name(headers['From'])
    user_output_dir = os.path.join(output_base_dir, f"{sender_name}_output")
    os.makedirs(user_output_dir, exist_ok=True)
    
    # 提取正文内容
    body_content = extract_body(msg)
    
    # 处理正文翻译和摘要（使用异步分块处理）
    body_translation = ""
    body_summary = ""
    if body_content and body_content.strip():
        try:
            # 将正文分割成块
            body_chunks = process_text_chunks(body_content, chunk_size=2000)
            
            async with aiohttp.ClientSession() as session:
                if len(body_chunks) == 1:
                    # 单块直接处理
                    body_translation = remove_think_tags(await translate_text_async(session, body_content))
                    body_summary = remove_think_tags(await summarize_text_async(session, body_content))
                else:
                    # 多块使用异步并发处理
                    chunk_data_list = [{'text': chunk, 'type': 'body'} for chunk in body_chunks]
                    process_tasks = [process_text_chunk_async(session, chunk_data) for chunk_data in chunk_data_list]
                    processed_chunks = await asyncio.gather(*process_tasks)
                    
                    # 合并翻译结果
                    translated_parts = [chunk['translated_text'] for chunk in processed_chunks if chunk['translated_text']]
                    body_translation = '\n\n'.join(translated_parts)
                    
                    # 合并摘要并生成最终摘要
                    summary_parts = [chunk['summary'] for chunk in processed_chunks if chunk['summary']]
                    if summary_parts:
                        body_summary = await generate_final_summary_async(session, summary_parts)
                    else:
                        body_summary = "无法生成摘要"
                    
        except Exception as e:
            logging.error(f"正文翻译失败: {e}")
    
    # 处理主题翻译
    subject_translation = ""
    if headers['Subject']:
        try:
            async with aiohttp.ClientSession() as session:
                subject_translation = remove_think_tags(await translate_text_async(session, headers['Subject']))
        except Exception as e:
            logging.error(f"主题翻译失败: {e}")
    
    # 生成文件名前缀（使用主题翻译）
    file_prefix = subject_translation if subject_translation else "邮件"
    # 清理文件名中的特殊字符
    file_prefix = re.sub(r'[<>:"/\\|?*]', '_', file_prefix)
    
    # 使用mail_id的前8位确保文件名唯一性，避免相同主题的邮件覆盖
    mail_id_short = mail_id.replace('-', '')[:8]
    
    # 根据操作系统确定文件名长度限制
    # Linux: 255字节（UTF-8编码下，中文约3字节/字符，英文1字节/字符）
    # Windows: 255字符
    is_linux = platform.system().lower() in ('linux', 'darwin')  # Linux或macOS
    if is_linux:
        # Linux使用字节数限制（255字节）
        # 考虑UTF-8编码：中文字符约3字节，英文/数字1字节
        # 保守估计：假设平均2字节/字符，则255字节约127字符，为安全起见限制在120字符
        max_filename_bytes = 250  # 预留安全余量（255字节限制）
        max_prefix_chars = 180  # 前缀字符数限制（保守估计）
    else:
        # Windows使用字符数限制（255字符）
        max_filename_bytes = None  # Windows不限制字节数
        max_prefix_chars = 200  # 前缀字符数限制
    
    # 限制前缀长度
    file_prefix = file_prefix[:max_prefix_chars] if len(file_prefix) > max_prefix_chars else file_prefix
    
    # 生成最终文件名，确保不超过系统文件名限制
    def make_safe_filename(prefix, mail_id_str, suffix_name):
        """生成安全的文件名，确保不超过系统限制
        
        Args:
            prefix: 文件名前缀（主题翻译）
            mail_id_str: 邮件ID短字符串（8位）
            suffix_name: 后缀名称（"原文"/"翻译"/"摘要"）
        
        Returns:
            安全的文件名，不超过系统限制
        """
        filename = f"{prefix}_{mail_id_str}_{suffix_name}.md"
        
        if is_linux:
            # Linux: 检查字节数
            filename_bytes = len(filename.encode('utf-8'))
            if filename_bytes > max_filename_bytes:
                # 如果超长，缩短前缀（按字节数计算）
                suffix_bytes = len(f"_{mail_id_str}_{suffix_name}.md".encode('utf-8'))
                available_bytes = max_filename_bytes - suffix_bytes - 10  # 预留10字节安全余量
                
                # 逐步缩短前缀直到满足字节数限制
                prefix_bytes = len(prefix.encode('utf-8'))
                if prefix_bytes > available_bytes:
                    # 二进制搜索合适的长度
                    low, high = 1, len(prefix)
                    while low < high:
                        mid = (low + high + 1) // 2
                        test_prefix = prefix[:mid]
                        test_bytes = len(test_prefix.encode('utf-8'))
                        if test_bytes <= available_bytes:
                            low = mid
                        else:
                            high = mid - 1
                    prefix = prefix[:low]
                filename = f"{prefix}_{mail_id_str}_{suffix_name}.md"
        else:
            # Windows: 检查字符数
            if len(filename) > 200:
                # 如果超长，缩短前缀
                suffix_length = len(f"_{mail_id_str}_{suffix_name}.md")
                available_length = 200 - suffix_length
                prefix = prefix[:max(1, available_length)]
                filename = f"{prefix}_{mail_id_str}_{suffix_name}.md"
        
        return filename
    
    # 保存邮件内容到MD文件
    md_content = create_mail_md_content(
        headers, body_content, body_translation, body_summary, subject_translation
    )
    md_filename = os.path.join(user_output_dir, f"{mail_id}.md")
    with open(md_filename, 'w', encoding='utf-8') as f:
        f.write(md_content)
    
    # 保存正文原文MD文件（加入mail_id确保唯一性）
    original_content = create_original_content_md(headers, body_content, subject_translation)
    original_filename = os.path.join(user_output_dir, make_safe_filename(file_prefix, mail_id_short, "原文"))
    with open(original_filename, 'w', encoding='utf-8') as f:
        f.write(original_content)
    
    # 保存正文翻译MD文件（加入mail_id确保唯一性）
    translation_content = create_translation_md(headers, body_translation, subject_translation)
    translation_filename = os.path.join(user_output_dir, make_safe_filename(file_prefix, mail_id_short, "翻译"))
    with open(translation_filename, 'w', encoding='utf-8') as f:
        f.write(translation_content)
    
    # 保存正文摘要MD文件（加入mail_id确保唯一性）
    summary_content = create_summary_md(headers, body_summary, subject_translation)
    summary_filename = os.path.join(user_output_dir, make_safe_filename(file_prefix, mail_id_short, "摘要"))
    with open(summary_filename, 'w', encoding='utf-8') as f:
        f.write(summary_content)
    
    # 处理附件
    attachment_dir, attachment_names, attachment_results = await save_attachments(msg, mail_id, user_output_dir)
    headers['Attachments'] = attachment_names
    
    # 计算相对路径
    # 注意：Original_EML_Path需要相对于Excel所在位置（output_base_dir的父目录）
    output_base_abs = os.path.abspath(output_base_dir)
    output_parent = os.path.dirname(output_base_abs)
    
    # 处理附件处理结果，生成链接信息
    # 与保存时保持一致的处理结果目录（含mail_id子目录）
    mail_id_short = str(mail_id).replace('-', '')[:8]
    attachment_processed_dir = os.path.join(user_output_dir, "attachments_processed", mail_id_short)
    attachment_links_info = []  # 存储附件处理结果链接信息
    
    for i, result in enumerate(attachment_results):
        if result.get('status') == 'processed':
            def _to_output_rel(p):
                if not p:
                    return ''
                # result中的路径是相对于attachment_processed_dir的相对路径
                abs_p = p if os.path.isabs(p) else os.path.join(attachment_processed_dir, p)
                return os.path.relpath(abs_p, output_base_dir)

            attachment_info = {
                'name': attachment_names[i] if i < len(attachment_names) else f"附件{i+1}",
                'md_path': _to_output_rel(result.get('md_path', '')),
                'md_translation_path': _to_output_rel(result.get('md_translation_path', '')),
                'md_summary_path': _to_output_rel(result.get('md_summary_path', '')),
            }
            attachment_links_info.append(attachment_info)
    
    return {
        'filename': filename,
        **headers,
        'Sender_Name': sender_name,
        'MD_File_Path': os.path.relpath(md_filename, output_base_dir),
        'Original_File_Path': os.path.relpath(original_filename, output_base_dir),
        'Translation_File_Path': os.path.relpath(translation_filename, output_base_dir),
        'Summary_File_Path': os.path.relpath(summary_filename, output_base_dir),
        'Attachments_Dir': os.path.relpath(attachment_dir, output_base_dir) if attachment_dir else "",
        'Original_EML_Path': os.path.relpath(eml_path, output_parent),  # 相对于Excel位置
        'Body_Translation': body_translation,
        'Body_Summary': body_summary,
        'Subject_Translation': subject_translation,
        'File_Prefix': file_prefix,
        'Attachment_Results': attachment_links_info  # 附件处理结果信息
    }

def create_mail_md_content(headers, body_content, body_translation, body_summary, subject_translation):
    """创建邮件的MD文件内容"""
    md_content = f"""# 邮件详情

## 基本信息
- **主题**: {headers['Subject']}
- **主题翻译**: {subject_translation}
- **发件人**: {headers['From']}
- **收件人**: {headers['To']}
- **抄送方**: {headers['Cc']}
- **暗送方**: {headers['Bcc']}
- **发送时间**: {headers['Date']}
- **邮件ID**: {headers['Message-ID']}

## 正文内容
```
{body_content or '无正文内容'}
```

## 正文翻译
```
{body_translation or '无翻译内容'}
```

## 正文摘要
{body_summary or '无摘要内容'}

## 附件信息
"""
    
    if headers['Attachments']:
        for attachment in headers['Attachments']:
            md_content += f"- {attachment}\n"
    else:
        md_content += "- 无附件\n"
    
    return md_content

def create_original_content_md(headers, body_content, subject_translation):
    """创建正文原文MD文件"""
    md_content = f"""# 邮件正文原文

## 基本信息
- **主题**: {headers['Subject']}
- **主题翻译**: {subject_translation}
- **发件人**: {headers['From']}
- **收件人**: {headers['To']}
- **发送时间**: {headers['Date']}

## 正文内容
```
{body_content or '无正文内容'}
```
"""
    return md_content

def create_translation_md(headers, body_translation, subject_translation):
    """创建正文翻译MD文件"""
    md_content = f"""# 邮件正文翻译

## 基本信息
- **主题**: {headers['Subject']}
- **主题翻译**: {subject_translation}
- **发件人**: {headers['From']}
- **收件人**: {headers['To']}
- **发送时间**: {headers['Date']}

## 正文翻译
```
{body_translation or '无翻译内容'}
```
"""
    return md_content

def create_summary_md(headers, body_summary, subject_translation):
    """创建正文摘要MD文件"""
    md_content = f"""# 邮件正文摘要

## 基本信息
- **主题**: {headers['Subject']}
- **主题翻译**: {subject_translation}
- **发件人**: {headers['From']}
- **收件人**: {headers['To']}
- **发送时间**: {headers['Date']}

## 正文摘要
{body_summary or '无摘要内容'}
"""
    return md_content

async def save_attachments(msg, mail_id, user_output_dir, parent_msg_id=None):
    """保存附件并处理文档类附件（按邮件分子目录，避免同名覆盖）
    
    Args:
        msg: 邮件消息对象
        mail_id: 邮件ID
        user_output_dir: 用户输出目录
        parent_msg_id: 父邮件ID（用于嵌套邮件）
    """
    mail_id_short = str(mail_id).replace('-', '')[:8]
    # 为当前邮件创建独立子目录，防止不同邮件的同名附件互相覆盖
    if parent_msg_id:
        # 如果是嵌套邮件，使用父邮件ID创建子目录
        parent_id_short = str(parent_msg_id).replace('-', '')[:8]
        attachment_dir = os.path.join(user_output_dir, "attachments", parent_id_short, f"nested_{mail_id_short}")
    else:
        attachment_dir = os.path.join(user_output_dir, "attachments", mail_id_short)
    
    os.makedirs(attachment_dir, exist_ok=True)
    
    # 创建对应的处理结果子目录
    if parent_msg_id:
        attachment_processed_dir = os.path.join(user_output_dir, "attachments_processed", parent_id_short, f"nested_{mail_id_short}")
    else:
        attachment_processed_dir = os.path.join(user_output_dir, "attachments_processed", mail_id_short)
    
    os.makedirs(attachment_processed_dir, exist_ok=True)
    
    # 预扫描 HTML 正文，收集被页面引用的资源（cid 与 content-location）以便跳过
    referenced_cids = set()
    referenced_locs = set()
    root_is_related = (msg.get_content_type() or "").lower().startswith("multipart/related")
    try:
        for part in msg.walk():
            if part.get_content_type() == 'text/html':
                try:
                    html_bytes = part.get_payload(decode=True) or b""
                    html_str = html_bytes.decode(part.get_content_charset() or 'utf-8', errors='ignore')
                except Exception:
                    html_str = ''
                if html_str:
                    # 提取 cid: 与普通 URL 中的 content-id 引用
                    for m in re.findall(r"cid:([\w\-\.@]+)", html_str, flags=re.IGNORECASE):
                        referenced_cids.add(m.strip('<> '))
                    for m in re.findall(r"(?is)(?:src|href)=[\"']([^\"']+)[\"']", html_str):
                        referenced_locs.add(m.strip())
    except Exception:
        pass

    attachment_names = []
    attachment_results = []
    
    # 定义文本和HTML内容类型，这些不应该作为附件保存
    text_content_types = {'text/plain', 'text/html', 'text/css', 'text/javascript'}
    
    # 保存所有部分的信息用于调试
    parts_info = []
    for i, part in enumerate(msg.walk()):
        part_type = part.get_content_type()
        part_disposition = part.get_content_disposition()
        part_filename = part.get_filename()
        content_id = part.get('Content-ID', '').strip('<>')
        
        # 记录部分信息
        part_info = {
            'index': i,
            'type': part_type,
            'filename': part_filename,
            'disposition': part_disposition,
            'content_id': content_id,
            'is_multipart': part.is_multipart(),
            'size': len(part.get_payload(decode=True)) if not part.is_multipart() else 0
        }
        parts_info.append(part_info)
        
        # 记录详细信息
        logging.info(f"部分 {i}: type={part_type}, filename={part_filename}, "
                   f"disposition={part_disposition}, id={content_id}, "
                   f"is_multipart={part.is_multipart()}, size={part_info['size']} bytes")
    
    # 记录所有部分的摘要信息
    logging.info("邮件部分摘要:")
    for info in parts_info:
        logging.info(f"- 部分 {info['index']}: type={info['type']}, "
                   f"filename={info['filename']}, size={info['size']} bytes")
    
    # 处理每个部分
    for i, part in enumerate(msg.walk()):
        if part.is_multipart():
            # 记录多部分容器的信息
            part_type = part.get_content_type()
            logging.info(f"处理多部分容器 [{i}]: {part_type}")
            
            # 对于多部分容器，直接处理其子部分
            if part_type not in ['multipart/alternative']:
                logging.info(f"- 处理 {part_type} 的子部分")
                continue
            else:
                logging.info(f"- 跳过 {part_type} 容器，处理其子部分")
                continue

        # 获取部分信息
        content_disposition = part.get_content_disposition()
        content_type = (part.get_content_type() or '').lower()
        filename = part.get_filename()
        content_id = part.get('Content-ID', '').strip('<>')
        
        # 调试日志
        logging.info(f"\n=== 处理部分 [{i}] ===")
        logging.info(f"类型: {content_type}")
        logging.info(f"文件名: {filename}")
        logging.info(f"Content-Disposition: {content_disposition}")
        logging.info(f"Content-ID: {content_id}")
        
        # 判断是否为附件：
        # 1. 任何有 content-disposition 的部分都视为附件
        # 2. 任何有文件名的部分都视为附件
        # 3. 任何有 Content-ID 且不是内联资源的部分
        # 4. 任何 message/* 类型的部分（嵌套邮件）
        # 5. 任何非文本类型的部分（除非是内联文本）
        is_attachment = False
        
        # 记录部分内容的前100个字符（用于调试）
        try:
            payload = part.get_payload(decode=True)
            if payload:
                sample = str(payload[:100])
                logging.info(f"内容预览: {sample}...")
        except Exception as e:
            logging.warning(f"无法获取部分内容: {str(e)}")
        
        # 记录所有头部信息（用于调试）
        for header in part.keys():
            logging.debug(f"头部 {header}: {part[header]}")
        
        # 1. 检查 content-disposition
        if content_disposition:
            is_attachment = True
            logging.info(f"- 通过 content-disposition 识别为附件: {content_disposition}")
        
        # 2. 检查有文件名的部分
        if not is_attachment and filename:
            is_attachment = True
            logging.info(f"- 通过文件名识别为附件: {filename} (type: {content_type})")
        
        # 3. 检查内嵌资源（有Content-ID且不在HTML引用中）
        if not is_attachment and content_id:
            is_inline = content_id in referenced_cids
            is_attachment = not is_inline
            if is_attachment:
                logging.info(f"- 通过 Content-ID 识别为内嵌资源: {content_id}")
                if not filename:
                    # 为内嵌资源生成文件名
                    ext = mimetypes.guess_extension(content_type) or '.bin'
                    filename = f"embedded_{content_id[:8]}{ext}"
                    logging.info(f"- 为内嵌资源生成文件名: {filename}")
        
        # 4. 检查嵌套邮件
        if not is_attachment and content_type.startswith('message/'):
            is_attachment = True
            logging.info(f"- 识别为嵌套邮件: {content_type}")
            if not filename:
                filename = f"embedded_{len(attachment_names) + 1}.eml"
                logging.info(f"- 为嵌套邮件生成文件名: {filename}")
        
        # 5. 检查非文本类型的内容
        if not is_attachment and content_type and not content_type.startswith(('text/', 'multipart/')):
            is_attachment = True
            logging.info(f"- 通过非文本类型识别为附件: {content_type}")
            if not filename:
                ext = mimetypes.guess_extension(content_type) or '.bin'
                filename = f"attachment_{len(attachment_names) + 1}{ext}"
                logging.info(f"- 生成附件文件名: {filename}")
        
        # 6. 特殊处理：某些邮件客户端可能不会设置content-disposition但确实是附件
        if not is_attachment and content_type and any(
            content_type.startswith(prefix) 
            for prefix in ['application/', 'image/', 'video/', 'audio/']
        ):
            is_attachment = True
            logging.info(f"- 通过特定内容类型识别为附件: {content_type}")
            if not filename:
                ext = mimetypes.guess_extension(content_type) or '.bin'
                filename = f"attachment_{len(attachment_names) + 1}{ext}"
                logging.info(f"- 生成附件文件名: {filename}")
        
        # 7. 如果仍然不是附件，但内容看起来像二进制数据
        if not is_attachment and payload and len(payload) > 0:
            try:
                # 尝试解码为文本，如果失败则可能是二进制文件
                payload.decode('utf-8')
            except UnicodeDecodeError:
                is_attachment = True
                logging.info("- 检测到二进制内容，识别为附件")
                if not filename:
                    ext = mimetypes.guess_extension(content_type) or '.bin'
                    filename = f"binary_{len(attachment_names) + 1}{ext}"
                    logging.info(f"- 为二进制内容生成文件名: {filename}")
        
        # 记录未识别的部分（用于调试）
        if not is_attachment and filename and content_type not in text_content_types:
            logging.warning(f"未识别为附件的部分: {filename} ({content_type})")
        elif not is_attachment and content_type and not content_type.startswith(('text/', 'multipart/')):
            logging.warning(f"未识别为附件的非文本部分: {content_type}")
        
        # 确保 filename 不为空
        if is_attachment and not filename:
            ext = mimetypes.guess_extension(content_type) or '.bin'
            filename = f"attachment_{len(attachment_names) + 1}{ext}"
            logging.warning(f"- 为未命名附件生成文件名: {filename}")
        
        # 记录未识别的部分（用于调试）
        if not is_attachment and filename and content_type not in text_content_types:
            logging.debug(f"未识别为附件的部分: {filename} ({content_type})")
        
        if is_attachment:
            # 如果没有文件名，根据 Content-ID 或 Content-Type 生成文件名
            if not filename:
                content_id = part.get('Content-ID', '').strip('<>')
                if content_id:
                    # 尝试从 Content-Type 获取扩展名
                    ext = ''
                    if 'image/' in content_type:
                        if 'png' in content_type:
                            ext = '.png'
                        elif 'jpeg' in content_type or 'jpg' in content_type:
                            ext = '.jpg'
                        elif 'gif' in content_type:
                            ext = '.gif'
                        else:
                            ext = '.img'
                    elif 'application/' in content_type:
                        if 'pdf' in content_type:
                            ext = '.pdf'
                        elif 'zip' in content_type:
                            ext = '.zip'
                        else:
                            ext = '.bin'
                    filename = f"{content_id}{ext}" if ext else f"{content_id}.bin"
                else:
                    # 既没有文件名也没有 Content-ID，使用序号
                    filename = f"attachment_{len(attachment_names) + 1}"
                    if content_type.startswith('image/'):
                        if 'png' in content_type:
                            filename += '.png'
                        elif 'jpeg' in content_type or 'jpg' in content_type:
                            filename += '.jpg'
                        elif 'gif' in content_type:
                            filename += '.gif'
                    elif content_type.startswith('application/pdf'):
                        filename += '.pdf'
            
            if filename:
                # 清理文件名中的路径分隔符，防止路径遍历
                filename = os.path.basename(filename)
                filename = safe_filename(filename)
                
                # 解决同一邮件内重复文件名：存在则追加计数后缀
                base, ext = os.path.splitext(filename)
                candidate = filename
                filepath = os.path.join(attachment_dir, candidate)
                counter = 1
                while os.path.exists(filepath):
                    candidate = f"{base}_{counter}{ext}"
                    filepath = os.path.join(attachment_dir, candidate)
                    counter += 1
                
                # 保存原始附件
                try:
                    payload = part.get_payload(decode=True)
                    if payload:
                        with open(filepath, 'wb') as f:
                            f.write(payload)
                        attachment_names.append(candidate)
                        logging.info(f"保存附件: {candidate} (类型: {content_type}, disposition: {content_disposition})")
                        
                        # 处理文档类附件（图片、PDF、DOCX等）
                        try:
                            # 获取文件扩展名
                            _, ext = os.path.splitext(candidate)
                            ext = ext.lower()
                            
                            if ext == '.eml':
                                # 对于嵌套的EML文件，先保存原始文件，然后递归处理
                                nested_mail_id = str(uuid.uuid4())
                                nested_attachment_dir = os.path.join(attachment_dir, f"nested_{nested_mail_id}")
                                os.makedirs(nested_attachment_dir, exist_ok=True)
                                
                                # 保存原始EML文件
                                nested_eml_path = os.path.join(nested_attachment_dir, candidate)
                                with open(nested_eml_path, 'wb') as f:
                                    f.write(payload)
                                
                                # 递归处理嵌套的EML文件
                                with open(nested_eml_path, 'rb') as f:
                                    nested_msg = email.message_from_binary_file(f, policy=policy.default)
                                    
                                # 处理嵌套邮件中的附件
                                nested_att_dir, nested_att_names, nested_att_results = await save_attachments(
                                    nested_msg, nested_mail_id, user_output_dir, parent_msg_id=mail_id
                                )
                                
                                # 添加嵌套附件的处理结果
                                result = {
                                    'filename': candidate,
                                    'file_type': ext,
                                    'status': 'processed',
                                    'summary': f'嵌套EML文件，包含 {len(nested_att_names)} 个附件',
                                    'md_path': os.path.relpath(nested_eml_path, user_output_dir),
                                    'md_translation_path': '',
                                    'md_summary_path': '',
                                    'nested_attachments': nested_att_names,
                                    'nested_attachment_dir': os.path.relpath(nested_att_dir, user_output_dir)
                                }
                                attachment_results.append(result)
                                logging.info(f"嵌套EML附件处理完成: {candidate} - 包含 {len(nested_att_names)} 个嵌套附件")
                            else:
                                # 处理普通附件
                                result = await process_attachment_file_async(filepath, attachment_processed_dir)
                                attachment_results.append(result)
                                logging.info(f"附件处理结果: {candidate} - {result['status']} - {result['summary']}")
                                
                        except Exception as e:
                            logging.warning(f"附件处理失败: {candidate} - {str(e)}")
                            # 即使处理失败，也添加一个空结果以保持索引一致
                            attachment_results.append({
                                'status': 'error',
                                'summary': f'处理失败: {str(e)}',
                                'md_path': '',
                                'md_translation_path': '',
                                'md_summary_path': ''
                            })
                except Exception as e:
                    logging.error(f"保存附件失败: {filename} - {str(e)}")
    
    return attachment_dir, attachment_names, attachment_results

# 邮件附件处理功能（保留文档处理能力用于处理邮件附件）
def is_image_page(page):
    """判断是否为图片页面"""
    try:
        image_list = page.get_images()
        text = page.get_text("text")
        return len(image_list) > 0 and len(text.strip()) < 50
    except Exception:
        return False

def perform_ocr_with_engines(img, ocr_lang="eng"):
    """使用OCR引擎识别图片文字（优化版）"""
    text = ""
    confidence = 0
    
    if OCR_CONFIG['preferred_engine'] == 'pytesseract':
        try:
            import pytesseract
            tesseract_config = OCR_CONFIG.get('tesseract_config', '--oem 1 --psm 6')
            text = pytesseract.image_to_string(img, lang=ocr_lang, config=tesseract_config)
            
            try:
                data = pytesseract.image_to_data(img, lang=ocr_lang, config=tesseract_config, output_type=pytesseract.Output.DICT)
                confidences = [int(conf) for conf in data['conf'] if int(conf) > 0]
                if confidences:
                    confidence = sum(confidences) / len(confidences)
            except:
                confidence = 70
            
            if text.strip() and confidence >= OCR_CONFIG['min_confidence']:
                if OCR_CONFIG['post_process']:
                    text = post_process_ocr_text(text)
                return text.strip()
        except Exception:
            pass
    elif OCR_CONFIG['fallback_engine'] == 'pytesseract' and OCR_CONFIG['preferred_engine'] != 'pytesseract':
        try:
            import pytesseract
            tesseract_config = OCR_CONFIG.get('tesseract_config', '--oem 1 --psm 6')
            text = pytesseract.image_to_string(img, lang=ocr_lang, config=tesseract_config)
            
            try:
                data = pytesseract.image_to_data(img, lang=ocr_lang, config=tesseract_config, output_type=pytesseract.Output.DICT)
                confidences = [int(conf) for conf in data['conf'] if int(conf) > 0]
                if confidences:
                    confidence = sum(confidences) / len(confidences)
            except:
                confidence = 70
            
            if text.strip() and confidence >= OCR_CONFIG['min_confidence']:
                if OCR_CONFIG['post_process']:
                    text = post_process_ocr_text(text)
                return text.strip()
        except Exception:
            pass
    
    return ""

def extract_all_pdf_pages(pdf_path, ocr_lang="eng"):
    """提取PDF所有页面的文本（优化版）"""
    page_datas = []
    try:
        doc = fitz.open(pdf_path)
        for page_num in range(len(doc)):
            page = doc[page_num]
            text = ""
            is_ocr_content = False
            
            try:
                text = page.get_text("text")
            except Exception:
                pass
            
            # 如果文本为空或判断为图片页面，使用OCR
            if not text.strip() or is_image_page(page):
                is_ocr_content = True
                try:
                    # 首先尝试使用PyMuPDF内置OCR
                    try:
                        if hasattr(fitz, '__version__') and version.parse(fitz.__version__) >= version.parse('1.23.0'):
                            tp = page.get_textpage_ocr(lang=ocr_lang)
                        else:
                            tp = page.get_textpage_ocr()
                    except TypeError:
                        tp = page.get_textpage_ocr()
                    text = page.get_text(textpage=tp)
                except Exception:
                    pass
                
                # 如果内置OCR失败，使用外部OCR引擎
                if not text.strip():
                    try:
                        pix = page.get_pixmap(dpi=OCR_CONFIG['dpi'])
                        img_bytes = pix.tobytes("png")
                        img = Image.open(io.BytesIO(img_bytes))
                        
                        # 图像增强处理
                        if OCR_CONFIG['image_enhancement']:
                            # 转换为灰度图
                            img = img.convert("L")
                            # 自动对比度调整
                            img = ImageOps.autocontrast(img)
                            # 二值化处理
                            img = img.point(lambda x: 0 if x < 180 else 255, '1')
                            # 中值滤波去噪
                            img = img.filter(ImageFilter.MedianFilter(size=3))
                            # 锐化处理
                            img = img.filter(ImageFilter.SHARPEN)
                        
                        text = perform_ocr_with_engines(img, ocr_lang)
                    except Exception as e:
                        logging.warning(f"页面 {page_num + 1} OCR处理失败: {e}")
                        text = ""
            
            # 提取表格数据
            try:
                tables = page.find_tables()
                table_data = [table.extract() for table in tables]
            except Exception:
                table_data = []
            
            page_datas.append({
                'text': text.strip() if text else "", 
                'tables': table_data,
                'is_ocr': is_ocr_content,
                'page_num': page_num + 1
            })
        
        doc.close()
    except Exception as e:
        logging.error(f"PDF处理失败: {e}")
    
    return page_datas

def extract_docx_text(docx_path):
    """提取DOCX文件文本"""
    try:
        doc = Document(docx_path)
        text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
        return text.strip() if text.strip() else None
    except Exception as e:
        logging.error(f"解析DOCX出错: {docx_path}，错误信息: {e}")
        return None

def extract_pptx_text(pptx_path):
    """提取PPTX文件文本"""
    try:
        prs = Presentation(pptx_path)
        text = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    t = shape.text.strip()
                    if t:
                        text.append(t)
        return "\n".join(text) if text else None
    except Exception as e:
        logging.error(f"解析PPTX出错: {pptx_path}，错误信息: {e}")
        return None

def detect_ocr_language(file_path, sample_pages=2):
    """检测OCR语言"""
    name = os.path.basename(file_path).lower()
    if any(x in name for x in ["zh", "chinese", "中文"]):
        return "chi_sim"
    if any(x in name for x in ["en", "english", "英文"]):
        return "eng"
    try:
        import fitz
        doc = fitz.open(file_path)
        text = ""
        for i in range(min(sample_pages, len(doc))):
            page = doc[i]
            try:
                text += page.get_text("text")
            except Exception:
                continue
        doc.close()
        if not text.strip():
            return "eng"
        zh_count = sum(1 for c in text if '\u4e00' <= c <= '\u9fff')
        en_count = sum(1 for c in text if c.isalpha())
        if zh_count > 10 and zh_count > en_count:
            return "chi_sim"
        elif en_count > 10:
            return "eng"
        else:
            return "chi_sim" if zh_count > 0 else "eng"
    except Exception:
        return "eng"

async def process_attachment_file_async(file_path, output_dir):
    """异步处理单个附件文件，与文档处理脚本保持一致"""
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    ext = os.path.splitext(file_path)[1].lower()
    
    # 只处理支持的文档/图片/邮件格式
    supported_extensions = ('.pdf', '.docx', '.pptx', '.html', '.htm',
                            '.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.gif',
                            '.eml')
    
    result = {
        'filename': os.path.basename(file_path),
        'file_type': ext,
        'status': 'skipped',
        'summary': '非文档格式，已跳过处理',
        'md_path': '',
        'md_translation_path': '',
        'md_summary_path': ''
    }
    
    if ext not in supported_extensions:
        return result
    
    # 生成MD文件路径
    md_path = os.path.join(output_dir, f"{base_name}.md")
    md_translation_path = os.path.join(output_dir, f"{base_name}_翻译.md")
    md_summary_path = os.path.join(output_dir, f"{base_name}_总结.md")
    
    # 检查输出文件是否存在
    if os.path.exists(md_path) and os.path.exists(md_translation_path) and os.path.exists(md_summary_path):
        result['status'] = 'already_processed'
        result['summary'] = '文件已存在，跳过处理'
        result['md_path'] = os.path.relpath(md_path, output_dir)
        result['md_translation_path'] = os.path.relpath(md_translation_path, output_dir)
        result['md_summary_path'] = os.path.relpath(md_summary_path, output_dir)
        return result
    
    text = ""
    try:
        if ext == ".eml":
            # 递归处理EML附件，输出到当前附件处理目录
            record = await parse_eml_async(file_path, output_dir)
            # 返回主MD路径（如果有）
            if record and record.get('MD_File_Path'):
                result['status'] = 'processed'
                result['summary'] = 'EML附件已处理'
                result['md_path'] = os.path.relpath(os.path.join(output_dir, record['MD_File_Path']), output_dir)
                result['md_translation_path'] = ''
                result['md_summary_path'] = ''
                return result
            else:
                result['status'] = 'processed'
                result['summary'] = 'EML附件已处理（无MD）'
                return result
        
        if ext == ".pdf":
            ocr_lang = detect_ocr_language(file_path)
            page_datas = extract_all_pdf_pages(file_path, ocr_lang=ocr_lang)
            if page_datas:
                text = "\n\n".join([data['text'] for data in page_datas if data['text']])
                
        elif ext == ".docx":
            text = extract_docx_text(file_path)
            
        elif ext == ".pptx":
            text = extract_pptx_text(file_path)
        
        elif ext in (".html", ".htm"):
            # 读取HTML并转换为纯文本
            raw = None
            try:
                with open(file_path, 'rb') as f:
                    raw = f.read()
            except Exception:
                raw = None
            html_str = ""
            if raw is not None:
                try:
                    html_str = raw.decode('utf-8')
                except Exception:
                    try:
                        html_str = raw.decode('gb18030', errors='ignore')
                    except Exception:
                        html_str = raw.decode('latin-1', errors='ignore')
            else:
                try:
                    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                        html_str = f.read()
                except Exception:
                    html_str = ""
            text = clean_html_text(html_str) if html_str else ""
        
        elif ext in ('.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.gif'):
            # 图片OCR：仅提取正文与翻译，不生成摘要
            try:
                img = Image.open(file_path)
                ocr_config = config.get_ocr_config()
                if ocr_config.get('image_enhancement'):
                    img = img.convert('L')
                    img = ImageOps.autocontrast(img)
                    img = img.point(lambda x: 0 if x < 180 else 255, '1')
                    img = img.filter(ImageFilter.MedianFilter(size=3))
                    img = img.filter(ImageFilter.SHARPEN)
                text = perform_ocr_with_engines(img, ocr_lang=detect_ocr_language(file_path)) or ""
            except Exception as e:
                logging.warning(f"图片OCR失败: {file_path} - {e}")
                text = ""
            
        if not text or not text.strip():
            result['status'] = 'no_content'
            result['summary'] = '无法提取文本内容'
            return result
            
        # 保存原始MD文件
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(f"# {base_name}\n\n")
            f.write(text)
        
        # 使用异步分块处理翻译和摘要
        try:
            async with aiohttp.ClientSession() as session:
                if ext == ".pdf":
                    # PDF文件使用分页处理
                    page_datas = extract_all_pdf_pages(file_path, ocr_lang=detect_ocr_language(file_path))
                    if page_datas:
                        process_tasks = [process_page_data_async(session, page_data) for page_data in page_datas]
                        processed_page_datas = await asyncio.gather(*process_tasks)
                        
                        # 合并翻译结果
                        translated_parts = []
                        for i, processed_data in enumerate(processed_page_datas):
                            if processed_data['translated_text']:
                                page_info = f"=== 第{processed_data.get('page_num', i+1)}页"
                                if processed_data.get('is_ocr', False):
                                    page_info += " (OCR内容)"
                                page_info += " ==="
                                translated_parts.append(f"{page_info}\n{processed_data['translated_text']}")
                        
                        translated_text = '\n\n'.join(translated_parts)
                        
                        # 使用二次总结功能生成最终摘要
                        summary_parts = [data['summary'] for data in processed_page_datas if data['summary']]
                        if summary_parts:
                            summary_text = await generate_final_summary_async(session, summary_parts)
                        else:
                            summary_text = "无法生成摘要"
                    else:
                        # 如果分页失败，使用分块处理
                        text_chunks = process_text_chunks(text, chunk_size=2000)
                        if len(text_chunks) == 1:
                            translated_text = remove_think_tags(await translate_text_async(session, text))
                            summary_text = remove_think_tags(await summarize_text_async(session, text))
                        else:
                            chunk_data_list = [{'text': chunk, 'type': 'attachment'} for chunk in text_chunks]
                            process_tasks = [process_text_chunk_async(session, chunk_data) for chunk_data in chunk_data_list]
                            processed_chunks = await asyncio.gather(*process_tasks)
                            
                            translated_parts = [chunk['translated_text'] for chunk in processed_chunks if chunk['translated_text']]
                            translated_text = '\n\n'.join(translated_parts)
                            
                            summary_parts = [chunk['summary'] for chunk in processed_chunks if chunk['summary']]
                            if summary_parts:
                                summary_text = await generate_final_summary_async(session, summary_parts)
                            else:
                                summary_text = "无法生成摘要"
                elif ext in (".html", ".htm"):
                    # HTML附件：直接按普通文本分块处理
                    text_chunks = process_text_chunks(text, chunk_size=2000)
                    if len(text_chunks) == 1:
                        translated_text = remove_think_tags(await translate_text_async(session, text))
                        summary_text = remove_think_tags(await summarize_text_async(session, text))
                    else:
                        chunk_data_list = [{'text': chunk, 'type': 'attachment'} for chunk in text_chunks]
                        process_tasks = [process_text_chunk_async(session, chunk_data) for chunk_data in chunk_data_list]
                        processed_chunks = await asyncio.gather(*process_tasks)
                        translated_parts = [chunk['translated_text'] for chunk in processed_chunks if chunk['translated_text']]
                        translated_text = '\n\n'.join(translated_parts)
                        summary_parts = [chunk['summary'] for chunk in processed_chunks if chunk['summary']]
                        if summary_parts:
                            summary_text = await generate_final_summary_async(session, summary_parts)
                        else:
                            summary_text = "无法生成摘要"
                
                elif ext in ('.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.gif'):
                    # 图片：仅翻译，不生成摘要
                    translated_text = remove_think_tags(await translate_text_async(session, text)) if text else ""
                    summary_text = "图片不生成摘要"
                
                # 保存翻译文件
                with open(md_translation_path, 'w', encoding='utf-8') as f:
                    f.write(f"# {base_name} - 中文翻译\n\n")
                    f.write(translated_text)
                
                # 保存摘要文件
                with open(md_summary_path, 'w', encoding='utf-8') as f:
                    f.write(f"# {base_name} - 文档分析报告\n\n")
                    f.write(summary_text)
        except Exception as e:
            logging.error(f"翻译或摘要生成失败: {file_path} - {e}")
            with open(md_translation_path, 'w', encoding='utf-8') as f:
                f.write(f"# {base_name} - 中文翻译\n\n")
                f.write("翻译失败")
            with open(md_summary_path, 'w', encoding='utf-8') as f:
                f.write(f"# {base_name} - 文档分析报告\n\n")
                f.write("摘要生成失败")
        result['status'] = 'processed'
        result['summary'] = '文档处理完成'
        result['md_path'] = os.path.relpath(md_path, output_dir)
        result['md_translation_path'] = os.path.relpath(md_translation_path, output_dir)
        result['md_summary_path'] = os.path.relpath(md_summary_path, output_dir)
        
    except Exception as e:
        result['status'] = 'error'
        result['summary'] = f'处理失败: {str(e)}'
        logging.error(f"处理附件文件失败 {file_path}: {e}")
    
    return result

def create_excel_report(data, output_base_dir):
    """生成Excel报表"""
    df = pd.DataFrame(data)
    
    # 报表放置在 output_base_dir 的同级目录
    parent_dir = os.path.dirname(os.path.abspath(output_base_dir))
    output_folder_name = os.path.basename(os.path.abspath(output_base_dir))
    path_prefix = output_folder_name + os.sep
    
    # 添加各种文件链接（前缀 output 目录名，确保相对路径从Excel所在目录可达）
    df['MD文件链接'] = '=HYPERLINK("' + (path_prefix + df['MD_File_Path']) + '", "📄 查看邮件详情")'
    df['原文链接'] = '=HYPERLINK("' + (path_prefix + df['Original_File_Path']) + '", "📝 查看原文")'
    df['翻译链接'] = '=HYPERLINK("' + (path_prefix + df['Translation_File_Path']) + '", "🌐 查看翻译")'
    df['摘要链接'] = '=HYPERLINK("' + (path_prefix + df['Summary_File_Path']) + '", "📋 查看摘要")'
    df['附件链接'] = '=HYPERLINK("' + (path_prefix + df['Attachments_Dir']) + '", "📎 打开附件")'
    if 'Original_EML_Path' in df.columns:
        df['原始邮件链接'] = '=HYPERLINK("' + (path_prefix + df['Original_EML_Path']) + '", "✉️ 打开EML原件")'
    else:
        df['原始邮件链接'] = ''
    df['附件名称'] = df['Attachments'].apply(lambda x: "\n".join(x) if x else "无附件")
    
    # 为附件生成分类型链接列（原文/翻译/摘要分别占一列）
    def format_attachment_links_by_type(attachment_results, key):
        """将某一类型的附件结果转为多行文本（每个附件一行）"""
        if not attachment_results:
            return "无处理附件"
        rows = []
        for att_info in attachment_results:
            name = att_info.get('name', '未知附件')
            rel = att_info.get(key)
            if rel:
                rows.append(f'{name}: =HYPERLINK("{path_prefix + rel}", "打开")')
        return "\n".join(rows) if rows else "无处理结果"
    
    # 处理附件结果列（如果不存在则创建空列表）
    if 'Attachment_Results' not in df.columns:
        df['Attachment_Results'] = pd.Series([[]] * len(df))
    df['Attachment_Results'] = df['Attachment_Results'].fillna('').apply(lambda x: x if isinstance(x, list) else [])
    # 新增三列：附件原文链接 / 附件翻译链接 / 附件摘要链接
    df['附件原文链接'] = df['Attachment_Results'].apply(lambda items: format_attachment_links_by_type(items, 'md_path'))
    df['附件翻译链接'] = df['Attachment_Results'].apply(lambda items: format_attachment_links_by_type(items, 'md_translation_path'))
    df['附件摘要链接'] = df['Attachment_Results'].apply(lambda items: format_attachment_links_by_type(items, 'md_summary_path'))
    
    # 动态生成：为每个附件生成三列（原文/翻译/摘要）
    def explode_attachment_columns(df_in):
        # 计算最大附件数
        max_att = 0
        for items in df_in['Attachment_Results']:
            if isinstance(items, list):
                max_att = max(max_att, len(items))
        # 为每个附件索引创建三列
        for i in range(max_att):
            idx = i + 1
            def _col_val(items, key):
                if not isinstance(items, list) or i >= len(items):
                    return ""
                rel = items[i].get(key)
                if rel:
                    return f'=HYPERLINK("{path_prefix + rel}", "打开")'
                return ""
            df_in[f'附件{idx}-原文'] = df_in['Attachment_Results'].apply(lambda x: _col_val(x, 'md_path'))
            df_in[f'附件{idx}-翻译'] = df_in['Attachment_Results'].apply(lambda x: _col_val(x, 'md_translation_path'))
            df_in[f'附件{idx}-摘要'] = df_in['Attachment_Results'].apply(lambda x: _col_val(x, 'md_summary_path'))
        return df_in, max_att

    df, max_attachments = explode_attachment_columns(df)

    # 选择需要的列（基础列 + 动态附件列）
    base_columns = [
        'filename', 'Subject', 'Subject_Translation', 'From', 'To', 'Cc', 'Bcc', 'Date',
        'Sender_Name', 'MD文件链接', '原文链接', '翻译链接', '摘要链接', '原始邮件链接', '附件名称', '附件链接'
    ]
    dynamic_columns = []
    for i in range(max_attachments):
        idx = i + 1
        dynamic_columns += [f'附件{idx}-原文', f'附件{idx}-翻译', f'附件{idx}-摘要']

    columns_to_select = base_columns + dynamic_columns

    # 确保所有列都存在
    available_columns = [col for col in columns_to_select if col in df.columns]
    final_df = df[available_columns].rename(columns={
        'Subject': '主题',
        'Subject_Translation': '主题翻译',
        'From': '发件人',
        'To': '收件人',
        'Cc': '抄送方',
        'Bcc': '暗送方',
        'Date': '日期',
        'Sender_Name': '发件人名称'
    })
    
    # 报表文件名：<输出文件夹名>_邮件_处理汇总表.xlsx
    excel_filename = f"{output_folder_name}_邮件_处理汇总表.xlsx"
    excel_path = os.path.join(parent_dir, excel_filename)
    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        final_df.to_excel(writer, index=False, sheet_name='邮件列表')
        
        worksheet = writer.sheets['邮件列表']
        column_widths = {
            '主题': 30,
            '主题翻译': 30,
            '发件人': 25,
            '收件人': 25,
            '抄送方': 25,
            '暗送方': 25,
            '日期': 20,
            '发件人名称': 15,
            'MD文件链接': 15,
            '原文链接': 15,
            '翻译链接': 15,
            '摘要链接': 15,
            '原始邮件链接': 15,
            '附件链接': 15,
            '附件名称': 40,
        }
        # 为动态附件列设置默认宽度
        for i in range(max_attachments):
            column_widths[f'附件{i+1}-原文'] = 30
            column_widths[f'附件{i+1}-翻译'] = 30
            column_widths[f'附件{i+1}-摘要'] = 30
        
        
        for idx, col_name in enumerate(final_df.columns, start=1):
            letter = get_column_letter(idx)
            worksheet.column_dimensions[letter].width = column_widths.get(col_name, 12)
    
    return excel_path

def check_ocr_installation():
    """检查OCR引擎安装状态"""
    safe_print("=== OCR引擎安装状态检查 ===")
    try:
        import pytesseract
        safe_print("[OK] pytesseract 已安装")
        try:
            pytesseract.get_tesseract_version()
            safe_print("[OK] Tesseract OCR引擎可用")
        except Exception as e:
            safe_print(f"[X] Tesseract OCR引擎不可用: {e}")
    except ImportError:
        safe_print("[X] pytesseract 未安装")
    try:
        import easyocr
        safe_print("[OK] easyocr 已安装")
    except ImportError:
        safe_print("[X] easyocr 未安装")
    safe_print("=== 检查完成 ===\n")

async def process_emails_directory(input_path, output_dir=None, force_reprocess=False, progress_callback=None):
    """处理邮件目录的主函数"""
    input_path = Path(input_path)
    
    if not input_path.exists():
        print(f"错误: 输入路径不存在: {input_path}")
        return False
    
    # 确定输出目录
    if output_dir is None:
        dir_name = input_path.name
        output_dir = input_path.parent / f"{dir_name}_output"
    
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    # 初始化Excel报表管理器
    try:
        from excel_report_manager import ExcelReportManager
        report_manager = ExcelReportManager(output_dir, "emails", force_reprocess=force_reprocess)
        print("[OK] Excel报表管理器已初始化，支持实时更新和已处理文件检查")
    except ImportError as e:
        print(f"警告: Excel报表管理器不可用: {e}")
        report_manager = None

    # 查找所有EML文件
    eml_files = []
    if input_path.is_file():
        if input_path.suffix.lower() == '.eml':
            eml_files = [input_path]
    else:
        eml_files = list(input_path.rglob('*.eml'))

    if not eml_files:
        print("未找到可处理的EML文件")
        if progress_callback:
            progress_callback(0, 0, "未找到可处理的EML文件")
        return False

    print(f"找到 {len(eml_files)} 个EML文件")
    
    # 如果提供了进度回调函数，先报告初始进度
    if progress_callback:
        progress_callback(0, len(eml_files), "准备处理邮件")
    
    # 检查已处理邮件
    if report_manager and not force_reprocess:
        skipped_count = 0
        files_to_process = []
        
        for i, eml_path in enumerate(eml_files):
            # 更新进度
            if progress_callback:
                progress_callback(i, len(eml_files), "检查已处理邮件")
                
            # 先解析邮件基本信息以检查是否已处理
            try:
                with open(eml_path, 'r', encoding='utf-8', errors='ignore') as f:
                    msg = email.message_from_file(f, policy=policy.default)
                
                subject = msg.get('Subject', '')
                sender = msg.get('From', '')
                date = msg.get('Date', '')
                
                file_info = {
                    'Subject': subject,
                    'From': sender,
                    'Date': date
                }
                
                if report_manager.is_file_processed(file_info):
                    print(f"[SKIP] 跳过已处理邮件: {subject[:50]}...")
                    skipped_count += 1
                else:
                    files_to_process.append(eml_path)
                    
            except Exception as e:
                print(f"警告: 无法解析邮件信息 {eml_path}: {e}")
                files_to_process.append(eml_path)  # 无法解析的邮件仍然处理
        
        if skipped_count > 0:
            print(f"[SKIP] 跳过 {skipped_count} 个已处理邮件")
        
        if not files_to_process:
            print("所有邮件都已处理完成，无需重复处理")
            if progress_callback:
                progress_callback(len(eml_files), len(eml_files), "所有邮件都已处理完成")
            return True
        
        print(f"[NEW] 需要处理 {len(files_to_process)} 个新邮件")
        eml_files = files_to_process
    else:
        if force_reprocess:
            print(f"[REPROC] 强制重新处理模式：将处理所有 {len(eml_files)} 个邮件")
        else:
            print(f"开始处理 {len(eml_files)} 个EML文件...")
    
    all_data = []
    processed_count = 0
    total_files = len(eml_files)

    for i, eml_path in enumerate(tqdm(eml_files, desc="处理邮件")):
        try:
            # 更新进度
            if progress_callback:
                file_name = os.path.basename(eml_path)
                progress_callback(i, total_files, f"正在处理: {file_name}")
            
            parsed_data = await parse_eml_async(eml_path, output_dir)
            if parsed_data:
                all_data.append(parsed_data)
                processed_count += 1
                # 标记为已处理并实时更新Excel报表
                if report_manager:
                    file_info = {
                        'Subject': parsed_data.get('Subject', ''),
                        'From': parsed_data.get('From', ''),
                        'Date': parsed_data.get('Date', '')
                    }
                    report_manager.mark_file_as_processed(file_info)
                    report_manager.add_email_record(parsed_data)
            
            # 更新进度
            if progress_callback:
                progress_callback(i+1, total_files, f"已完成: {os.path.basename(eml_path)}")
        except Exception as e:
            print(f"处理邮件失败 {eml_path}: {str(e)}")
    
    # 显示处理统计
    if report_manager:
        total_processed = report_manager.get_total_count()
        total_files = report_manager.get_processed_count()
        skipped = report_manager.get_skipped_count()
        
        print(f"\n📊 处理统计:")
        print(f"   - 本次处理: {processed_count} 个邮件")
        print(f"   - 本次跳过: {skipped} 个邮件")
        print(f"   - 累计处理: {total_processed} 个邮件")
        print(f"   - 总邮件数: {total_files} 个邮件")
    
    if all_data:
        if report_manager:
            # 使用报表管理器完成处理
            report_manager.finalize()
        else:
            # 回退到原来的方式
            print("正在生成Excel报表...")
            excel_path = create_excel_report(all_data, output_dir)
            print(f"Excel报表已生成：{excel_path}")
        
        # 最终进度更新
        if progress_callback:
            progress_callback(total_files, total_files, "邮件处理完成")
        return True
    else:
        print("没有成功处理的邮件数据")
        # 最终进度更新
        if progress_callback:
            progress_callback(total_files, total_files, "没有成功处理的邮件数据")
        return False

if __name__ == "__main__":
    check_ocr_installation()

    # 使用默认的eml文件夹
    eml_folder = "./eml/"
    if os.path.exists(eml_folder):
        asyncio.run(asyncio.wait_for(process_emails_directory(eml_folder), timeout=None))
    else:
        print("未找到eml文件夹，请指定正确的邮件目录路径")