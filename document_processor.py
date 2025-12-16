import os
import fitz
import logging
from docx import Document
import requests
from tqdm import tqdm
from pptx import Presentation
import re
import multiprocessing
from packaging import version
from tenacity import retry, stop_after_attempt, wait_exponential, retry_if_not_exception_type
from PIL import Image, ImageFilter, ImageOps
import io
import pandas as pd
from openpyxl.utils import get_column_letter
import asyncio
import aiohttp
from pathlib import Path

# 导入配置和工具模块
from config import config
from utils import remove_think_tags, clean_html_text, chunk_text, safe_filename, format_duration, safe_print

# 对于超时错误，不重试直接失败；其他错误重试2次
@retry(
    stop=stop_after_attempt(2),
    wait=wait_exponential(multiplier=1, min=2, max=5),
    retry=retry_if_not_exception_type(asyncio.TimeoutError)
)
async def ollama_generate_async(session, prompt, model=None, timeout=None):
    """异步调用Ollama API生成文本
    
    Args:
        session: aiohttp会话
        prompt: 提示词
        model: 模型名称
        timeout: 超时时间（秒），默认使用配置文件中的OLLAMA_TIMEOUT
    """
    if model is None:
        model = config.MODEL_NAME
    if timeout is None:
        timeout = config.OLLAMA_TIMEOUT
    
    data = {"model": model, "prompt": prompt, "stream": False}
    
    # 创建超时对象
    timeout_obj = aiohttp.ClientTimeout(total=timeout)
    
    try:
        async with session.post(config.OLLAMA_URL, json=data, timeout=timeout_obj) as response:
            response.raise_for_status()
            json_response = await response.json()
            return json_response["response"].strip()
    except asyncio.TimeoutError:
        logging.error(f"Ollama API 调用超时 ({timeout}秒)")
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

async def translate_filename_async(session, filename):
    """异步翻译文件名为中文"""
    if not filename or not filename.strip():
        return filename
    # 移除文件扩展名
    base_name = os.path.splitext(filename)[0]
    prompt = (
        "将以下文件名翻译成中文，只输出中文翻译，不要输出任何解释、格式、说明，输出必须为纯中文，且适合作为文件名：\n"
        f"{base_name}"
    )
    try:
        return await ollama_generate_async(session, prompt)
    except Exception as e:
        logging.error(f"文件名翻译失败: {filename} - {e}")
        return base_name

async def summarize_text_async(session, text):
    """异步生成文本摘要"""
    if not text or not text.strip():
        return ""
    
    # 读取文档摘要提示词
    def _resource_path(name: str) -> str:
        base_dir = None
        try:
            import sys
            if getattr(sys, 'frozen', False):
                base_dir = os.path.dirname(sys.executable)
            else:
                base_dir = os.path.dirname(os.path.abspath(__file__))
        except Exception:
            base_dir = os.getcwd()
        # 优先同级，其次 _internal（onedir 一些布局）
        p1 = os.path.join(base_dir, name)
        p2 = os.path.join(base_dir, '_internal', name)
        return p1 if os.path.exists(p1) else p2

    try:
        with open(_resource_path('文档摘要提示词.txt'), 'r', encoding='utf-8') as f:
            prompt_template = f.read()
    except FileNotFoundError:
        # 如果文件不存在，使用默认提示词
        prompt_template = """你是一名资深文档分析专家。请严格按照以下格式生成详细的分析报告，必须包含所有8个部分，不得遗漏：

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
- **假设与局限**：【说明本次分析基于哪些假设，以及存在哪些局限性】

重要提醒：
1. 必须严格按照上述8个部分的格式输出
2. 每个部分都必须包含，不得跳过任何部分
3. 输出格式必须完全匹配模板，包括标题格式（###1. ###2. 等）
4. 不要添加任何额外的格式或内容
5. 不要使用其他格式如"摘要"、"核心观点"、"相关分析"、"结论"等
6. 严格按照模板中的8个部分进行输出"""

    prompt = f"{prompt_template}\n\n请严格按照上述模板格式分析以下内容，必须包含所有8个部分：\n{text}\n\n重要：输出必须严格按照模板格式，包含###1. ###2. ###3. ###4. ###5. ###6. ###7. ###8. 这8个部分，不得使用其他格式。"
    return await ollama_generate_async(session, prompt)

# remove_think_tags 函数已移至 utils.py

async def generate_final_summary_async(session, summary_parts):
    """异步生成最终摘要（对分页摘要进行二次总结）"""
    if not summary_parts:
        return "无法生成摘要"
    
    # 读取文档摘要提示词
    def _resource_path(name: str) -> str:
        base_dir = None
        try:
            import sys
            if getattr(sys, 'frozen', False):
                base_dir = os.path.dirname(sys.executable)
            else:
                base_dir = os.path.dirname(os.path.abspath(__file__))
        except Exception:
            base_dir = os.getcwd()
        p1 = os.path.join(base_dir, name)
        p2 = os.path.join(base_dir, '_internal', name)
        return p1 if os.path.exists(p1) else p2

    try:
        with open(_resource_path('文档摘要提示词.txt'), 'r', encoding='utf-8') as f:
            prompt_template = f.read()
    except FileNotFoundError:
        # 如果文件不存在，使用默认提示词
        prompt_template = """你是一名资深文档分析专家。请严格按照以下格式生成详细的分析报告，必须包含所有8个部分，不得遗漏：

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
- **假设与局限**：【说明本次分析基于哪些假设，以及存在哪些局限性】

重要提醒：
1. 必须严格按照上述8个部分的格式输出
2. 每个部分都必须包含，不得跳过任何部分
3. 输出格式必须完全匹配模板，包括标题格式（###1. ###2. 等）
4. 不要添加任何额外的格式或内容
5. 不要使用其他格式如"摘要"、"核心观点"、"相关分析"、"结论"等
6. 严格按照模板中的8个部分进行输出"""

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
    is_ocr_content = page_data.get('is_ocr_content', False)
    page_num = page_data.get('page_num', 0)
    
    if not text.strip():
        return {
            'translated_text': "", 
            'summary': "", 
            'translated_tables': [], 
            'is_ocr_content': is_ocr_content,
            'page_num': page_num,
            'summary_error': None
        }
    
    translated_text = ""
    summary = ""
    summary_error = None
    
    try:
        # 翻译文本
        try:
            translated_text = remove_think_tags(await translate_text_async(session, text))
        except asyncio.TimeoutError:
            logging.warning(f"页面 {page_num} 翻译超时，已跳过")
            translated_text = f"[页面 {page_num} 翻译超时，已跳过]"
        except Exception as e:
            logging.error(f"页面 {page_num} 翻译失败: {e}")
            translated_text = f"[页面 {page_num} 翻译失败: {str(e)}]"
        
        # OCR内容不进行摘要
        if not is_ocr_content:
            try:
                summary = remove_think_tags(await summarize_text_async(session, text))
                if not summary or not summary.strip():
                    summary_error = "摘要返回为空"
                    logging.warning(f"页面 {page_num} 摘要返回为空")
            except asyncio.TimeoutError:
                summary_error = "摘要超时"
                logging.warning(f"页面 {page_num} 摘要生成超时，已跳过")
            except Exception as e:
                summary_error = f"摘要失败: {str(e)}"
                logging.error(f"页面 {page_num} 摘要生成失败: {e}")
        
        # 异步翻译表格
        translated_tables = []
        try:
            for table in tables:
                translated_table = []
                for row in table:
                    translated_row_tasks = [translate_text_async(session, cell) if isinstance(cell, str) and cell.strip() else asyncio.sleep(0, result=cell) for cell in row]
                    translated_row_results = await asyncio.gather(*translated_row_tasks)
                    translated_row = [remove_think_tags(res) if isinstance(res, str) else res for res in translated_row_results]
                    translated_table.append(translated_row)
                translated_tables.append(translated_table)
        except Exception as e:
            logging.warning(f"页面 {page_num} 表格翻译失败: {e}")
        
        return {
            'translated_text': translated_text, 
            'summary': summary, 
            'translated_tables': translated_tables,
            'is_ocr_content': is_ocr_content,
            'page_num': page_num,
            'summary_error': summary_error
        }
    except Exception as e:
        logging.error(f"处理页面 {page_num} 数据出错: {e}", exc_info=True)
        return {
            'translated_text': "", 
            'summary': "", 
            'translated_tables': [], 
            'is_ocr_content': is_ocr_content,
            'page_num': page_num,
            'summary_error': f"处理失败: {str(e)}"
        }

def process_text_chunks(text, chunk_size=None):
    """将长文本分割成适合翻译的块"""
    if chunk_size is None:
        chunk_size = config.DEFAULT_CHUNK_SIZE
    return chunk_text(text, chunk_size)

async def process_text_chunk_async(session, chunk_data):
    """异步处理单个文本块（用于并行扩展）"""
    chunk = chunk_data['text']
    chunk_type = chunk_data['type']
    if not chunk.strip():
        return {'translated_text': "", 'summary': "", 'type': chunk_type}
    try:
        # 尝试翻译
        try:
            translated_text = remove_think_tags(await translate_text_async(session, chunk))
        except asyncio.TimeoutError:
            logging.warning(f"文本块翻译超时，跳过该块")
            translated_text = "[翻译超时，已跳过]"
        except Exception as e:
            logging.error(f"文本块翻译失败: {e}")
            translated_text = ""
        
        # 尝试摘要
        try:
            summary = remove_think_tags(await summarize_text_async(session, chunk))
        except asyncio.TimeoutError:
            logging.warning(f"文本块摘要超时，跳过该块")
            summary = "[摘要超时，已跳过]"
        except Exception as e:
            logging.error(f"文本块摘要失败: {e}")
            summary = ""
        
        return {'translated_text': translated_text, 'summary': summary, 'type': chunk_type}
    except Exception as e:
        logging.error(f"处理文本块出错: {e}")
        return {'translated_text': "", 'summary': "", 'type': chunk_type}

def is_image_page(page):
    """判断是否为图片页面"""
    try:
        image_list = page.get_images()
        text = page.get_text("text")
        return len(image_list) > 0 and len(text.strip()) < 50
    except Exception:
        return False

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

def perform_ocr_with_engines(img, ocr_lang="eng"):
    """使用OCR引擎识别图片文字（优化版）"""
    text = ""
    confidence = 0
    ocr_config = config.get_ocr_config()
    
    if ocr_config['preferred_engine'] == 'pytesseract':
        try:
            import pytesseract
            tesseract_config = ocr_config.get('tesseract_config', '--oem 1 --psm 6')
            text = pytesseract.image_to_string(img, lang=ocr_lang, config=tesseract_config)
            
            try:
                data = pytesseract.image_to_data(img, lang=ocr_lang, config=tesseract_config, output_type=pytesseract.Output.DICT)
                confidences = [int(conf) for conf in data['conf'] if int(conf) > 0]
                if confidences:
                    confidence = sum(confidences) / len(confidences)
            except:
                confidence = 70
            
            if text.strip() and confidence >= ocr_config['min_confidence']:
                if ocr_config['post_process']:
                    text = post_process_ocr_text(text)
                return text.strip()
        except Exception:
            pass
    elif ocr_config['fallback_engine'] == 'pytesseract' and ocr_config['preferred_engine'] != 'pytesseract':
        try:
            import pytesseract
            tesseract_config = ocr_config.get('tesseract_config', '--oem 1 --psm 6')
            text = pytesseract.image_to_string(img, lang=ocr_lang, config=tesseract_config)
            
            try:
                data = pytesseract.image_to_data(img, lang=ocr_lang, config=tesseract_config, output_type=pytesseract.Output.DICT)
                confidences = [int(conf) for conf in data['conf'] if int(conf) > 0]
                if confidences:
                    confidence = sum(confidences) / len(confidences)
            except:
                confidence = 70
            
            if text.strip() and confidence >= ocr_config['min_confidence']:
                if ocr_config['post_process']:
                    text = post_process_ocr_text(text)
                return text.strip()
        except Exception:
            pass
    
    return ""

def extract_all_pdf_pages(pdf_path, ocr_lang="eng"):
    """提取PDF所有页面的文本（优化版）"""
    page_datas = []
    ocr_config = config.get_ocr_config()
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
                        pix = page.get_pixmap(dpi=ocr_config['dpi'])
                        img_bytes = pix.tobytes("png")
                        img = Image.open(io.BytesIO(img_bytes))
                        
                        # 图像增强处理
                        if ocr_config['image_enhancement']:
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
                'is_ocr_content': is_ocr_content,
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

async def convert_to_md_async(file_path, output_dir):
    """异步转换文档到MD格式"""
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    original_filename = os.path.basename(file_path)
    ext = os.path.splitext(file_path)[1].lower()
    
    # 生成MD文件路径
    md_path = os.path.join(output_dir, f"{base_name}.md")
    md_translation_path = os.path.join(output_dir, f"{base_name}_翻译.md")
    md_summary_path = os.path.join(output_dir, f"{base_name}_总结.md")
    
    # 检查输出文件是否存在
    if os.path.exists(md_path) and os.path.exists(md_translation_path) and os.path.exists(md_summary_path):
        print(f"{base_name} 已存在，跳过处理")
        return None
    
    text = ""
    chinese_name = base_name  # 默认使用原文件名
    try:
        # 先提取文本内容
        if ext == ".pdf":
            ocr_lang = detect_ocr_language(file_path)
            page_datas = extract_all_pdf_pages(file_path, ocr_lang=ocr_lang)
            if page_datas:
                text = "\n\n".join([data['text'] for data in page_datas if data['text']])
                
        elif ext == ".docx":
            text = extract_docx_text(file_path)
            
        elif ext == ".pptx":
            text = extract_pptx_text(file_path)
        
        elif ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif"):
            # 图片OCR：仅正文与翻译
            print(f"开始处理图片: {base_name}{ext}")
            try:
                img = Image.open(file_path)
                print(f"图片已加载，尺寸: {img.size}")
                ocr_config = config.get_ocr_config()
                ocr_lang = detect_ocr_language(file_path)
                print(f"OCR语言: {ocr_lang}")
                
                if ocr_config.get('image_enhancement'):
                    print("应用图像增强处理...")
                    img = img.convert('L')
                    img = ImageOps.autocontrast(img)
                    img = img.point(lambda x: 0 if x < 180 else 255, '1')
                    img = img.filter(ImageFilter.MedianFilter(size=3))
                    img = img.filter(ImageFilter.SHARPEN)
                
                print("开始OCR识别...")
                text = perform_ocr_with_engines(img, ocr_lang=ocr_lang) or ""
                
                if text and text.strip():
                    print(f"OCR识别成功，提取到 {len(text)} 个字符")
                else:
                    print("警告: OCR未提取到文本内容")
                    # 即使OCR失败，也继续处理（保存空文本，但仍生成翻译文件）
                    text = "[图片OCR未识别到文本内容]"
            except Exception as e:
                logging.error(f"图片OCR失败: {file_path} - {e}", exc_info=True)
                print(f"图片OCR处理出错: {e}")
                # 即使OCR失败，也继续处理流程
                text = f"[图片OCR处理失败: {str(e)}]"
            
        if not text or not text.strip():
            print(f"无法提取文本内容: {file_path}")
            # 对于图片，即使OCR失败也继续处理
            if ext not in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif"):
                return None
            else:
                text = "[无法提取文本内容]"
            
        # 保存原始MD文件
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(f"# {base_name}\n\n")
            f.write(text)
        
        # 使用异步分块处理翻译和摘要
        try:
            async with aiohttp.ClientSession() as session:
                # 先翻译文件名
                chinese_name = await translate_filename_async(session, original_filename)
                print(f"文件名翻译: {base_name} -> {chinese_name}")
                
                # 然后处理文档内容翻译和摘要
                if ext == ".pdf":
                    # PDF文件使用分页处理
                    page_datas = extract_all_pdf_pages(file_path, ocr_lang=detect_ocr_language(file_path))
                    if page_datas:
                        print(f"开始处理 {len(page_datas)} 页PDF...")
                        process_tasks = [process_page_data_async(session, page_data) for page_data in page_datas]
                        # 使用 return_exceptions=True 确保即使某些页面失败也能继续处理
                        processed_page_datas = await asyncio.gather(*process_tasks, return_exceptions=True)
                        
                        # 处理异常情况，将异常转换为错误结果
                        valid_page_datas = []
                        for i, result in enumerate(processed_page_datas):
                            if isinstance(result, Exception):
                                logging.error(f"页面 {i+1} 处理异常: {result}")
                                valid_page_datas.append({
                                    'translated_text': f"[页面 {i+1} 处理异常: {str(result)}]",
                                    'summary': "",
                                    'translated_tables': [],
                                    'is_ocr_content': False,
                                    'page_num': i+1,
                                    'summary_error': f"处理异常: {str(result)}"
                                })
                            else:
                                valid_page_datas.append(result)
                        
                        processed_page_datas = valid_page_datas
                        
                        # 合并翻译结果
                        translated_parts = []
                        for i, processed_data in enumerate(processed_page_datas):
                            if processed_data.get('translated_text'):
                                page_info = f"=== 第{processed_data.get('page_num', i+1)}页"
                                if processed_data.get('is_ocr_content', False):
                                    page_info += " (OCR内容)"
                                page_info += " ==="
                                translated_parts.append(f"{page_info}\n{processed_data['translated_text']}")
                        
                        translated_text = '\n\n'.join(translated_parts)
                        
                        # 收集摘要并统计
                        summary_parts = []
                        summary_stats = {
                            'total_pages': len(processed_page_datas),
                            'ocr_pages': 0,
                            'success_pages': 0,
                            'failed_pages': 0,
                            'empty_pages': 0
                        }
                        
                        # 收集所有非OCR页面的翻译文本，用于整体摘要（无论摘要是否成功）
                        all_text_parts = []
                        
                        for data in processed_page_datas:
                            if data.get('is_ocr_content', False):
                                summary_stats['ocr_pages'] += 1
                            elif data.get('summary') and data['summary'].strip():
                                summary_parts.append(data['summary'])
                                summary_stats['success_pages'] += 1
                                # 收集翻译文本用于整体摘要
                                page_text = data.get('translated_text', '')
                                if page_text and page_text.strip():
                                    all_text_parts.append(page_text)
                            elif data.get('summary_error'):
                                summary_stats['failed_pages'] += 1
                                logging.warning(f"页面 {data.get('page_num', '?')} 摘要失败: {data.get('summary_error')}")
                                # 即使摘要失败，也收集翻译文本用于整体摘要
                                page_text = data.get('translated_text', '')
                                if page_text and page_text.strip():
                                    all_text_parts.append(page_text)
                            else:
                                summary_stats['empty_pages'] += 1
                                # 即使没有摘要，也收集翻译文本（可能是空页但仍有文本）
                                page_text = data.get('translated_text', '')
                                if page_text and page_text.strip():
                                    all_text_parts.append(page_text)
                        
                        # 打印统计信息
                        print(f"摘要统计: 总页数={summary_stats['total_pages']}, "
                              f"成功={summary_stats['success_pages']}, "
                              f"OCR={summary_stats['ocr_pages']}, "
                              f"失败={summary_stats['failed_pages']}, "
                              f"空页={summary_stats['empty_pages']}")
                        
                        # 使用二次总结功能生成最终摘要
                        non_ocr_pages = summary_stats['total_pages'] - summary_stats['ocr_pages']
                        if summary_parts:
                            # 如果只有少量页面摘要成功，且文档有多页，优先对整个文档进行摘要
                            if len(summary_parts) < max(2, non_ocr_pages * 0.3) and non_ocr_pages > 2 and all_text_parts:
                                print(f"警告: 只有 {len(summary_parts)}/{non_ocr_pages} 个非OCR页面成功生成摘要，改为对整个文档进行摘要分析")
                                # 合并所有页面的翻译文本，对整个文档进行摘要
                                combined_text = '\n\n'.join(all_text_parts)
                                if combined_text and combined_text.strip():
                                    try:
                                        summary_text = remove_think_tags(await summarize_text_async(session, combined_text))
                                        if not summary_text or not summary_text.strip():
                                            # 如果整体摘要失败，回退到使用部分摘要
                                            print("整体摘要生成失败，回退到使用部分摘要")
                                            summary_text = await generate_final_summary_async(session, summary_parts)
                                    except Exception as e:
                                        logging.error(f"整体摘要生成失败: {e}")
                                        # 如果整体摘要失败，回退到使用部分摘要
                                        summary_text = await generate_final_summary_async(session, summary_parts)
                                else:
                                    # 如果没有文本，使用部分摘要
                                    summary_text = await generate_final_summary_async(session, summary_parts)
                            else:
                                if len(summary_parts) < non_ocr_pages:
                                    print(f"警告: 只有 {len(summary_parts)}/{non_ocr_pages} 个非OCR页面成功生成摘要，将使用部分摘要")
                                summary_text = await generate_final_summary_async(session, summary_parts)
                        else:
                            # 若所有页面均为OCR内容，则不生成摘要
                            has_pages = len(processed_page_datas) > 0
                            all_ocr = has_pages and all(d.get('is_ocr_content', False) for d in processed_page_datas)
                            if all_ocr:
                                summary_text = "OCR内容不生成摘要"
                            elif all_text_parts:
                                # 即使所有页面摘要都失败，也尝试对整个文档进行摘要
                                print("所有页面摘要都失败，尝试对整个文档进行摘要分析")
                                combined_text = '\n\n'.join(all_text_parts)
                                if combined_text and combined_text.strip():
                                    try:
                                        summary_text = remove_think_tags(await summarize_text_async(session, combined_text))
                                        if not summary_text or not summary_text.strip():
                                            summary_text = f"无法生成摘要（{summary_stats['failed_pages']} 页摘要生成失败，整体摘要也失败）"
                                    except Exception as e:
                                        logging.error(f"整体摘要生成失败: {e}")
                                        summary_text = f"无法生成摘要（{summary_stats['failed_pages']} 页摘要生成失败，整体摘要也失败: {str(e)}）"
                                else:
                                    summary_text = f"无法生成摘要（{summary_stats['failed_pages']} 页摘要生成失败，且无可用文本）"
                            elif summary_stats['failed_pages'] > 0:
                                summary_text = f"无法生成摘要（{summary_stats['failed_pages']} 页摘要生成失败，请检查日志）"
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
                elif ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif"):
                    # 图片：仅翻译，不做摘要
                    print(f"开始翻译图片OCR文本...")
                    if text and text.strip() and not text.startswith("[") and not text.startswith("图片"):
                        # 只翻译有效的OCR文本，跳过错误信息
                        try:
                            translated_text = remove_think_tags(await translate_text_async(session, text))
                            print(f"图片翻译完成，翻译文本长度: {len(translated_text)}")
                        except Exception as e:
                            logging.error(f"图片翻译失败: {e}")
                            translated_text = f"[翻译失败: {str(e)}]"
                    else:
                        # OCR失败或没有文本，不进行翻译
                        translated_text = text if text else "[图片OCR未识别到文本，跳过翻译]"
                        print("跳过翻译（OCR未识别到有效文本）")
                    summary_text = "图片不生成摘要"
                else:
                    # 其他文档：直接按普通文本分块处理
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
        
        # 返回相对于output_dir的路径，便于Excel链接
        # 注意：original_path需要相对于output_dir的父目录（因为Excel在output_dir同级）
        output_dir_abs = os.path.abspath(output_dir)
        output_parent = os.path.dirname(output_dir_abs)
        
        return {
            'original_name': base_name + ext,
            'original_path': os.path.relpath(file_path, output_parent),
            'md_path': os.path.relpath(md_path, output_dir),
            'md_translation_path': os.path.relpath(md_translation_path, output_dir),
            'md_summary_path': os.path.relpath(md_summary_path, output_dir),
            'chinese_name': chinese_name  # 使用翻译后的中文名称
        }
    
    except Exception as e:
        logging.error(f"处理文档失败 {file_path}: {e}")
        return None

def find_document_files(input_path):
    """查找文档文件"""
    files = []
    # 统一为字符串路径以避免 Path 对象缺少 lower() 的问题
    path_str = str(input_path)
    if os.path.isfile(path_str):
        if path_str.lower().endswith(('.pdf', '.docx', '.pptx', '.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.gif')):
            files = [path_str]
    else:
        for ext in ['*.pdf', '*.docx', '*.pptx', '*.png', '*.jpg', '*.jpeg', '*.bmp', '*.tif', '*.tiff', '*.gif']:
            files.extend([str(p) for p in Path(path_str).rglob(ext)])
    return sorted(files)

def create_document_report(results, output_dir):
    """生成文档Excel报告"""
    df = pd.DataFrame(results)
    
    # 报表放置在 output_dir 的同级目录
    parent_dir = os.path.dirname(os.path.abspath(output_dir))
    output_folder_name = os.path.basename(os.path.abspath(output_dir))
    path_prefix = output_folder_name + os.sep
    
    # 添加各种文件链接（前缀 output 目录名，确保相对路径从Excel可达）
    df['文档原文链接'] = '=HYPERLINK("' + (path_prefix + df['md_path']) + '", "📄 查看原文")'
    df['文档翻译链接'] = '=HYPERLINK("' + (path_prefix + df['md_translation_path']) + '", "🌐 查看翻译")'
    df['文档总结链接'] = '=HYPERLINK("' + (path_prefix + df['md_summary_path']) + '", "📋 查看摘要")'
    df['原始文件链接'] = '=HYPERLINK("' + (path_prefix + df['original_path']) + '", "📂 打开原始文件")'
    
    final_df = df[['original_name', '文档原文链接', '文档翻译链接', '文档总结链接', '原始文件链接']]
    
    # 报表文件名：<输出文件夹名>_文档_处理汇总表.xlsx
    excel_filename = f"{output_folder_name}_文档_处理汇总表.xlsx"
    excel_path = os.path.join(parent_dir, excel_filename)
    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        final_df.to_excel(writer, index=True, startrow=1, sheet_name='文档列表')
        
        worksheet = writer.sheets['文档列表']
        worksheet.cell(row=1, column=1, value="序号")
        worksheet.cell(row=1, column=2, value="文档名称")
        worksheet.cell(row=1, column=3, value="文档原文链接")
        worksheet.cell(row=1, column=4, value="文档翻译链接")
        worksheet.cell(row=1, column=5, value="文档总结链接")
        worksheet.cell(row=1, column=6, value="原始文件链接")
        
        column_widths = {
            'A': 8,
            'B': 40,
            'C': 15,
            'D': 15,
            'E': 15,
            'F': 18
        }
        
        for letter, width in column_widths.items():
            worksheet.column_dimensions[letter].width = width
    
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

async def process_documents_async(input_path, output_dir=None, force_reprocess=False, progress_callback=None):
    """异步处理文档的主函数"""
    input_path = Path(input_path)
    
    if not input_path.exists():
        print(f"错误: 输入路径不存在: {input_path}")
        return
    
    # 确定输出目录
    if output_dir is None:
        dir_name = input_path.name
        output_dir = input_path.parent / f"{dir_name}_out"
    
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    print(f"输入路径: {input_path}")
    print(f"输出目录: {output_dir}")
    
    # 初始化Excel报表管理器
    try:
        from excel_report_manager import ExcelReportManager
        report_manager = ExcelReportManager(output_dir, "documents", force_reprocess=force_reprocess)
        print("[OK] Excel报表管理器已初始化，支持实时更新和已处理文件检查")
    except ImportError as e:
        print(f"警告: Excel报表管理器不可用: {e}")
        report_manager = None
    
    # 查找文档文件
    files = find_document_files(input_path)
    if not files:
        print("未找到支持的文档文件")
        return
    
    print(f"找到 {len(files)} 个文档文件")
    
    # 检查已处理文件（仅对目录模式有效，单个文件模式已在前面检查）
    if report_manager and not force_reprocess and not os.path.isfile(input_path):
        skipped_count = 0
        files_to_process = []
        
        for file_path in files:
            file_name = os.path.basename(file_path)
            file_info = {'original_name': file_name}
            
            if report_manager.is_file_processed(file_info):
                print(f"[SKIP] 跳过已处理文件: {file_name}")
                skipped_count += 1
            else:
                files_to_process.append(file_path)
        
        if skipped_count > 0:
            print(f"[SKIP] 跳过 {skipped_count} 个已处理文件")
        
        if not files_to_process:
            print("所有文件都已处理完成，无需重复处理")
            return
        
        print(f"[INFO] 需要处理 {len(files_to_process)} 个新文件")
        files = files_to_process
    else:
        if force_reprocess:
            print(f"[FORCE] 强制重新处理模式：将处理所有 {len(files)} 个文件")
        else:
            if os.path.isfile(input_path):
                print(f"开始处理单个文档文件: {os.path.basename(input_path)}")
            else:
                print(f"开始处理 {len(files)} 个文档文件...")
    
    # 处理文档
    results = []
    processed_count = 0
    total_files = len(files)
    
    # 如果提供了进度回调函数，先报告初始进度
    if progress_callback:
        progress_callback(0, total_files, "准备处理文档")
    
    for i, file_path in enumerate(tqdm(files, desc="处理文档")):
        try:
            # 更新进度
            if progress_callback:
                progress_callback(i, total_files, f"正在处理: {os.path.basename(file_path)}")
                
            result = await convert_to_md_async(file_path, output_dir)
            if result:
                results.append(result)
                processed_count += 1
                
                # 标记为已处理并实时更新Excel报表
                if report_manager:
                    report_manager.mark_file_as_processed({'original_name': result['original_name']})
                    report_manager.add_document_record(result)
                
                # 更新进度
                if progress_callback:
                    progress_callback(i+1, total_files, f"已完成: {os.path.basename(file_path)}")
                    
        except Exception as e:
            logging.error(f"处理文档失败 {file_path}: {e}")
    
    # 显示处理统计
    if report_manager:
        total_processed = report_manager.get_total_count()
        total_files = report_manager.get_processed_count()
        skipped = report_manager.get_skipped_count()
        
        print(f"\n[STATS] 处理统计:")
        print(f"   - 本次处理: {processed_count} 个文件")
        print(f"   - 本次跳过: {skipped} 个文件")
        print(f"   - 累计处理: {total_processed} 个文件")
        print(f"   - 总文件数: {total_files} 个文件")
    
    if results:
        if report_manager:
            # 使用报表管理器完成处理
            report_manager.finalize()
        else:
            # 回退到原来的方式
            excel_path = create_document_report(results, output_dir)
            print(f"文档处理完成！")
            print(f"Excel报告已生成: {excel_path}")
            print(f"处理了 {len(results)} 个文档")
            
        # 最终进度更新
        if progress_callback:
            progress_callback(total_files, total_files, "文档处理完成")
    else:
        print("没有成功处理的文档")
        # 最终进度更新
        if progress_callback:
            progress_callback(total_files, total_files, "没有成功处理的文档")

if __name__ == "__main__":
    check_ocr_installation()
    
    # 获取当前工作目录
    current_dir = os.getcwd()
    
    # 处理当前目录下的文档
    asyncio.run(process_documents_async(current_dir))