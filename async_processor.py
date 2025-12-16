#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
异步处理模块
提供高效的异步处理功能，优化性能
"""

import asyncio
import aiohttp
import logging
from typing import List, Dict, Any, Optional, Callable
from tenacity import retry, stop_after_attempt, wait_exponential

from config import config
from utils import remove_think_tags

class AsyncProcessor:
    """异步处理器基类"""
    
    def __init__(self, max_concurrent: int = 5, timeout: int = 30):
        self.max_concurrent = max_concurrent
        self.timeout = timeout
        self.semaphore = asyncio.Semaphore(max_concurrent)
    
    @retry(stop=stop_after_attempt(3), wait=wait_exponential(multiplier=1, min=4, max=10))
    async def ollama_generate_async(self, session: aiohttp.ClientSession, prompt: str, model: str = None) -> str:
        """异步调用Ollama API生成文本"""
        if model is None:
            model = config.MODEL_NAME
        
        async with self.semaphore:
            data = {"model": model, "prompt": prompt, "stream": False}
            async with session.post(config.OLLAMA_URL, json=data, timeout=self.timeout) as response:
                response.raise_for_status()
                json_response = await response.json()
                return json_response["response"].strip()
    
    async def translate_text_async(self, session: aiohttp.ClientSession, text: str) -> str:
        """异步翻译文本为中文"""
        if not text or not text.strip():
            return ""
        
        prompt = (
            "将以下内容翻译成中文，只输出中文翻译，不要输出任何解释、格式、说明，输出必须为纯中文：\n"
            f"{text}"
        )
        result = await self.ollama_generate_async(session, prompt)
        return remove_think_tags(result)
    
    async def summarize_text_async(self, session: aiohttp.ClientSession, text: str) -> str:
        """异步生成文本摘要"""
        if not text or not text.strip():
            return ""
        
        # 读取文档摘要提示词
        try:
            with open('文档摘要提示词.txt', 'r', encoding='utf-8') as f:
                prompt_template = f.read()
        except FileNotFoundError:
            # 使用默认提示词
            prompt_template = self._get_default_summary_prompt()
        
        prompt = f"{prompt_template}\n\n请严格按照上述模板格式分析以下内容，必须包含所有8个部分：\n{text}\n\n重要：输出必须严格按照模板格式，包含###1. ###2. ###3. ###4. ###5. ###6. ###7. ###8. 这8个部分，不得使用其他格式。"
        
        result = await self.ollama_generate_async(session, prompt)
        return remove_think_tags(result)
    
    def _get_default_summary_prompt(self) -> str:
        """获取默认摘要提示词"""
        return """你是一名资深文档分析专家。请严格按照以下格式生成详细的分析报告，必须包含所有8个部分，不得遗漏：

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
    
    async def process_batch_async(self, items: List[Dict[str, Any]], 
                                process_func: Callable) -> List[Any]:
        """批量异步处理"""
        tasks = []
        async with aiohttp.ClientSession() as session:
            for item in items:
                task = process_func(session, item)
                tasks.append(task)
            
            results = await asyncio.gather(*tasks, return_exceptions=True)
            
            # 过滤异常结果
            valid_results = []
            for i, result in enumerate(results):
                if isinstance(result, Exception):
                    logging.error(f"处理项目 {i} 时出错: {result}")
                else:
                    valid_results.append(result)
            
            return valid_results

class DocumentProcessor(AsyncProcessor):
    """文档异步处理器"""
    
    async def process_page_data_async(self, session: aiohttp.ClientSession, page_data: Dict[str, Any]) -> Dict[str, Any]:
        """异步处理单个页面数据"""
        text = page_data['text']
        tables = page_data.get('tables', [])
        is_ocr_content = page_data.get('is_ocr_content', False)
        
        if not text.strip():
            return {
                'translated_text': "", 
                'summary': "", 
                'translated_tables': [], 
                'is_ocr_content': is_ocr_content
            }
        
        try:
            # 并行处理翻译和摘要
            if is_ocr_content and config.OCR_CONFIG.get('skip_ocr_summary', True):
                # OCR内容跳过摘要
                translated_text, summary = await asyncio.gather(
                    self.translate_text_async(session, text),
                    asyncio.sleep(0, result="")
                )
            else:
                translated_text, summary = await asyncio.gather(
                    self.translate_text_async(session, text),
                    self.summarize_text_async(session, text)
                )
            
            # 异步翻译表格
            translated_tables = []
            if tables:
                table_tasks = []
                for table in tables:
                    for row in table:
                        row_tasks = [
                            self.translate_text_async(session, cell) if isinstance(cell, str) and cell.strip() 
                            else asyncio.sleep(0, result=cell) 
                            for cell in row
                        ]
                        table_tasks.append(asyncio.gather(*row_tasks))
                
                if table_tasks:
                    table_results = await asyncio.gather(*table_tasks)
                    translated_tables = [
                        [remove_think_tags(res) if isinstance(res, str) else res for res in row_results]
                        for row_results in table_results
                    ]
            
            return {
                'translated_text': translated_text, 
                'summary': summary, 
                'translated_tables': translated_tables,
                'is_ocr_content': is_ocr_content
            }
        except Exception as e:
            logging.error(f"处理页面数据出错: {e}")
            return {
                'translated_text': "", 
                'summary': "", 
                'translated_tables': [], 
                'is_ocr_content': is_ocr_content
            }

class EmailProcessor(AsyncProcessor):
    """邮件异步处理器"""
    
    async def process_email_content_async(self, session: aiohttp.ClientSession, 
                                        content: str, content_type: str = "body") -> Dict[str, str]:
        """异步处理邮件内容"""
        if not content or not content.strip():
            return {'translated_text': "", 'summary': ""}
        
        try:
            translated_text, summary = await asyncio.gather(
                self.translate_text_async(session, content),
                self.summarize_text_async(session, content)
            )
            
            return {
                'translated_text': translated_text,
                'summary': summary
            }
        except Exception as e:
            logging.error(f"处理邮件内容出错: {e}")
            return {'translated_text': "", 'summary': ""}
