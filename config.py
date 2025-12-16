#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
系统配置模块
集中管理所有配置项，避免重复定义
"""

import os
from pathlib import Path
from typing import Dict, Any, Optional

# 基础配置
class Config:
    """系统配置类"""
    
    # Ollama配置
    OLLAMA_URL = os.getenv("OLLAMA_URL", "http://localhost:11434/api/generate")
    MODEL_NAME = os.getenv("OLLAMA_MODEL", "deepseek-r1:14b")
    
    # 处理配置
    DEFAULT_CHUNK_SIZE = int(os.getenv("CHUNK_SIZE", "2000"))
    MAX_WORKERS = int(os.getenv("MAX_WORKERS", "4"))
    REQUEST_TIMEOUT = int(os.getenv("REQUEST_TIMEOUT", "3000"))  # 增加到300秒（5分钟）
    OLLAMA_TIMEOUT = int(os.getenv("OLLAMA_TIMEOUT", "3000"))  # Ollama API超时时间
    OLLAMA_RETRY_ATTEMPTS = int(os.getenv("OLLAMA_RETRY_ATTEMPTS", "2"))  # API重试次数
    OLLAMA_RETRY_MIN_WAIT = int(os.getenv("OLLAMA_RETRY_MIN_WAIT", "2"))  # 重试最小等待时间（秒）
    OLLAMA_RETRY_MAX_WAIT = int(os.getenv("OLLAMA_RETRY_MAX_WAIT", "5"))  # 重试最大等待时间（秒）
    
    # OCR配置
    OCR_CONFIG = {
        'preferred_engine': os.getenv("OCR_ENGINE", "pytesseract"),
        'fallback_engine': 'easyocr',
        'dpi': int(os.getenv("OCR_DPI", "300")),
        'image_enhancement': os.getenv("OCR_ENHANCEMENT", "true").lower() == "true",
        'tesseract_config': os.getenv("TESSERACT_CONFIG", "--oem 1 --psm 6"),
        'min_confidence': int(os.getenv("OCR_MIN_CONFIDENCE", "60")),
        'post_process': os.getenv("OCR_POST_PROCESS", "true").lower() == "true",
        'skip_ocr_summary': os.getenv("SKIP_OCR_SUMMARY", "true").lower() == "true"
    }
    
    # 文件处理配置
    SUPPORTED_DOCUMENT_EXTENSIONS = {'.pdf', '.docx', '.pptx'}
    SUPPORTED_EMAIL_EXTENSIONS = {'.eml', '.pst'}
    SUPPORTED_ATTACHMENT_EXTENSIONS = {'.pdf', '.docx', '.pptx', '.html', '.htm'}
    
    # 输出配置
    DEFAULT_OUTPUT_SUFFIX = "_output"
    EXCEL_REPORT_SUFFIX = "_处理汇总表.xlsx"
    
    # 日志配置
    LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO")
    LOG_FORMAT = "%(asctime)s - %(levelname)s - %(message)s"
    
    @classmethod
    def get_ocr_config(cls) -> Dict[str, Any]:
        """获取OCR配置"""
        return cls.OCR_CONFIG.copy()
    
    @classmethod
    def is_document_file(cls, file_path: str) -> bool:
        """检查是否为支持的文档文件"""
        return Path(file_path).suffix.lower() in cls.SUPPORTED_DOCUMENT_EXTENSIONS
    
    @classmethod
    def is_email_file(cls, file_path: str) -> bool:
        """检查是否为支持的邮件文件"""
        return Path(file_path).suffix.lower() in cls.SUPPORTED_EMAIL_EXTENSIONS
    
    @classmethod
    def is_attachment_file(cls, file_path: str) -> bool:
        """检查是否为支持的附件文件"""
        return Path(file_path).suffix.lower() in cls.SUPPORTED_ATTACHMENT_EXTENSIONS

# 全局配置实例
config = Config()
