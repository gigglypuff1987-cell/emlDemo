#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
错误处理模块
提供统一的错误处理和日志记录功能
"""

import logging
import traceback
import functools
from typing import Any, Callable, Optional, Dict
from datetime import datetime
import os

class ErrorHandler:
    """错误处理器"""
    
    def __init__(self, log_file: Optional[str] = None):
        self.log_file = log_file
        self.setup_logging()
    
    def setup_logging(self):
        """设置日志"""
        if self.log_file:
            # 创建日志目录
            os.makedirs(os.path.dirname(self.log_file), exist_ok=True)
            
            # 配置文件日志
            file_handler = logging.FileHandler(self.log_file, encoding='utf-8')
            file_handler.setLevel(logging.ERROR)
            file_formatter = logging.Formatter(
                '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
            )
            file_handler.setFormatter(file_formatter)
            
            # 添加到根日志器
            logging.getLogger().addHandler(file_handler)
    
    def log_error(self, error: Exception, context: str = "", extra_info: Dict[str, Any] = None):
        """记录错误"""
        error_info = {
            'timestamp': datetime.now().isoformat(),
            'error_type': type(error).__name__,
            'error_message': str(error),
            'context': context,
            'traceback': traceback.format_exc()
        }
        
        if extra_info:
            error_info.update(extra_info)
        
        logging.error(f"错误发生: {error_info}")
        
        # 如果是严重错误，也输出到控制台
        if isinstance(error, (SystemExit, KeyboardInterrupt)):
            print(f"严重错误: {error}")
    
    def handle_file_error(self, file_path: str, error: Exception, operation: str = "处理"):
        """处理文件相关错误"""
        context = f"文件 {operation}: {file_path}"
        extra_info = {
            'file_path': file_path,
            'operation': operation,
            'file_exists': os.path.exists(file_path),
            'file_size': os.path.getsize(file_path) if os.path.exists(file_path) else 0
        }
        self.log_error(error, context, extra_info)
    
    def handle_api_error(self, api_name: str, error: Exception, request_data: Dict[str, Any] = None):
        """处理API相关错误"""
        context = f"API调用失败: {api_name}"
        extra_info = {
            'api_name': api_name,
            'request_data': request_data
        }
        self.log_error(error, context, extra_info)

# 全局错误处理器
error_handler = ErrorHandler("logs/error.log")

def handle_errors(context: str = "", log_error: bool = True):
    """错误处理装饰器"""
    def decorator(func: Callable) -> Callable:
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            try:
                return func(*args, **kwargs)
            except Exception as e:
                if log_error:
                    error_handler.log_error(e, context)
                
                # 根据错误类型决定是否重新抛出
                if isinstance(e, (SystemExit, KeyboardInterrupt)):
                    raise
                
                # 对于其他错误，返回默认值或None
                return None
        return wrapper
    return decorator

def handle_async_errors(context: str = "", log_error: bool = True):
    """异步错误处理装饰器"""
    def decorator(func: Callable) -> Callable:
        @functools.wraps(func)
        async def wrapper(*args, **kwargs):
            try:
                return await func(*args, **kwargs)
            except Exception as e:
                if log_error:
                    error_handler.log_error(e, context)
                
                if isinstance(e, (SystemExit, KeyboardInterrupt)):
                    raise
                
                return None
        return wrapper
    return decorator

class RetryableError(Exception):
    """可重试的错误"""
    pass

class FatalError(Exception):
    """致命错误，不应重试"""
    pass

def classify_error(error: Exception) -> str:
    """分类错误类型"""
    if isinstance(error, (SystemExit, KeyboardInterrupt)):
        return "system"
    elif isinstance(error, (FileNotFoundError, PermissionError)):
        return "file"
    elif isinstance(error, (ConnectionError, TimeoutError)):
        return "network"
    elif isinstance(error, (ValueError, TypeError)):
        return "data"
    else:
        return "unknown"

def get_error_suggestion(error: Exception) -> str:
    """获取错误建议"""
    error_type = classify_error(error)
    
    suggestions = {
        "file": "请检查文件路径是否正确，文件是否存在，是否有读取权限",
        "network": "请检查网络连接，确认Ollama服务是否正常运行",
        "data": "请检查输入数据格式是否正确",
        "system": "系统级错误，请检查系统资源是否充足",
        "unknown": "未知错误，请查看详细日志"
    }
    
    return suggestions.get(error_type, suggestions["unknown"])
