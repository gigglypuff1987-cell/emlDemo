#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文档和邮件智能化翻译总结系统
主控制脚本
"""

import os
import sys
import argparse
import logging
import time
from pathlib import Path

# 导入配置和工具模块
from config import config
from utils import format_duration, get_system_info, safe_print

# 延迟导入，避免在不需要的模式下触发额外依赖与控制台输出
MODULES_AVAILABLE = None  # 在检查阶段按需判定

def _import_process_documents():
    from document_processor import process_documents_async
    return process_documents_async

def _import_email_modules():
    # 仅在邮件模式下按需导入
    from eml_processor_integrated import process_emails_directory as process_emails
    try:
        from eml_processor_integrated import check_ocr_installation
    except Exception:
        # 某些环境仅在调用时再做详细检查
        def check_ocr_installation():
            safe_print("(跳过 OCR 安装检查)")
    return process_emails, check_ocr_installation

logging.basicConfig(level=getattr(logging, config.LOG_LEVEL), format=config.LOG_FORMAT)

def print_banner():
    """打印系统横幅（ASCII 兼容，避免控制台编码问题）"""
    banner_lines = [
        "============================================================",
        "             文档和邮件智能化翻译总结系统",
        "",
        "  功能特性:",
        "  - 纯文本文档处理 (PDF, DOCX, PPTX)",
        "  - 智能邮件处理 (EML, PST) - 自动格式识别",
        "  - 智能翻译和摘要生成",
        "  - 结构化输出 (Excel报表 + 用户文件夹)",
        "  - OCR 文字识别支持",
        "  - 已处理文件智能跳过，避免重复处理",
        "  - 支持在现有报表上继续叠加新记录",
        "  - 实时处理统计和进度显示",
        "============================================================",
    ]
    try:
        safe_print("\n".join(banner_lines))
    except Exception as e:
        # 如果还有编码问题，使用更安全的方式
        safe_print("============================================================")
        safe_print("             文档和邮件智能化翻译总结系统")
        safe_print("============================================================")

def check_system_requirements(mode=None):
    """检查系统要求"""
    safe_print("=== 系统要求检查 ===")
    
    # 检查Python版本
    python_version = sys.version_info
    if python_version.major < 3 or (python_version.major == 3 and python_version.minor < 7):
        safe_print(f"[X] Python版本过低: {python_version.major}.{python_version.minor}")
        safe_print("  需要Python 3.7或更高版本")
        return False
    else:
        safe_print(f"[OK] Python版本: {python_version.major}.{python_version.minor}.{python_version.micro}")
    
    # 按需检查模块可用性
    if mode == 'documents':
        try:
            from document_processor import process_documents_async  # noqa: F401
            safe_print("[OK] 文档处理模块可用")
        except ImportError as e:
            safe_print(f"[X] 文档处理模块不可用: {e}")
            safe_print("  请检查依赖安装: pip install -r requirements.txt")
            return False
    elif mode == 'emails':
        emails_ok = True
        try:
            from integrated_email_processor import process_emails  # noqa: F401
            safe_print("[OK] 集成邮件处理模块可用")
        except ImportError as e:
            safe_print(f"[X] 集成邮件处理模块不可用: {e}")
            emails_ok = False
        # libpst 为系统工具，尽量不在此处硬失败
        safe_print("[HINT] 未检测到 libpst，PST 文件可能无法直接处理 (可选: WSL apt install readpst 或 choco install libpst)")
        if not emails_ok:
            safe_print("  请检查依赖安装: pip install -r requirements.txt")
            return False
    else:
        safe_print("(未指定模式，跳过模块详细检查)")
    
    # 检查Ollama服务
    try:
        import requests
        response = requests.get("http://localhost:11434/api/tags", timeout=5)
        if response.status_code == 200:
            safe_print("[OK] Ollama 服务可用")
        else:
            safe_print("[X] Ollama 服务响应异常")
            return False
    except Exception as e:
        safe_print(f"[X] Ollama 服务不可用: {e}")
        safe_print("  请确保 Ollama 服务正在运行: http://localhost:11435")
        return False
    
    safe_print("=== 检查完成 ===\n")
    return True

async def process_documents_mode(input_path, **kwargs):
    """文档处理模式"""
    safe_print("=== 文档处理模式 ===")
    
    if not os.path.exists(input_path):
        safe_print(f"错误: 输入路径不存在: {input_path}")
        return False
    
    try:
        # 获取参数
        force_reprocess = kwargs.get('force', False)
        output_dir = kwargs.get('output')
        
        # 显示处理参数
        safe_print(f"输入路径: {input_path}")
        safe_print(f"输出目录: {output_dir or '自动生成'}")
        safe_print(f"强制重新处理: {'是' if force_reprocess else '否'}")
        safe_print("")
        
        process_documents = _import_process_documents()
        
        # 添加进度回调函数
        def progress_callback(current, total, status=""):
            if total > 0:
                percent = min(100, int(current * 100 / total))
                safe_print(f"处理进度: {percent}% ({current}/{total}) {status}")
            else:
                safe_print(f"处理中: {current} {status}")
        
        # 记录开始时间
        start_time = time.time()
        
        # 调用处理函数
        await process_documents(input_path, output_dir=output_dir, force_reprocess=force_reprocess, progress_callback=progress_callback)
        
        # 计算处理时间
        elapsed_time = time.time() - start_time
        safe_print(f"\n处理完成! 耗时: {format_duration(elapsed_time)}")
        return True
    except Exception as e:
        logging.error(f"文档处理失败: {e}")
        return False

async def process_emails_mode(input_path, **kwargs):
    """邮件处理模式"""
    safe_print("=== 邮件处理模式 ===")
    
    if not os.path.exists(input_path):
        safe_print(f"错误: 输入路径不存在: {input_path}")
        return False
    
    # 检查OCR安装（可用则检查，异常则继续）
    if not kwargs.get('skip_ocr_check', False):
        try:
            _, check_ocr_install = _import_email_modules()
            check_ocr_install()
        except Exception:
            pass
    
    # 使用集成邮件处理器
    try:
        process_emails, _ = _import_email_modules()
        
        # 获取参数
        force_reprocess = kwargs.get('force', False)
        max_workers = kwargs.get('jobs', None)
        keep_temp = kwargs.get('keep_temp', False)
        output_dir = kwargs.get('output')
        
        # 显示处理参数
        safe_print(f"输入路径: {input_path}")
        safe_print(f"输出目录: {output_dir or '自动生成'}")
        safe_print(f"并行线程数: {max_workers or '自动(CPU核心数)'}")
        safe_print(f"强制重新处理: {'是' if force_reprocess else '否'}")
        safe_print(f"保留临时文件: {'是' if keep_temp else '否'}")
        safe_print("")
        
        # 添加进度回调函数
        def progress_callback(current, total, status=""):
            if total > 0:
                percent = min(100, int(current * 100 / total))
                safe_print(f"处理进度: {percent}% ({current}/{total}) {status}")
            else:
                safe_print(f"处理中: {current} {status}")
        
        # 记录开始时间
        start_time = time.time()
        
        # 调用处理函数
        result = await process_emails(input_path, output_dir, 
                              force_reprocess=force_reprocess,
                              progress_callback=progress_callback)
        
        # 计算处理时间
        elapsed_time = time.time() - start_time
        if result:
            safe_print(f"\n处理完成! 耗时: {format_duration(elapsed_time)}")
        
        return result
    except ImportError:
        safe_print("错误: 集成邮件处理模块不可用")
        return False
    except Exception as e:
        logging.error(f"邮件处理失败: {e}")
        return False

def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description="文档和邮件智能化翻译总结系统",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用示例:
  # 处理文档
  python main_processor.py documents --input ./documents_folder
  
  # 处理邮件（支持EML、PST格式）
  python main_processor.py emails --input ./emails_folder
  python main_processor.py emails --input emails.pst
  
  # 指定输出目录
  python main_processor.py documents --input ./docs --output ./results
  python main_processor.py emails --input ./emails --output ./results
  
  # 强制重新处理所有文件（跳过已处理文件检查）
  python main_processor.py documents --input ./docs --force
  python main_processor.py emails --input ./emails --force
  
功能特性:
  • 自动跳过已处理的文档或邮件，避免重复处理
  • 支持在现有Excel报表上继续叠加新记录
  • 实时显示处理统计信息
  • 支持强制重新处理模式
        """
    )
    
    subparsers = parser.add_subparsers(dest='mode', help='处理模式')
    
    # 文档处理子命令
    doc_parser = subparsers.add_parser('documents', help='处理纯文本文档')
    doc_parser.add_argument('--input', '-i', required=True, help='输入路径（文件或目录）')
    doc_parser.add_argument('--output', '-o', help='输出目录（可选）')
    doc_parser.add_argument('--force', '-f', action='store_true', help='强制重新处理所有文件（跳过已处理文件检查）')
    
    # 邮件处理子命令
    email_parser = subparsers.add_parser('emails', help='处理邮件文件（支持EML、PST格式）')
    email_parser.add_argument('--input', '-i', required=True, help='输入路径（EML文件夹或PST文件）')
    email_parser.add_argument('--output', '-o', help='输出目录（可选，默认自动生成XXX_output）')
    email_parser.add_argument('--force', '-f', action='store_true', help='强制重新处理所有文件（跳过已处理文件检查）')
    email_parser.add_argument('--jobs', '-j', type=int, help='并行处理的最大线程数，默认为CPU核心数')
    email_parser.add_argument('--keep-temp', '-k', action='store_true', help='保留临时文件（默认会删除）')
    email_parser.add_argument('--skip-ocr-check', action='store_true', help='跳过OCR安装检查')
    email_parser.add_argument('--verbose', '-v', action='store_true', help='显示详细日志信息')
    
    args = parser.parse_args()
    
    # 打印横幅
    print_banner()
    
    # 检查系统要求
    if not check_system_requirements(args.mode):
        safe_print("系统要求检查失败，请解决上述问题后重试。")
        sys.exit(1)
    
    # 配置日志级别
    if hasattr(args, 'verbose') and args.verbose:
        logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')
    else:
        logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
    
    # 根据模式执行相应处理
    if args.mode == 'documents':
        import asyncio
        success = asyncio.run(process_documents_mode(args.input, output=args.output, force=args.force))
    elif args.mode == 'emails':
        import asyncio
        success = asyncio.run(process_emails_mode(
            args.input, 
            output=args.output, 
            force=args.force,
            jobs=args.jobs,
            keep_temp=args.keep_temp,
            skip_ocr_check=args.skip_ocr_check
        ))
    else:
        parser.print_help()
        return
    
    if success:
        safe_print("\n[OK] 处理完成！")
    else:
        safe_print("\n[X] 处理失败！")
        sys.exit(1)

if __name__ == "__main__":
    main()
