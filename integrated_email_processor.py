#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
集成邮件处理脚本
自动识别邮件格式（EML、PST）并统一处理
"""

import os
import sys
import logging
import shutil
from pathlib import Path
from tqdm import tqdm

# 导入邮件处理模块
try:
    from eml_processor_integrated import process_emails_directory, check_ocr_installation
    from pst_to_eml_converter import process_email_files
    MODULES_AVAILABLE = True
except ImportError as e:
    print(f"警告: 某些模块导入失败: {e}")
    MODULES_AVAILABLE = False

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def detect_email_format(input_path):
    """检测邮件格式"""
    input_path = Path(input_path)
    
    if input_path.is_file():
        file_ext = input_path.suffix.lower()
        if file_ext == '.eml':
            return 'eml'
        elif file_ext == '.pst':
            return 'pst'

        else:
            return 'unknown'
    elif input_path.is_dir():
        # 检查目录中的文件类型
        eml_count = len(list(input_path.rglob('*.eml')))
        pst_count = len(list(input_path.rglob('*.pst')))
        if eml_count > 0:
            return 'eml'
        elif pst_count > 0:
            return 'pst'
        else:
            return 'unknown'
    
    return 'unknown'

def convert_to_eml(input_path, temp_dir, max_workers=None):
    """将PST文件转换为EML格式
    
    Args:
        input_path: 输入文件或目录路径
        temp_dir: 临时输出目录
        max_workers: 最大工作线程数，默认为CPU核心数
        
    Returns:
        str: 成功时返回临时目录路径，失败时返回None
    """
    print(f"检测到PST文件，正在转换为EML格式...")
    
    # 创建进度回调函数
    def progress_callback(current, total, status):
        # 计算百分比
        percent = int(current / total * 100) if total > 0 else 0
        # 创建进度条
        bar_length = 40
        filled_length = int(bar_length * current / total) if total > 0 else 0
        bar = '#' * filled_length + '-' * (bar_length - filled_length)
        # 打印进度条
        print(f"\r转换进度: [{bar}] {percent}% ({current}/{total}) {status}", end='')
    
    # 使用多线程处理并显示进度
    if process_email_files(input_path, temp_dir, progress_callback, max_workers):
        print(f"\n转换完成，EML文件保存在: {temp_dir}")
        return temp_dir
    else:
        print("\n转换失败")
        return None

def process_emails(input_path, output_dir=None, force_reprocess=False, max_workers=None, keep_temp=False):
    """处理邮件的主函数
    
    Args:
        input_path: 输入文件或目录路径
        output_dir: 输出目录，如果为None则自动生成
        force_reprocess: 是否强制重新处理已存在的文件
        max_workers: 最大工作线程数，默认为CPU核心数
        keep_temp: 是否保留临时文件
        
    Returns:
        bool: 处理是否成功
    """
    input_path = Path(input_path)
    
    if not input_path.exists():
        print(f"错误: 输入路径不存在: {input_path}")
        return False
    
    # 检测邮件格式
    email_format = detect_email_format(input_path)
    print(f"检测到邮件格式: {email_format}")
    
    if email_format == 'unknown':
        print("错误: 无法识别的邮件格式")
        return False
    
    # 确定输出目录
    if output_dir is None:
        dir_name = input_path.name
        output_dir = input_path.parent / f"{dir_name}_output"
    else:
        output_dir = Path(output_dir)
    
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    # 处理不同格式的邮件
    if email_format == 'pst':
        # 先转换为EML
        temp_eml_dir = os.path.join(output_dir, "temp_eml")
        print(f"使用 {max_workers or '自动(CPU核心数)'} 个线程进行转换")
        
        # 使用多线程转换
        converted_dir = convert_to_eml(input_path, temp_eml_dir, max_workers)
        
        if converted_dir is None:
            return False
        
        # 处理转换后的EML文件
        print("\n开始处理转换后的EML文件...")
        success = process_emails_directory(converted_dir, output_dir, force_reprocess=force_reprocess)
        
        # 清理临时文件
        if os.path.exists(temp_eml_dir) and not keep_temp:
            print("清理临时文件...")
            shutil.rmtree(temp_eml_dir)
            print("临时文件已清理")
        elif keep_temp:
            print(f"保留临时文件: {temp_eml_dir}")
        
        return success
    
    elif email_format == 'eml':
        # 直接处理EML文件
        print("直接处理EML文件...")
        return process_emails_directory(input_path, output_dir, force_reprocess=force_reprocess)
    
    return False

def main():
    """主函数"""
    import argparse
    import time
    
    # 创建命令行参数解析器
    parser = argparse.ArgumentParser(description="集成邮件处理系统 - 支持EML、PST格式")
    parser.add_argument("input_path", help="输入路径，可以是EML、PST文件或包含这些文件的目录")
    parser.add_argument("-o", "--output", dest="output_dir", 
                        help="输出目录路径，默认为'输入名称_output'")
    parser.add_argument("-j", "--jobs", type=int, default=None, 
                        help="并行处理的最大线程数，默认为CPU核心数")
    parser.add_argument("-f", "--force", action="store_true", 
                        help="强制重新处理已存在的文件")
    parser.add_argument("-k", "--keep-temp", action="store_true", 
                        help="保留临时文件（默认会删除）")
    parser.add_argument("-v", "--verbose", action="store_true", 
                        help="显示详细日志信息")
    parser.add_argument("--skip-ocr-check", action="store_true", 
                        help="跳过OCR安装检查")
    
    # 解析命令行参数
    args = parser.parse_args()
    
    # 设置日志级别
    if args.verbose:
        logging.basicConfig(level=logging.INFO, 
                           format='%(asctime)s - %(levelname)s - %(message)s')
    else:
        logging.basicConfig(level=logging.WARNING, 
                           format='%(asctime)s - %(levelname)s - %(message)s')
    
    print("=== 集成邮件处理系统 ===")
    print(f"输入路径: {args.input_path}")
    print(f"输出目录: {args.output_dir or '自动生成'}")
    print(f"并行线程数: {args.jobs or '自动(CPU核心数)'}")
    print(f"强制重新处理: {'是' if args.force else '否'}")
    print(f"保留临时文件: {'是' if args.keep_temp else '否'}")
    print("")
    
    # 检查系统要求
    if not MODULES_AVAILABLE:
        print("错误: 必要的处理模块不可用")
        sys.exit(1)
    
    # 检查OCR安装
    if not args.skip_ocr_check:
        check_ocr_installation()
    
    # 记录开始时间
    start_time = time.time()
    
    # 处理邮件
    print("开始处理邮件...")
    if process_emails(args.input_path, args.output_dir, 
                     force_reprocess=args.force, 
                     max_workers=args.jobs, 
                     keep_temp=args.keep_temp):
        # 计算处理时间
        elapsed_time = time.time() - start_time
        minutes, seconds = divmod(elapsed_time, 60)
        hours, minutes = divmod(minutes, 60)
        
        print(f"\n[OK] 邮件处理完成! 耗时: {int(hours)}小时{int(minutes)}分钟{seconds:.2f}秒")
        
        # 显示输出目录
        if args.output_dir:
            output_path = Path(args.output_dir)
        else:
            dir_name = Path(args.input_path).name
            output_path = Path(args.input_path).parent / f"{dir_name}_output"
        
        print(f"结果保存在: {output_path.absolute()}")
        return 0
    else:
        print("\n[X] 邮件处理失败!")
        return 1

if __name__ == "__main__":
    sys.exit(main())