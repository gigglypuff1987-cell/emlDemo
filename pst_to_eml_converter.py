import os
import sys
import logging
import subprocess
import tempfile
import shutil
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from tqdm import tqdm

# 已移除MSG格式支持

# 尝试导入libpst库
try:
    import libpst
    LIBPST_AVAILABLE = True
except ImportError:
    LIBPST_AVAILABLE = False
    # 检查是否可以使用readpst命令行工具作为备选
    try:
        # 在Windows上检查WSL中的readpst
        if os.name == 'nt':
            subprocess.run(["wsl", "which", "readpst"], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            READPST_WSL_AVAILABLE = True
        else:
            # 在Linux/Mac上直接检查readpst
            subprocess.run(["which", "readpst"], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            READPST_AVAILABLE = True
    except (subprocess.SubprocessError, FileNotFoundError):
        READPST_WSL_AVAILABLE = False
        READPST_AVAILABLE = False
        print("警告: libpst库和readpst命令行工具均未安装，无法处理PST文件")

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def check_dependencies():
    """检查依赖库"""
    print("=== 邮件处理依赖检查 ===")
    
    # 已去除 MSG 支持
    print("[HINT] 已移除 MSG 文件支持，仅支持 PST 转换")
    
    # 检查PST处理依赖
    pst_support = False
    if LIBPST_AVAILABLE:
        print("[OK] libpst 已安装 (PST文件支持 - Python库)")
        pst_support = True
    elif 'READPST_WSL_AVAILABLE' in globals() and READPST_WSL_AVAILABLE:
        print("[OK] readpst 在WSL中可用 (PST文件支持 - WSL命令行)")
        pst_support = True
    elif 'READPST_AVAILABLE' in globals() and READPST_AVAILABLE:
        print("[OK] readpst 已安装 (PST文件支持 - 命令行工具)")
        pst_support = True
    else:
        print("[X] 未找到PST文件处理工具")
        if os.name == 'nt':
            print("  Windows安装选项:")
            print("  1. Python库: pip install libpst")
            print("  2. WSL工具: 在WSL中运行 sudo apt-get install pst-utils")
        else:
            print("  Linux/Mac安装选项:")
            print("  1. Python库: pip install libpst")
            print("  2. 系统工具: sudo apt-get install pst-utils (Ubuntu/Debian)")
            print("               brew install libpst (macOS)")
    
    # 检查多线程支持
    try:
        import concurrent.futures
        print("✓ 多线程支持已启用 (提高转换速度)")
    except ImportError:
        print("! 未检测到concurrent.futures模块，将使用单线程模式")
    
    print("=== 检查完成 ===\n")
    
    return pst_support  # 仅当存在 PST 支持时返回 True

def convert_pst_to_eml(pst_file_path, output_dir, progress_callback=None):
    """将PST文件转换为EML文件
    
    Args:
        pst_file_path: PST文件路径
        output_dir: 输出目录
        progress_callback: 进度回调函数，接收(current, total, status)参数
        
    Returns:
        bool: 转换是否成功
    """
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    # 使用Python库libpst
    if LIBPST_AVAILABLE:
        return _convert_pst_using_libpst(pst_file_path, output_dir, progress_callback)
    
    # 使用WSL中的readpst命令行工具
    elif 'READPST_WSL_AVAILABLE' in globals() and READPST_WSL_AVAILABLE:
        return _convert_pst_using_readpst_wsl(pst_file_path, output_dir, progress_callback)
    
    # 使用本地readpst命令行工具
    elif 'READPST_AVAILABLE' in globals() and READPST_AVAILABLE:
        return _convert_pst_using_readpst(pst_file_path, output_dir, progress_callback)
    
    else:
        print("错误: 未找到可用的PST处理工具，无法处理PST文件")
        return False

def _convert_pst_using_libpst(pst_file_path, output_dir, progress_callback=None):
    """使用libpst库转换PST文件"""
    try:
        # 使用libpst读取PST文件
        pst = libpst.pst_file(pst_file_path)
        
        # 计算总邮件数量
        total_messages = 0
        for folder in pst.folder_tree():
            total_messages += len(folder)
        
        # 初始化进度
        current_message = 0
        
        # 遍历所有邮件
        for folder in pst.folder_tree():
            folder_name = folder.name
            # 为每个文件夹创建子目录
            folder_path = os.path.join(output_dir, folder_name.replace('/', '_'))
            os.makedirs(folder_path, exist_ok=True)
            
            for message in folder:
                try:
                    current_message += 1
                    
                    # 生成EML文件名
                    subject = message.subject or "无主题"
                    date = message.date or "未知日期"
                    safe_subject = "".join(c for c in subject if c.isalnum() or c in (' ', '-', '_')).rstrip()
                    safe_subject = safe_subject[:50]  # 限制长度
                    
                    # 使用UUID确保文件名唯一
                    eml_filename = f"{date}_{safe_subject}_{uuid.uuid4().hex[:8]}.eml"
                    eml_path = os.path.join(folder_path, eml_filename)
                    
                    # 写入EML文件
                    with open(eml_path, 'w', encoding='utf-8') as f:
                        # 写入邮件头
                        f.write(f"From: {message.sender or ''}\n")
                        f.write(f"To: {message.recipient or ''}\n")
                        f.write(f"Subject: {message.subject or ''}\n")
                        f.write(f"Date: {message.date or ''}\n")
                        f.write(f"Message-ID: {message.message_id or ''}\n")
                        f.write(f"Content-Type: text/plain; charset=utf-8\n")
                        f.write(f"Content-Transfer-Encoding: 8bit\n\n")
                        
                        # 写入邮件正文
                        body = message.body or ""
                        f.write(body)
                    
                    # 更新进度
                    if progress_callback:
                        progress_callback(current_message, total_messages, f"处理: {folder_name}/{safe_subject}")
                    else:
                        print(f"已转换 ({current_message}/{total_messages}): {folder_name}/{eml_filename}")
                    
                except Exception as e:
                    logging.error(f"转换邮件失败: {e}")
                    continue
        
        return True
        
    except Exception as e:
        logging.error(f"处理PST文件失败: {e}")
        return False

def _convert_pst_using_readpst_wsl(pst_file_path, output_dir, progress_callback=None):
    """使用WSL中的readpst命令行工具转换PST文件"""
    try:
        # 创建临时目录
        temp_dir = tempfile.mkdtemp()
        
        # 将Windows路径转换为WSL路径
        wsl_temp_dir = subprocess.check_output(["wsl", "wslpath", "-a", temp_dir], text=True).strip()
        wsl_pst_path = subprocess.check_output(["wsl", "wslpath", "-a", pst_file_path], text=True).strip()
        
        # 使用readpst提取邮件
        print(f"使用WSL中的readpst工具处理PST文件: {pst_file_path}")
        if progress_callback:
            progress_callback(0, 100, "使用WSL中的readpst工具提取邮件...")
            
        cmd = ["wsl", "readpst", "-o", wsl_temp_dir, "-e", "-j", "4", wsl_pst_path]
        process = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        
        # 实时读取输出并更新进度
        while True:
            line = process.stdout.readline()
            if not line and process.poll() is not None:
                break
            if line:
                print(line.strip())
                # 尝试从输出中提取进度信息
                if "Processing" in line and progress_callback:
                    try:
                        current = int(line.split()[1])
                        total = int(line.split()[3])
                        progress_callback(current, total, "提取邮件...")
                    except (IndexError, ValueError):
                        pass
        
        # 检查命令是否成功
        if process.returncode != 0:
            error = process.stderr.read()
            logging.error(f"readpst命令执行失败: {error}")
            return False
        
        # 将提取的邮件移动到输出目录
        if progress_callback:
            progress_callback(0, 100, "整理提取的邮件...")
            
        # 复制文件到输出目录
        shutil.copytree(temp_dir, output_dir, dirs_exist_ok=True)
        
        # 清理临时目录
        shutil.rmtree(temp_dir)
        
        if progress_callback:
            progress_callback(100, 100, "PST文件处理完成")
        
        return True
        
    except Exception as e:
        logging.error(f"使用WSL处理PST文件失败: {e}")
        if 'temp_dir' in locals() and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        return False

def _convert_pst_using_readpst(pst_file_path, output_dir, progress_callback=None):
    """使用本地readpst命令行工具转换PST文件"""
    try:
        # 创建临时目录
        temp_dir = tempfile.mkdtemp()
        
        # 使用readpst提取邮件
        print(f"使用readpst工具处理PST文件: {pst_file_path}")
        if progress_callback:
            progress_callback(0, 100, "使用readpst工具提取邮件...")
            
        cmd = ["readpst", "-o", temp_dir, "-e", "-j", "4", pst_file_path]
        process = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        
        # 实时读取输出并更新进度
        while True:
            line = process.stdout.readline()
            if not line and process.poll() is not None:
                break
            if line:
                print(line.strip())
                # 尝试从输出中提取进度信息
                if "Processing" in line and progress_callback:
                    try:
                        current = int(line.split()[1])
                        total = int(line.split()[3])
                        progress_callback(current, total, "提取邮件...")
                    except (IndexError, ValueError):
                        pass
        
        # 检查命令是否成功
        if process.returncode != 0:
            error = process.stderr.read()
            logging.error(f"readpst命令执行失败: {error}")
            return False
        
        # 将提取的邮件移动到输出目录
        if progress_callback:
            progress_callback(0, 100, "整理提取的邮件...")
            
        # 复制文件到输出目录
        shutil.copytree(temp_dir, output_dir, dirs_exist_ok=True)
        
        # 清理临时目录
        shutil.rmtree(temp_dir)
        
        if progress_callback:
            progress_callback(100, 100, "PST文件处理完成")
        
        return True
        
    except Exception as e:
        logging.error(f"使用readpst处理PST文件失败: {e}")
        if 'temp_dir' in locals() and os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        return False

# 已删除 convert_msg_to_eml：MSG 功能已移除

def process_email_files(input_path, output_dir, progress_callback=None, max_workers=None):
    """处理邮件文件的主函数，支持多线程处理"""
    input_path = Path(input_path)
    
    if not input_path.exists():
        print(f"错误: 输入路径不存在: {input_path}")
        return False
    
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    # 如果未指定最大工作线程数，则使用CPU核心数
    if max_workers is None:
        max_workers = os.cpu_count() or 4
    
    # 收集需要处理的文件
    files_to_process = []
    
    if input_path.is_file():
        # 处理单个文件
        file_ext = input_path.suffix.lower()
        
        if file_ext == '.pst':
            files_to_process.append((str(input_path), output_dir, file_ext))
        else:
            print(f"错误: 不支持的文件格式: {file_ext}")
            return False
    
    elif input_path.is_dir():
        # 收集目录中的所有文件
        for file_path in input_path.rglob('*'):
            if file_path.is_file():
                file_ext = file_path.suffix.lower()
                
                if file_ext == '.pst':
                    # 为每个文件创建子目录
                    file_output_dir = os.path.join(output_dir, file_path.stem)
                    files_to_process.append((str(file_path), file_output_dir, file_ext))
    
    # 更新总文件数
    total_count = len(files_to_process)
    
    if total_count == 0:
        print("未找到需要处理的PST文件")
        return False
    
    # 创建进度提示
    if progress_callback:
        progress_callback(0, total_count, f"找到 {total_count} 个文件需要处理")
    else:
        print(f"找到 {total_count} 个文件需要处理")
    
    # 处理单个文件的函数
    def process_file(args):
        file_path, file_output_dir, file_ext = args
        os.makedirs(file_output_dir, exist_ok=True)
        
        # 创建子进度回调函数
        def sub_progress_callback(current, total, status):
            if progress_callback:
                # 文件名作为状态前缀
                file_name = os.path.basename(file_path)
                progress_callback(current, total, f"{file_name}: {status}")
        
        success = False
        try:
            # 处理PST文件
            if file_ext == '.pst':
                success = convert_pst_to_eml(file_path, file_output_dir, sub_progress_callback)
        except Exception as e:
            logging.error(f"处理文件 {file_path} 时出错: {e}")
            success = False
        
        return success, file_path
    
    # 使用线程池处理文件
    success_count = 0
    
    # 如果只有一个文件，直接处理
    if len(files_to_process) == 1:
        success, _ = process_file(files_to_process[0])
        success_count = 1 if success else 0
    else:
        # 使用ThreadPoolExecutor处理多个文件
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            # 提交所有任务
            future_to_file = {executor.submit(process_file, args): args for args in files_to_process}
            
            # 使用tqdm显示进度
            completed = 0
            for future in tqdm(as_completed(future_to_file), total=len(files_to_process), desc="处理文件"):
                completed += 1
                args = future_to_file[future]
                file_path = args[0]
                
                try:
                    success, _ = future.result()
                    if success:
                        success_count += 1
                    
                    # 更新进度
                    if progress_callback:
                        progress_callback(completed, total_count, 
                                         f"已完成 {completed}/{total_count}: {os.path.basename(file_path)}")
                except Exception as e:
                    logging.error(f"获取任务结果时出错: {e}")
    
    # 最终进度更新
    if progress_callback:
        progress_callback(total_count, total_count, 
                         f"处理完成: 成功 {success_count}/{total_count}")
    else:
        print(f"\n处理完成: {success_count}/{total_count} 个文件成功转换")
    
    return success_count > 0

def main():
    """命令行入口函数"""
    import argparse
    import time
    
    # 创建命令行参数解析器
    parser = argparse.ArgumentParser(description="PST 文件转换为 EML 格式工具")
    parser.add_argument("input_path", help="输入路径，可以是 PST 文件或包含该文件的目录")
    parser.add_argument("-o", "--output", dest="output_dir", default="eml_output",
                        help="输出目录路径，默认为'eml_output'")
    parser.add_argument("-j", "--jobs", type=int, default=None, 
                        help="并行处理的最大线程数，默认为CPU核心数")
    parser.add_argument("-v", "--verbose", action="store_true", 
                        help="显示详细日志信息")
    parser.add_argument("--check-only", action="store_true", 
                        help="仅检查依赖项是否满足，不执行转换")
    
    # 解析命令行参数
    args = parser.parse_args()
    
    # 设置日志级别
    if args.verbose:
        logging.basicConfig(level=logging.INFO, 
                           format='%(asctime)s - %(levelname)s - %(message)s')
    else:
        logging.basicConfig(level=logging.WARNING, 
                           format='%(asctime)s - %(levelname)s - %(message)s')
    
    # 检查依赖
    dependencies_ok = check_dependencies()
    
    # 如果只是检查依赖，则退出
    if args.check_only:
        sys.exit(0 if dependencies_ok else 1)
    
    # 如果依赖检查失败，提示用户并退出
    if not dependencies_ok:
        print("\n警告: 依赖项检查未通过，但将尝试继续执行...")
        print("如果转换失败，请安装缺失的依赖项后重试。")
    
    # 创建进度回调函数
    def progress_callback(current, total, status):
        # 计算百分比
        percent = int(current / total * 100) if total > 0 else 0
        # 创建进度条
        bar_length = 40
        filled_length = int(bar_length * current / total) if total > 0 else 0
        bar = '█' * filled_length + '-' * (bar_length - filled_length)
        # 打印进度条
        print(f"\r进度: [{bar}] {percent}% ({current}/{total}) {status}", end='')
    
    # 处理文件
    print(f"\n开始处理: {args.input_path} -> {args.output_dir}")
    print(f"并行线程数: {args.jobs or '自动(CPU核心数)'}\n")
    
    start_time = time.time()
    success = process_email_files(args.input_path, args.output_dir, 
                                progress_callback, args.jobs)
    end_time = time.time()
    
    # 计算处理时间
    elapsed_time = end_time - start_time
    minutes, seconds = divmod(elapsed_time, 60)
    hours, minutes = divmod(minutes, 60)
    
    # 打印处理结果
    print(f"\n\n处理完成! 耗时: {int(hours)}小时{int(minutes)}分钟{seconds:.2f}秒")
    print(f"输出目录: {os.path.abspath(args.output_dir)}")
    
    # 返回处理结果
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())