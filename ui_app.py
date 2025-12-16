import os
import sys
import json
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, font
from datetime import datetime
import webbrowser
from pathlib import Path


def _init_numexpr_threads(default_threads=None):
    """Initialize NumExpr thread count early so child processes inherit it.

    Priority:
    1) Respect existing environment variable NUMEXPR_MAX_THREADS
    2) Use provided default_threads if given
    3) Fallback to min(os.cpu_count() or 8, 16)
    """
    try:
        env_key = "NUMEXPR_MAX_THREADS"
        # 1) Respect existing env if set
        preset = str(os.environ.get(env_key, "")).strip()
        if preset:
            threads = int(preset)
        elif default_threads is not None:
            # 2) Explicit default passed in
            threads = int(default_threads)
        else:
            # 3) Auto: ~75% of logical CPUs, with practical bounds
            cpu = os.cpu_count() or 8
            auto = max(1, int(cpu * 0.75))
            # Cap to avoid oversubscription on very high core machines
            threads = min(auto, 32)

        # Set env for subprocesses
        os.environ[env_key] = str(threads)
        # Some libraries also read NUMEXPR_NUM_THREADS
        os.environ.setdefault("NUMEXPR_NUM_THREADS", str(threads))

        # Apply in current process if available
        try:
            import numexpr as ne
            ne.set_num_threads(threads)
        except Exception:
            pass
        return threads
    except Exception:
        return None

class StreamReaderThread(threading.Thread):
    """后台读取子进程输出并推送到回调。"""

    def __init__(self, pipe, on_line_callback):
        super().__init__(daemon=True)
        self.pipe = pipe
        self.on_line_callback = on_line_callback

    def run(self):
        try:
            for raw_line in iter(self.pipe.readline, b""):
                try:
                    line = raw_line.decode(errors="ignore")
                except Exception:
                    line = str(raw_line)
                self.on_line_callback(line)
        finally:
            try:
                self.pipe.close()
            except Exception:
                pass


class App(tk.Tk):
    """文档与邮件智能处理 GUI 应用"""

    def __init__(self):
        super().__init__()
        # Initialize NumExpr threads early
        threads = _init_numexpr_threads()
        self._initial_numexpr_threads = threads
        self.title("文档与邮件智能处理系统")
        self.geometry("1024x720")
        self.minsize(900, 600)
        
        # 设置应用图标（如果有）
        try:
            self.iconbitmap("icon.ico")
        except:
            pass
            
        # 初始化变量
        self.process = None
        self.stdout_thread = None
        self.stderr_thread = None
        self.recent_paths = self._load_recent_paths()
        self.current_theme = tk.StringVar(value="light")
        
        # 设置样式
        self.style = ttk.Style()
        
        # 先构建UI
        self._build_ui()
        self._bind_events()
        
        # 然后应用主题
        self._apply_theme()

    def _build_ui(self):
        # 创建主菜单
        self._create_menu()
        
        # 主容器
        container = ttk.Frame(self)
        container.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

        # 顶部标题区域
        header = ttk.Frame(container)
        header.pack(fill=tk.X, pady=(0, 15))
        title_font = font.Font(size=14, weight="bold")
        # 在标题中附带显示 NumExpr 线程数（若已获取）
        header_title = "文档和邮件智能化翻译总结系统"
        try:
            init_threads = getattr(self, "_initial_numexpr_threads", None)
            if init_threads:
                header_title += f"  (NumExpr: {init_threads} 线程)"
        except Exception:
            pass
        self.title_label = ttk.Label(header, text=header_title)
        self.title_label.pack(side=tk.LEFT)
        
        # 主题切换按钮
        '''
        theme_frame = ttk.Frame(header)
        theme_frame.pack(side=tk.RIGHT)
        ttk.Radiobutton(theme_frame, text="浅色", value="light", variable=self.current_theme, 
                       command=self._apply_theme).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(theme_frame, text="深色", value="dark", variable=self.current_theme, 
                       command=self._apply_theme).pack(side=tk.LEFT, padx=5)
	'''
        # 配置区 - 使用更现代的设计
        cfg = ttk.LabelFrame(container, text="配置选项")
        cfg.pack(fill=tk.X, pady=(0, 15))

        # 模式选择 - 使用更明显的视觉区分
        mode_row = ttk.Frame(cfg)
        mode_row.pack(fill=tk.X, pady=10, padx=10)
        ttk.Label(mode_row, text="处理模式:", width=12).pack(side=tk.LEFT)
        self.mode_var = tk.StringVar(value="documents")
        mode_frame = ttk.Frame(mode_row)
        mode_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Radiobutton(mode_frame, text="文档处理", value="documents", 
                       variable=self.mode_var, command=self._on_mode_change).pack(side=tk.LEFT, padx=15)
        ttk.Radiobutton(mode_frame, text="邮件处理", value="emails", 
                       variable=self.mode_var, command=self._on_mode_change).pack(side=tk.LEFT, padx=15)

        # 输入路径 - 添加下拉历史记录
        input_row = ttk.Frame(cfg)
        input_row.pack(fill=tk.X, pady=10, padx=10)
        ttk.Label(input_row, text="输入路径:", width=12).pack(side=tk.LEFT)
        input_frame = ttk.Frame(input_row)
        input_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self.input_var = tk.StringVar()
        self.input_entry = ttk.Combobox(input_frame, textvariable=self.input_var, values=self.recent_paths.get('input', []))
        self.input_entry.pack(fill=tk.X, expand=True)
        btn_frame = ttk.Frame(input_row)
        btn_frame.pack(side=tk.RIGHT)
        ttk.Button(btn_frame, text="选择文件夹", command=self._choose_input_dir).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="选择文件", command=self._choose_input_file).pack(side=tk.LEFT, padx=2)

        # 输出目录 - 添加下拉历史记录
        out_row = ttk.Frame(cfg)
        out_row.pack(fill=tk.X, pady=10, padx=10)
        ttk.Label(out_row, text="输出目录:", width=12).pack(side=tk.LEFT)
        out_frame = ttk.Frame(out_row)
        out_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self.output_var = tk.StringVar()
        self.output_entry = ttk.Combobox(out_frame, textvariable=self.output_var, values=self.recent_paths.get('output', []))
        self.output_entry.pack(fill=tk.X, expand=True)
        ttk.Button(out_row, text="选择目录", command=self._choose_output_dir).pack(side=tk.RIGHT)

        # 选项区 - 更整洁的布局
        opts_row = ttk.Frame(cfg)
        opts_row.pack(fill=tk.X, pady=10, padx=10)
        ttk.Label(opts_row, text="处理选项:", width=12).pack(side=tk.LEFT)
        opts_frame = ttk.Frame(opts_row)
        opts_frame.pack(side=tk.LEFT, fill=tk.X)
        self.force_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts_frame, text="强制重新处理所有文件 (--force)", 
                        variable=self.force_var).pack(side=tk.LEFT)

        # 线程设置 - 根据机器线程数进行调节，最大为CPU的60%
        threads_row = ttk.Frame(cfg)
        threads_row.pack(fill=tk.X, pady=6, padx=10)
        ttk.Label(threads_row, text="NumExpr线程:", width=12).pack(side=tk.LEFT)
        self.numexpr_threads_var = tk.IntVar()
        try:
            cpu = os.cpu_count() or 8
            self.numexpr_max_selectable = max(1, int(cpu * 0.60))
        except Exception:
            self.numexpr_max_selectable = 8
        # 初始线程：取当前生效的 threads，若超出上限则截断
        init_threads = getattr(self, "_initial_numexpr_threads", None)
        initial_threads = init_threads or 1
        if initial_threads > self.numexpr_max_selectable:
            initial_threads = self.numexpr_max_selectable
        self.numexpr_threads_var.set(initial_threads)
        self.numexpr_spin = ttk.Spinbox(
            threads_row,
            from_=1,
            to=self.numexpr_max_selectable,
            textvariable=self.numexpr_threads_var,
            width=6,
            command=self._on_threads_changed
        )
        self.numexpr_spin.pack(side=tk.LEFT)
        ttk.Label(threads_row, text=f"(最多 {self.numexpr_max_selectable})").pack(side=tk.LEFT, padx=6)

        # 操作区 - 更突出的按钮
        actions = ttk.Frame(container)
        actions.pack(fill=tk.X, pady=10)
        
        # 左侧按钮组
        left_actions = ttk.Frame(actions)
        left_actions.pack(side=tk.LEFT)
        self.btn_check = ttk.Button(left_actions, text="环境检查", width=12, command=self._on_check)
        self.btn_run = ttk.Button(left_actions, text="开始处理", width=12, command=self._on_run, style="Accent.TButton")
        self.btn_stop = ttk.Button(left_actions, text="停止", width=12, command=self._on_stop, state=tk.DISABLED)
        self.btn_check.pack(side=tk.LEFT, padx=5)
        self.btn_run.pack(side=tk.LEFT, padx=5)
        self.btn_stop.pack(side=tk.LEFT, padx=5)
        
        # 右侧帮助按钮
        right_actions = ttk.Frame(actions)
        right_actions.pack(side=tk.RIGHT)
        self.btn_help = ttk.Button(right_actions, text="帮助", width=8, command=self._show_help)
        self.btn_about = ttk.Button(right_actions, text="关于", width=8, command=self._show_about)
        self.btn_help.pack(side=tk.LEFT, padx=5)
        self.btn_about.pack(side=tk.LEFT, padx=5)

        # 进度显示区
        progress_frame = ttk.Frame(container)
        progress_frame.pack(fill=tk.X, pady=5)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.progress = ttk.Progressbar(progress_frame, variable=self.progress_var, mode="determinate", maximum=100)
        self.progress.pack(fill=tk.X)
        
        # 日志显示 - 改进样式和功能
        log_frame = ttk.LabelFrame(container, text="处理日志")
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        
        # 日志工具栏
        log_toolbar = ttk.Frame(log_frame)
        log_toolbar.pack(fill=tk.X, padx=5, pady=2)
        ttk.Button(log_toolbar, text="清空日志", command=self._clear_log).pack(side=tk.LEFT, padx=2)
        ttk.Button(log_toolbar, text="保存日志", command=self._save_log).pack(side=tk.LEFT, padx=2)
        
        # 日志文本区域
        log_container = ttk.Frame(log_frame)
        log_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.log_text = tk.Text(log_container, wrap=tk.NONE, height=20, bg="#f5f5f5")
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.log_text.configure(state=tk.DISABLED)
        self.log_text.tag_configure("info", foreground="#0066cc")
        self.log_text.tag_configure("success", foreground="#008800")
        self.log_text.tag_configure("error", foreground="#cc0000")
        self.log_text.tag_configure("warning", foreground="#cc6600")
        self.log_text.tag_configure("progress", foreground="#0066CC", font=("Consolas", 10, "bold"))
        
        # 滚动条
        y_scroll = ttk.Scrollbar(log_container, orient=tk.VERTICAL, command=self.log_text.yview)
        x_scroll = ttk.Scrollbar(log_frame, orient=tk.HORIZONTAL, command=self.log_text.xview)
        self.log_text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        x_scroll.pack(side=tk.BOTTOM, fill=tk.X)

        # 状态栏 - 更现代的设计
        status_frame = ttk.Frame(self)
        status_frame.pack(fill=tk.X, side=tk.BOTTOM, pady=2)
        self.status_var = tk.StringVar(value="就绪")
        status = ttk.Label(status_frame, textvariable=self.status_var, anchor=tk.W, padding=(5, 2))
        status.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # 版本信息
        version = ttk.Label(status_frame, text="v1.0.0", padding=(5, 2))
        version.pack(side=tk.RIGHT)

        # 初始化界面状态
        self._on_mode_change()
        
        # 初始化进度条和状态
        self.progress_var.set(0)
        self._set_status("就绪 - 请选择处理模式和输入路径")
        # 在日志开头显示 NumExpr 线程数
        try:
            if self.numexpr_threads_var.get():
                self._append_log(f"NumExpr 线程数: {self.numexpr_threads_var.get()}")
        except Exception:
            pass

    def _bind_events(self):
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        # 绑定快捷键
        self.bind("<F1>", lambda e: self._show_help())
        self.bind("<F5>", lambda e: self._on_run())
        self.bind("<Escape>", lambda e: self._on_stop() if self.process else None)

    def _on_mode_change(self):
        mode = self.mode_var.get()
        if mode == "documents":
            tip = "请选择 PDF/DOCX/PPTX/图片(PNG/JPG/JPEG/BMP/TIF/TIFF/GIF) 文件或包含这些文件的文件夹"
        else:
            tip = "请选择 EML 目录或单个 EML/PST 文件"
        self._set_status(tip)

    def _set_status(self, text):
        self.status_var.set(text)

    def _append_log(self, line):
        ts = datetime.now().strftime("%H:%M:%S")
        msg = f"[{ts}] {line}"
        
        # 确定日志类型和标签
        tag = "info"  # 默认标签
        
        # 检查是否为环境检查标题
        if "=== 系统要求检查 ===" in line or "=== 检查完成 ===" in line or "=== OCR模块安装状态 ===" in line:
            tag = "check_title"  # 环境检查标题使用特殊标签
            # 为标题添加前后空格以增强显示效果
            line = f" {line} "
            msg = f"[{ts}] {line}"
        elif "✅" in line or "[OK]" in line or "成功" in line:
            tag = "success"
            # 为环境检查结果添加更醒目的标记
            if "[OK]" in line and "系统要求检查" in self.log_text.get("1.0", tk.END):
                line = line.replace("[OK]", "✅ [OK]")
                msg = f"[{ts}] {line}"
        elif "❌" in line or "[X]" in line or "错误" in line or "失败" in line:
            tag = "error"
            # 为环境检查错误添加更醒目的标记
            if "[X]" in line and "系统要求检查" in self.log_text.get("1.0", tk.END):
                line = line.replace("[X]", "❌ [X]")
                msg = f"[{ts}] {line}"
        elif "⚠️" in line or "[HINT]" in line or "警告" in line:
            tag = "warning"
            # 为环境检查提示添加更醒目的标记
            if "[HINT]" in line and "系统要求检查" in self.log_text.get("1.0", tk.END):
                line = line.replace("[HINT]", "ℹ️ [HINT]")
                msg = f"[{ts}] {line}"
        elif "处理进度:" in line:
            tag = "progress"  # 进度信息使用特殊标签
            
        # 更新进度条（如果包含进度信息）
        if "处理进度:" in line:
            try:
                progress_text = line.split("处理进度:")[1].strip()
                if "%" in progress_text:
                    # 解析进度值
                    progress_value = float(progress_text.split("%")[0].strip())
                    
                    # 平滑过渡到新的进度值
                    current_value = self.progress_var.get()
                    if abs(progress_value - current_value) > 0.5:  # 只有变化超过0.5%才更新
                        # 使用after方法创建平滑动画效果
                        def update_progress(target, steps=5):
                            current = self.progress_var.get()
                            if steps <= 0 or abs(current - target) < 0.5:
                                self.progress_var.set(target)
                                return
                            
                            # 计算下一步的值
                            next_value = current + (target - current) / steps
                            self.progress_var.set(next_value)
                            self.after(20, lambda: update_progress(target, steps-1))
                        
                        update_progress(progress_value)
                    
                    # 更新状态栏显示当前进度
                    status_info = progress_text.split(")", 1)[1].strip() if ")" in progress_text else progress_text
                    self._set_status(f"进度: {progress_value:.1f}% - {status_info}")
            except Exception as e:
                logging.debug(f"解析进度信息出错: {e}")
                pass
            
        def _append():
            self.log_text.configure(state=tk.NORMAL)
            self.log_text.insert(tk.END, msg, tag)
            if not msg.endswith("\n"):
                self.log_text.insert(tk.END, "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state=tk.DISABLED)
        self.after(0, _append)

    def _choose_input_dir(self):
        path = filedialog.askdirectory(title="选择输入文件夹")
        if path:
            self.input_var.set(path)

    def _choose_input_file(self):
        mode = self.mode_var.get()
        if mode == "documents":
            filetypes = [
                ("文档与图片", "*.pdf *.docx *.pptx *.png *.jpg *.jpeg *.bmp *.tif *.tiff *.gif"),
                ("PDF", "*.pdf"),
                ("Word", "*.docx"),
                ("PPT", "*.pptx"),
                ("图片", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.gif"),
                ("所有文件", "*.*")
            ]
        else:
            filetypes = [("邮件", "*.eml *.pst"), ("所有文件", "*.*")]
        path = filedialog.askopenfilename(title="选择输入文件", filetypes=filetypes)
        if path:
            self.input_var.set(path)

    def _choose_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.output_var.set(path)

    def _validate_inputs(self):
        mode = self.mode_var.get()
        input_path = self.input_var.get().strip()
        output_dir = self.output_var.get().strip()

        if not input_path:
            messagebox.showwarning("提示", "请输入/选择输入路径")
            return None

        if mode == "documents":
            # 文档模式支持文件夹或单个文件
            if not os.path.exists(input_path):
                messagebox.showwarning("提示", "输入路径不存在")
                return None
            elif os.path.isfile(input_path):
                # 检查文件扩展名
                ext = os.path.splitext(input_path)[1].lower()
                if ext not in ['.pdf', '.docx', '.pptx', '.png', '.jpg', '.jpeg', '.bmp', '.tif', '.tiff', '.gif']:
                    messagebox.showwarning("提示", "文档模式下，请选择 PDF/DOCX/PPTX/图片(PNG/JPG/JPEG/BMP/TIF/TIFF/GIF) 文件或包含这些文件的文件夹")
                    return None
            elif not os.path.isdir(input_path):
                messagebox.showwarning("提示", "输入路径既不是文件也不是文件夹")
                return None

        if output_dir and not os.path.isdir(output_dir):
            try:
                os.makedirs(output_dir, exist_ok=True)
            except Exception as e:
                messagebox.showerror("错误", f"无法创建输出目录:\n{e}")
                return None

        return {"mode": mode, "input": input_path, "output": output_dir, "force": self.force_var.get()}

    def _python_executable(self):
        return sys.executable or "python"

    def _is_frozen(self):
        return getattr(sys, 'frozen', False)

    def _bundle_dir(self):
        if self._is_frozen():
            return os.path.dirname(sys.executable)
        return os.path.dirname(os.path.abspath(__file__))

    def _cli_executable_path(self):
        """在打包状态下，定位同目录下的 processor_cli 可执行文件。
        非打包状态返回 None。
        """
        if not self._is_frozen():
            return None
        exe_name = "processor_cli.exe" if os.name == "nt" else "processor_cli"
        # 优先：同级目录
        candidates = [
            os.path.join(self._bundle_dir(), exe_name),
            # onedir 布局：某些打包工具会把附带二进制放到 _internal 下
            os.path.join(self._bundle_dir(), "_internal", exe_name),
        ]
        for candidate in candidates:
            if os.path.exists(candidate) and os.path.isfile(candidate):
                try:
                    if os.access(candidate, os.X_OK):
                        return candidate
                except Exception:
                    continue
        return None

    def _main_processor_path(self):
        base = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, "main_processor.py")

    def _on_check(self):
        cfg = self._validate_inputs()
        if cfg is None:
            return
        mode = cfg["mode"]
        cli = self._cli_executable_path()
        if cli:
            # 保护：避免错误指向 GUI 本体
            try:
                gui_path = os.path.join(self._bundle_dir(), "eml_ui" if os.name != "nt" else "eml_ui.exe")
                if os.path.exists(gui_path) and os.path.samefile(cli, gui_path):
                    messagebox.showerror(
                        "错误",
                        "检测到 processor_cli 指向 GUI 可执行文件，可能是复制/链接错误。\n"
                        "请确保 CLI 与 GUI 是不同的可执行文件，并放在同一目录。"
                    )
                    return
            except Exception:
                pass
            cmd = [cli, "--check", mode]
        else:
            # 在打包环境下如果缺少 CLI，可执行 sys.executable 会再次启动 GUI。
            # 因此直接提示用户缺少依赖的 CLI 可执行文件并返回。
            if self._is_frozen():
                messagebox.showerror(
                    "错误",
                    "打包版本缺少 processor_cli，可执行文件应与 eml_ui 同目录。\n"
                    "请使用完整构建（先构建 CLI，再构建 GUI）或将 processor_cli 复制到应用目录。"
                )
                return
            py = self._python_executable()
            cmd = [py, "-c", f"import main_processor as m; m.check_system_requirements('{mode}')"]
        self._append_log("")
        self._append_log("=== 系统要求检查 ===")
        self._append_log("正在检查系统环境和依赖项...")
        self._run_subprocess(cmd)

    def _on_run(self):
        cfg = self._validate_inputs()
        if cfg is None:
            return
        mode = cfg["mode"]
        input_path = cfg["input"]
        output_dir = cfg["output"]
        force = cfg["force"]

        cli = self._cli_executable_path()
        if cli:
            # 保护：避免错误指向 GUI 本体
            try:
                gui_path = os.path.join(self._bundle_dir(), "eml_ui" if os.name != "nt" else "eml_ui.exe")
                if os.path.exists(gui_path) and os.path.samefile(cli, gui_path):
                    messagebox.showerror(
                        "错误",
                        "检测到 processor_cli 指向 GUI 可执行文件，可能是复制/链接错误。\n"
                        "请确保 CLI 与 GUI 是不同的可执行文件，并放在同一目录。"
                    )
                    return
            except Exception:
                pass
            cmd = [cli, mode, "--input", input_path]
        else:
            # 在打包环境下如果缺少 CLI，可执行 sys.executable 会再次启动 GUI。
            # 因此直接提示用户缺少依赖的 CLI 可执行文件并返回。
            if self._is_frozen():
                messagebox.showerror(
                    "错误",
                    "打包版本缺少 processor_cli，可执行文件应与 eml_ui 同目录。\n"
                    "请使用完整构建（先构建 CLI，再构建 GUI）或将 processor_cli 复制到应用目录。"
                )
                return
            py = self._python_executable()
            main_py = self._main_processor_path()
            if not os.path.exists(main_py):
                messagebox.showerror("错误", f"未找到主程序: {main_py}")
                return
            cmd = [py, main_py, mode, "--input", input_path]
        if output_dir:
            cmd += ["--output", output_dir]
        if force:
            cmd += ["--force"]

        self._append_log("")
        self._append_log("=== 启动处理进程 ===")
        self._append_log("命令: " + " ".join([f'"{c}"' if " " in c else c for c in cmd]))
        self._run_subprocess(cmd)

    def _run_subprocess(self, cmd):
        if self.process is not None:
            messagebox.showinfo("提示", "已有任务在运行，请先停止或等待完成")
            return

        try:
            working_dir = self._bundle_dir()
            self.process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                cwd=working_dir,
            )
        except Exception as e:
            self.process = None
            messagebox.showerror("错误", f"无法启动进程:\n{e}")
            return

        self.btn_run.configure(state=tk.DISABLED)
        self.btn_check.configure(state=tk.DISABLED)
        self.btn_stop.configure(state=tk.NORMAL)
        
        # 检查是否是环境检查进程
        is_check_process = "系统要求检查" in self.log_text.get("1.0", tk.END)
        
        # 更新状态栏显示当前任务类型
        if is_check_process:
            self._set_status("正在检查系统环境和依赖项...")
            # 启动进度条动画，表示检查正在进行中
            self._start_progress_animation()
        else:
            mode = self.mode_var.get()
            task_type = "文档处理" if mode == "documents" else "邮件处理"
            self._set_status(f"{task_type}任务运行中...")
            # 重置进度条
            self.progress_var.set(0)

        self.stdout_thread = StreamReaderThread(self.process.stdout, self._append_log)
        self.stderr_thread = StreamReaderThread(self.process.stderr, self._append_log)
        self.stdout_thread.start()
        self.stderr_thread.start()

        threading.Thread(target=self._wait_process_end, daemon=True).start()
        
    def _start_progress_animation(self):
        """启动进度条动画，用于环境检查等没有明确进度的操作"""
        if self.process is None:
            return
            
        # 设置初始进度
        current_progress = self.progress_var.get()
        next_progress = min(current_progress + 5, 90)  # 最多到90%，留出完成时的空间
        self.progress_var.set(next_progress)
        
        # 如果进程仍在运行，继续动画
        if self.process is not None and self.process.poll() is None:
            self.after(500, self._start_progress_animation)

    def _wait_process_end(self):
        if self.process is None:
            return
        rc = self.process.wait()
        self.after(0, lambda: self._on_process_finished(rc))

    def _on_process_finished(self, return_code):
        self.btn_run.configure(state=tk.NORMAL)
        self.btn_check.configure(state=tk.NORMAL)
        self.btn_stop.configure(state=tk.DISABLED)
        self.process = None
        self._append_log("")
        
        # 检查是否是环境检查进程
        is_check_process = "系统要求检查" in self.log_text.get("1.0", tk.END)
        
        # 更新进度条和状态栏
        if return_code == 0:
            self.progress_var.set(100)
            if is_check_process:
                self._append_log("=== 检查完成 ===")
                self._append_log("✅ 系统环境检查通过，可以正常运行程序")
                self._set_status("系统检查完成 - 环境正常")
            else:
                self._set_status("处理完成")
                self._append_log("✅ 处理完成")
                # 如果处理成功，保存最近使用的路径
                self._save_recent_paths()
        else:
            self.progress_var.set(0)
            if is_check_process:
                self._append_log("=== 检查完成 ===")
                self._append_log("❌ 系统环境检查发现问题，请解决上述问题后重试")
                self._set_status("系统检查失败 - 请修复问题")
            else:
                self._set_status("处理失败")
                self._append_log(f"❌ 进程退出，返回码: {return_code}")

    def _on_stop(self):
        if self.process is None:
            return
        try:
            self.process.terminate()
        except Exception:
            try:
                self.process.kill()
            except Exception:
                pass
        self._append_log("⚠️ 已请求停止进程…")

    def _on_close(self):
        if self.process is not None:
            if not messagebox.askyesno("退出", "任务仍在运行，确定要退出并终止进程吗？"):
                return
            try:
                self.process.terminate()
            except Exception:
                try:
                    self.process.kill()
                except Exception:
                    pass
        self.destroy()


    def _create_menu(self):
        """创建主菜单"""
        menubar = tk.Menu(self)
        self.config(menu=menubar)
        
        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="选择输入文件夹", command=self._choose_input_dir)
        file_menu.add_command(label="选择输入文件", command=self._choose_input_file)
        file_menu.add_command(label="选择输出目录", command=self._choose_output_dir)
        file_menu.add_separator()
        file_menu.add_command(label="清空历史记录", command=self._clear_recent_paths)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self._on_close)
        
        # 操作菜单
        action_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="操作", menu=action_menu)
        action_menu.add_command(label="环境检查", command=self._on_check)
        action_menu.add_command(label="开始处理", command=self._on_run)
        action_menu.add_command(label="停止处理", command=self._on_stop)
        action_menu.add_separator()
        action_menu.add_command(label="清空日志", command=self._clear_log)
        action_menu.add_command(label="保存日志", command=self._save_log)
        
        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="使用帮助", command=self._show_help)
        help_menu.add_command(label="关于", command=self._show_about)
    
    def _on_threads_changed(self):
        """当UI中的线程数被调整时，立即应用到环境和当前进程，并更新标题与日志。"""
        try:
            val = int(self.numexpr_threads_var.get())
            if val < 1:
                val = 1
            if val > self.numexpr_max_selectable:
                val = self.numexpr_max_selectable
            # 写环境变量，供子进程继承
            os.environ["NUMEXPR_MAX_THREADS"] = str(val)
            os.environ["NUMEXPR_NUM_THREADS"] = str(val)
            # 应用到当前进程
            try:
                import numexpr as ne
                ne.set_num_threads(val)
            except Exception:
                pass
            # 更新标题显示
            try:
                base = "文档和邮件智能化翻译总结系统"
                self.title_label.configure(text=f"{base}  (NumExpr: {val} 线程)")
            except Exception:
                pass
            # 打日志
            self._append_log(f"NumExpr 线程数已设置为: {val}")
        except Exception as e:
            try:
                self._append_log(f"设置线程数失败: {e}")
            except Exception:
                pass

    def _apply_theme(self):
        """应用主题"""
        theme = self.current_theme.get()
        if theme == "light":
            # 浅色主题
            self.style.configure("TFrame", background="#f0f0f0")
            self.style.configure("TLabel", background="#f0f0f0")
            self.style.configure("TLabelframe", background="#f0f0f0")
            self.style.configure("TLabelframe.Label", background="#f0f0f0")
            self.style.configure("TButton", background="#e0e0e0")
            self.style.configure("Accent.TButton", background="#0078d7", foreground="white")
            self.style.configure("Horizontal.TProgressbar", background="#0078d7")
            self.configure(bg="#f0f0f0")
            
            # 只有在log_text已初始化后才配置它
            if hasattr(self, 'log_text'):
                self.log_text.configure(bg="#ffffff", fg="#000000")
                
                # 更新日志标签颜色
                self.log_text.tag_configure("info", foreground="#000000")
                self.log_text.tag_configure("success", foreground="#008800")
                self.log_text.tag_configure("error", foreground="#cc0000")
                self.log_text.tag_configure("warning", foreground="#cc6600")
                self.log_text.tag_configure("progress", foreground="#0066CC", font=("Consolas", 10, "bold"))
                # 环境检查标题使用特殊样式
                self.log_text.tag_configure("check_title", foreground="#000000", background="#e0e0e0", 
                                           font=("Consolas", 10, "bold"), relief=tk.RAISED, borderwidth=1)
        else:
            # 深色主题
            self.style.configure("TFrame", background="#2d2d2d")
            self.style.configure("TLabel", background="#2d2d2d", foreground="#ffffff")
            self.style.configure("TLabelframe", background="#2d2d2d")
            self.style.configure("TLabelframe.Label", background="#2d2d2d", foreground="#ffffff")
            self.style.configure("TButton", background="#3d3d3d")
            self.style.configure("Accent.TButton", background="#0078d7", foreground="white")
            self.style.configure("Horizontal.TProgressbar", background="#00a5ff")
            self.configure(bg="#2d2d2d")
            
            # 只有在log_text已初始化后才配置它
            if hasattr(self, 'log_text'):
                self.log_text.configure(bg="#1e1e1e", fg="#ffffff")
                
                # 更新日志标签颜色
                self.log_text.tag_configure("info", foreground="#ffffff")
                self.log_text.tag_configure("success", foreground="#00cc00")
                self.log_text.tag_configure("error", foreground="#ff5555")
                self.log_text.tag_configure("warning", foreground="#ffaa33")
                self.log_text.tag_configure("progress", foreground="#33ccff", font=("Consolas", 10, "bold"))
                # 环境检查标题使用特殊样式
                self.log_text.tag_configure("check_title", foreground="#ffffff", background="#444444", 
                                           font=("Consolas", 10, "bold"), relief=tk.RAISED, borderwidth=1)
    
    def _load_recent_paths(self):
        """加载最近使用的路径"""
        config_path = Path.home() / ".eml_processor_config.json"
        if config_path.exists():
            try:
                with open(config_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except:
                pass
        return {"input": [], "output": []}
    
    def _save_recent_paths(self):
        """保存最近使用的路径"""
        input_path = self.input_var.get().strip()
        output_path = self.output_var.get().strip()
        
        if input_path:
            if input_path in self.recent_paths["input"]:
                self.recent_paths["input"].remove(input_path)
            self.recent_paths["input"].insert(0, input_path)
            self.recent_paths["input"] = self.recent_paths["input"][:10]  # 最多保存10条
            
        if output_path:
            if output_path in self.recent_paths["output"]:
                self.recent_paths["output"].remove(output_path)
            self.recent_paths["output"].insert(0, output_path)
            self.recent_paths["output"] = self.recent_paths["output"][:10]  # 最多保存10条
        
        # 更新下拉框值
        self.input_entry["values"] = self.recent_paths["input"]
        self.output_entry["values"] = self.recent_paths["output"]
        
        # 保存到配置文件
        config_path = Path.home() / ".eml_processor_config.json"
        try:
            with open(config_path, "w", encoding="utf-8") as f:
                json.dump(self.recent_paths, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置失败: {e}")
    
    def _clear_recent_paths(self):
        """清空历史记录"""
        if messagebox.askyesno("确认", "确定要清空所有历史记录吗？"):
            self.recent_paths = {"input": [], "output": []}
            self.input_entry["values"] = []
            self.output_entry["values"] = []
            # 保存空配置
            config_path = Path.home() / ".eml_processor_config.json"
            try:
                with open(config_path, "w", encoding="utf-8") as f:
                    json.dump(self.recent_paths, f)
            except:
                pass
    
    def _clear_log(self):
        """清空日志"""
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state=tk.DISABLED)
    
    def _save_log(self):
        """保存日志到文件"""
        file_path = filedialog.asksaveasfilename(
            title="保存日志",
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")]
        )
        if file_path:
            try:
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write(self.log_text.get(1.0, tk.END))
                messagebox.showinfo("成功", f"日志已保存到: {file_path}")
            except Exception as e:
                messagebox.showerror("错误", f"保存日志失败: {e}")
    
    def _show_help(self):
        """显示帮助信息"""
        help_text = """
文档和邮件智能化翻译总结系统 - 使用帮助

基本操作：
1. 选择处理模式：文档处理或邮件处理
2. 设置输入路径：可以是文件夹或单个文件
3. 设置输出目录（可选）
4. 点击"开始处理"按钮开始处理

文档处理模式：
- 支持PDF、DOCX、PPTX等格式
- 输入必须是包含文档的文件夹

邮件处理模式：
- 支持EML、PST格式
- 输入可以是邮件文件夹或单个邮件文件

快捷键：
- F1: 显示帮助
- F5: 开始处理
- ESC: 停止处理

其他功能：
- 环境检查：检查系统环境是否满足运行要求
- 强制重新处理：忽略已处理标记，重新处理所有文件
- 主题切换：可在浅色和深色主题之间切换
- 历史记录：自动记住最近使用的输入和输出路径
        """
        help_window = tk.Toplevel(self)
        help_window.title("使用帮助")
        help_window.geometry("600x500")
        help_window.minsize(500, 400)
        help_window.transient(self)  # 设置为主窗口的子窗口
        help_window.grab_set()  # 模态窗口
        
        help_frame = ttk.Frame(help_window, padding=10)
        help_frame.pack(fill=tk.BOTH, expand=True)
        
        help_text_widget = tk.Text(help_frame, wrap=tk.WORD)
        help_text_widget.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        help_text_widget.insert(tk.END, help_text)
        help_text_widget.configure(state=tk.DISABLED)
        
        scrollbar = ttk.Scrollbar(help_frame, command=help_text_widget.yview)
        scrollbar.pack(fill=tk.Y, side=tk.RIGHT)
        help_text_widget.configure(yscrollcommand=scrollbar.set)
        
        btn_frame = ttk.Frame(help_window, padding=10)
        btn_frame.pack(fill=tk.X)
        ttk.Button(btn_frame, text="关闭", command=help_window.destroy).pack(side=tk.RIGHT)
        
        # 文档链接按钮
        ttk.Button(btn_frame, text="查看详细文档", 
                  command=lambda: webbrowser.open("https://github.com/user/repo/wiki")).pack(side=tk.LEFT)
    
    def _show_about(self):
        """显示关于信息"""
        about_text = """
文档和邮件智能化翻译总结系统

版本: 1.0.0

功能特性:
- 纯文本文档处理 (PDF, DOCX, PPTX)
- 智能邮件处理 (EML, PST) - 自动格式识别
- 智能翻译和摘要生成
- 结构化输出 (Excel报表 + 用户文件夹)
- OCR 文字识别支持
- 已处理文件智能跳过，避免重复处理
- 支持在现有报表上继续叠加新记录
- 实时处理统计和进度显示

© 2023 版权所有
        """
        messagebox.showinfo("关于", about_text)


if __name__ == "__main__":
    app = App()
    app.mainloop()
