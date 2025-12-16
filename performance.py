#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
性能监控模块
提供性能监控和统计功能
"""

import time
import psutil
import logging
from typing import Dict, Any, Optional, List
from dataclasses import dataclass, field
from collections import defaultdict, deque
import threading

@dataclass
class PerformanceMetrics:
    """性能指标"""
    start_time: float = field(default_factory=time.time)
    end_time: Optional[float] = None
    files_processed: int = 0
    files_failed: int = 0
    bytes_processed: int = 0
    api_calls: int = 0
    api_errors: int = 0
    memory_peak: float = 0.0
    cpu_usage: List[float] = field(default_factory=list)
    
    @property
    def duration(self) -> float:
        """处理时长（秒）"""
        end = self.end_time or time.time()
        return end - self.start_time
    
    @property
    def success_rate(self) -> float:
        """成功率"""
        total = self.files_processed + self.files_failed
        return (self.files_processed / total * 100) if total > 0 else 0.0
    
    @property
    def throughput(self) -> float:
        """处理吞吐量（文件/秒）"""
        duration = self.duration
        return self.files_processed / duration if duration > 0 else 0.0

class PerformanceMonitor:
    """性能监控器"""
    
    def __init__(self, monitor_interval: float = 1.0):
        self.monitor_interval = monitor_interval
        self.metrics = PerformanceMetrics()
        self.monitoring = False
        self.monitor_thread: Optional[threading.Thread] = None
        self.lock = threading.Lock()
        
        # 历史数据
        self.history: deque = deque(maxlen=100)
        
    def start_monitoring(self):
        """开始监控"""
        if self.monitoring:
            return
        
        self.monitoring = True
        self.monitor_thread = threading.Thread(target=self._monitor_loop, daemon=True)
        self.monitor_thread.start()
        logging.info("性能监控已启动")
    
    def stop_monitoring(self):
        """停止监控"""
        if not self.monitoring:
            return
        
        self.monitoring = False
        if self.monitor_thread:
            self.monitor_thread.join(timeout=2)
        
        self.metrics.end_time = time.time()
        logging.info("性能监控已停止")
    
    def _monitor_loop(self):
        """监控循环"""
        while self.monitoring:
            try:
                # 获取系统资源使用情况
                cpu_percent = psutil.cpu_percent()
                memory_info = psutil.virtual_memory()
                
                with self.lock:
                    self.metrics.cpu_usage.append(cpu_percent)
                    self.metrics.memory_peak = max(self.metrics.memory_peak, memory_info.used / (1024**3))  # GB
                
                time.sleep(self.monitor_interval)
            except Exception as e:
                logging.error(f"性能监控出错: {e}")
                break
    
    def record_file_processed(self, file_size: int = 0):
        """记录文件处理成功"""
        with self.lock:
            self.metrics.files_processed += 1
            self.metrics.bytes_processed += file_size
    
    def record_file_failed(self):
        """记录文件处理失败"""
        with self.lock:
            self.metrics.files_failed += 1
    
    def record_api_call(self, success: bool = True):
        """记录API调用"""
        with self.lock:
            self.metrics.api_calls += 1
            if not success:
                self.metrics.api_errors += 1
    
    def get_current_stats(self) -> Dict[str, Any]:
        """获取当前统计信息"""
        with self.lock:
            return {
                'files_processed': self.metrics.files_processed,
                'files_failed': self.metrics.files_failed,
                'success_rate': self.metrics.success_rate,
                'throughput': self.metrics.throughput,
                'duration': self.metrics.duration,
                'memory_peak_gb': self.metrics.memory_peak,
                'api_calls': self.metrics.api_calls,
                'api_errors': self.metrics.api_errors,
                'current_cpu_percent': psutil.cpu_percent(),
                'current_memory_percent': psutil.virtual_memory().percent
            }
    
    def get_summary_report(self) -> str:
        """获取性能摘要报告"""
        stats = self.get_current_stats()
        
        report = f"""
=== 性能统计报告 ===
处理时长: {stats['duration']:.2f} 秒
处理文件: {stats['files_processed']} 个
失败文件: {stats['files_failed']} 个
成功率: {stats['success_rate']:.1f}%
处理速度: {stats['throughput']:.2f} 文件/秒
内存峰值: {stats['memory_peak_gb']:.2f} GB
API调用: {stats['api_calls']} 次
API错误: {stats['api_errors']} 次
当前CPU: {stats['current_cpu_percent']:.1f}%
当前内存: {stats['current_memory_percent']:.1f}%
==================
        """
        return report.strip()
    
    def save_history(self):
        """保存历史记录"""
        if self.monitoring:
            return
        
        stats = self.get_current_stats()
        self.history.append({
            'timestamp': time.time(),
            'metrics': stats.copy()
        })

class ProgressTracker:
    """进度跟踪器"""
    
    def __init__(self, total_items: int, description: str = "处理中"):
        self.total_items = total_items
        self.current_item = 0
        self.description = description
        self.start_time = time.time()
        self.last_update_time = time.time()
        self.update_interval = 1.0  # 每秒更新一次
        
    def update(self, increment: int = 1, status: str = ""):
        """更新进度"""
        self.current_item += increment
        current_time = time.time()
        
        # 限制更新频率
        if current_time - self.last_update_time < self.update_interval:
            return
        
        self.last_update_time = current_time
        
        # 计算进度
        progress_percent = (self.current_item / self.total_items * 100) if self.total_items > 0 else 0
        elapsed_time = current_time - self.start_time
        
        # 估算剩余时间
        if self.current_item > 0:
            estimated_total_time = elapsed_time * self.total_items / self.current_item
            remaining_time = estimated_total_time - elapsed_time
        else:
            remaining_time = 0
        
        # 输出进度信息
        status_text = f" {status}" if status else ""
        print(f"\r{self.description}: {progress_percent:.1f}% ({self.current_item}/{self.total_items}){status_text}", end="", flush=True)
    
    def finish(self, status: str = "完成"):
        """完成进度跟踪"""
        elapsed_time = time.time() - self.start_time
        print(f"\n{self.description} {status}! 耗时: {elapsed_time:.2f} 秒")

# 全局性能监控器实例
performance_monitor = PerformanceMonitor()
