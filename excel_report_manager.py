#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel报表管理器
支持实时更新Excel报表，每处理一份文档或邮件时立即更新
支持已处理文件检查和跳过功能
"""

import os
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from pathlib import Path
import logging

class ExcelReportManager:
    """Excel报表管理器"""
    
    def __init__(self, output_dir, report_type="documents", force_reprocess=False):
        """
        初始化报表管理器
        
        Args:
            output_dir: 输出目录
            report_type: 报表类型 ("documents" 或 "emails")
            force_reprocess: 是否强制重新处理所有文件
        """
        self.output_dir = Path(output_dir)
        self.report_type = report_type
        self.force_reprocess = force_reprocess
        # 将报表放在 _output 同级目录
        parent_dir = self.output_dir.parent
        folder_name = self.output_dir.name
        # 报表文件名：<输出文件夹名>_<类型>_处理汇总表.xlsx
        type_cn = '文档' if report_type == 'documents' else '邮件'
        self.excel_path = parent_dir / f"{folder_name}_{type_cn}_处理汇总表.xlsx"
        self.data = []
        self.processed_files = set()  # 已处理文件集合
        
        # 确保输出目录存在
        self.output_dir.mkdir(parents=True, exist_ok=True)
        
        # 初始化Excel文件
        self._initialize_excel()
        
        # 加载现有数据（除非强制重新处理）
        if not force_reprocess:
            self._load_existing_data()
        else:
            print("⚠️  强制重新处理模式：将处理所有文件")
    
    def _initialize_excel(self):
        """初始化Excel文件"""
        if self.report_type == "documents":
            self._init_document_excel()
        else:
            self._init_email_excel()
    
    def _load_existing_data(self):
        """加载现有Excel数据"""
        if self.excel_path.exists():
            try:
                # 读取现有Excel文件
                df = pd.read_excel(self.excel_path)
                
                # 将DataFrame转换为字典列表
                self.data = df.to_dict('records')
                
                # 提取已处理的文件信息
                if self.report_type == "documents":
                    for record in self.data:
                        if '文档名称' in record:
                            self.processed_files.add(record['文档名称'])
                else:  # emails
                    for record in self.data:
                        # 邮件处理记录可能包含多个标识符
                        if '主题' in record and '发件人' in record and '日期' in record:
                            # 使用主题+发件人+日期作为唯一标识
                            identifier = f"{record['主题']}_{record['发件人']}_{record['日期']}"
                            self.processed_files.add(identifier)
                
                print(f"[OK] 已加载现有报表数据: {len(self.data)} 条记录")
                print(f"[OK] 已识别已处理文件: {len(self.processed_files)} 个")
                
            except Exception as e:
                print(f"警告: 加载现有报表数据失败: {e}")
                self.data = []
                self.processed_files = set()
        else:
            print("[OK] 创建新的报表文件")
    
    def is_file_processed(self, file_info):
        """
        检查文件是否已处理
        
        Args:
            file_info: 文件信息字典
                - 文档模式: {'original_name': '文件名'}
                - 邮件模式: {'Subject': '主题', 'From': '发件人', 'Date': '日期'}
        
        Returns:
            bool: 是否已处理
        """
        if self.report_type == "documents":
            original_name = file_info.get('original_name', '')
            return original_name in self.processed_files
        else:  # emails
            subject = file_info.get('Subject', '')
            sender = file_info.get('From', '')
            date = file_info.get('Date', '')
            identifier = f"{subject}_{sender}_{date}"
            return identifier in self.processed_files
    
    def mark_file_as_processed(self, file_info):
        """
        标记文件为已处理
        
        Args:
            file_info: 文件信息字典
        """
        if self.report_type == "documents":
            original_name = file_info.get('original_name', '')
            self.processed_files.add(original_name)
        else:  # emails
            subject = file_info.get('Subject', '')
            sender = file_info.get('From', '')
            date = file_info.get('Date', '')
            identifier = f"{subject}_{sender}_{date}"
            self.processed_files.add(identifier)
    
    def get_processed_count(self):
        """获取已处理文件数量"""
        return len(self.processed_files)
    
    def get_total_count(self):
        """获取总记录数量"""
        return len(self.data)
    
    def get_skipped_count(self):
        """获取跳过的文件数量"""
        return len(self.processed_files) - len([r for r in self.data if self._is_record_in_current_session(r)])
    
    def _is_record_in_current_session(self, record):
        """检查记录是否在当前会话中处理"""
        # 这里可以根据需要实现更复杂的逻辑
        # 目前简单返回True，表示所有记录都算在当前会话中
        return True
    
    def _init_document_excel(self):
        """初始化文档处理Excel文件"""
        if not self.excel_path.exists():
            # 创建新的工作簿
            wb = Workbook()
            ws = wb.active
            ws.title = "文档列表"
            
            # 设置表头
            headers = ['序号', '文档名称', '文档中文名称', '文档原文链接', '文档翻译链接', '文档总结链接', '原始文件链接']
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)
            
            # 设置列宽
            column_widths = {
                'A': 8,   # 序号
                'B': 40,  # 文档名称
                'C': 40,  # 文档中文名称
                'D': 15,  # 文档原文链接
                'E': 15,  # 文档翻译链接
                'F': 15,  # 文档总结链接
                'G': 18   # 原始文件链接
            }
            
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width
            
            wb.save(self.excel_path)
            print(f"[OK] 创建文档处理汇总表: {self.excel_path}")
    
    def _init_email_excel(self):
        """初始化邮件处理Excel文件"""
        if not self.excel_path.exists():
            # 创建新的工作簿
            wb = Workbook()
            ws = wb.active
            ws.title = "邮件列表"
            
            # 设置表头
            headers = [
                '序号', '主题', '主题翻译', '发件人', '收件人', '抄送方', '暗送方', 
                '日期', '发件人名称', 'MD文件链接', '原文链接', '翻译链接', '摘要链接', '原始邮件链接',
                '附件名称', '附件链接'
            ]
            for col, header in enumerate(headers, 1):
                ws.cell(row=1, column=col, value=header)
            
            # 设置列宽
            column_widths = {
                'A': 8,   # 序号
                'B': 30,  # 主题
                'C': 30,  # 主题翻译
                'D': 25,  # 发件人
                'E': 25,  # 收件人
                'F': 25,  # 抄送方
                'G': 25,  # 暗送方
                'H': 20,  # 日期
                'I': 15,  # 发件人名称
                'J': 15,  # MD文件链接
                'K': 15,  # 原文链接
                'L': 15,  # 翻译链接
                'M': 15,  # 摘要链接
                'N': 15,  # 原始邮件链接
                'O': 40,  # 附件名称
                'P': 15   # 附件链接
            }
            
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width
            
            wb.save(self.excel_path)
            print(f"[OK] 创建邮件处理汇总表: {self.excel_path}")
    
    def add_document_record(self, record_data):
        """
        添加文档处理记录
        
        Args:
            record_data: 文档记录数据字典
        """
        try:
            # 添加序号
            record_data['序号'] = len(self.data) + 1
            
            # 添加超链接
            # Excel 位于 _output 同级目录，因此需要加上 output 目录名作为前缀
            output_folder_name = self.output_dir.name
            prefix = f"{output_folder_name}/"
            def _posix(p):
                return (p or "").replace('\\\\', '/').replace('\\', '/')
            
            # 修复Excel链接格式 - 直接字符串拼接，避免使用CONCATENATE函数
            record_data['文档原文链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["md_path"])}", "📄 查看原文")'
            record_data['文档翻译链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["md_translation_path"])}", "🌐 查看翻译")'
            record_data['文档总结链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["md_summary_path"])}", "📋 查看总结")'
            # 兼容两种字段名：original_path 和 original_file_path
            # 注意：原始文件路径已经是相对于Excel的路径，不需要加prefix
            original_file = record_data.get('original_file_path') or record_data.get('original_path')
            if original_file:
                record_data['原始文件链接'] = f'=HYPERLINK("{_posix(original_file)}", "📦 打开原文件")'
            else:
                record_data['原始文件链接'] = ''
            
            # 重命名字段
            formatted_record = {
                '序号': record_data['序号'],
                '文档名称': record_data['original_name'],
                '文档中文名称': record_data.get('chinese_name', record_data['original_name']),  # 如果chinese_name不存在，使用original_name
                '文档原文链接': record_data['文档原文链接'],
                '文档翻译链接': record_data['文档翻译链接'],
                '文档总结链接': record_data['文档总结链接'],
                '原始文件链接': record_data['原始文件链接']
            }
            
            self.data.append(formatted_record)
            self._update_excel()
            
            print(f"[OK] 已更新文档记录: {record_data['original_name']}")
            return True
            
        except Exception as e:
            logging.error(f"添加文档记录失败: {e}")
            return False
    
    def add_email_record(self, record_data):
        """
        添加邮件处理记录
        
        Args:
            record_data: 邮件记录数据字典
        """
        try:
            # 添加序号
            record_data['序号'] = len(self.data) + 1
            
            # 添加超链接
            # Excel 位于 _output 同级目录，因此需要加上 output 目录名作为前缀
            output_folder_name = self.output_dir.name
            prefix = f"{output_folder_name}/"
            def _posix(p):
                return (p or "").replace('\\\\', '/').replace('\\', '/')
            
            # 修复Excel链接格式 - 直接字符串拼接，避免使用CONCATENATE函数
            record_data['MD文件链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["MD_File_Path"])}", "📄 查看邮件详情")'
            record_data['原文链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["Original_File_Path"])}", "📝 查看原文")'
            record_data['翻译链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["Translation_File_Path"])}", "🌐 查看翻译")'
            record_data['摘要链接'] = f'=HYPERLINK("{prefix}{_posix(record_data["Summary_File_Path"])}", "📋 查看摘要")'
            # 注意：原始EML文件路径已经是相对于Excel的路径，不需要加prefix
            if record_data.get('Original_EML_Path'):
                record_data['原始邮件链接'] = f'=HYPERLINK("{_posix(record_data["Original_EML_Path"])}", "✉️ 打开EML原件")'
            else:
                record_data['原始邮件链接'] = ''
            attachments_dir = record_data.get("Attachments_Dir") or ""
            record_data['附件链接'] = f'=HYPERLINK("{_posix(prefix + attachments_dir)}", "📎 打开附件")'
            
            # 处理附件名称
            attachments = record_data.get('Attachments', [])
            record_data['附件名称'] = "\n".join(attachments) if attachments else "无附件"
            
            # 生成分类型附件链接列（每种类型各占一列，单元格内多附件换行）
            def _format_links(items, key):
                if not items:
                    return "无处理附件"
                rows = []
                for info in items:
                    name = info.get('name', '未知附件')
                    rel = info.get(key)
                    if rel:
                        rows.append(f'{name}: =HYPERLINK("{prefix}{_posix(rel)}", "打开")')
                return "\n".join(rows) if rows else "无处理结果"

            attachment_results = record_data.get('Attachment_Results', [])
            record_data['附件原文链接'] = _format_links(attachment_results, 'md_path')
            record_data['附件翻译链接'] = _format_links(attachment_results, 'md_translation_path')
            record_data['附件摘要链接'] = _format_links(attachment_results, 'md_summary_path')
            
            # 重命名字段
            formatted_record = {
                '序号': record_data['序号'],
                '主题': record_data['Subject'],
                '主题翻译': record_data['Subject_Translation'],
                '发件人': record_data['From'],
                '收件人': record_data['To'],
                '抄送方': record_data['Cc'],
                '暗送方': record_data['Bcc'],
                '日期': record_data['Date'],
                '发件人名称': record_data['Sender_Name'],
                'MD文件链接': record_data['MD文件链接'],
                '原文链接': record_data['原文链接'],
                '翻译链接': record_data['翻译链接'],
                '摘要链接': record_data['摘要链接'],
                '原始邮件链接': record_data['原始邮件链接'],
                '附件名称': record_data['附件名称'],
                '附件链接': record_data['附件链接'],
                '附件处理链接': record_data.get('附件处理链接', '无处理附件'),
                'Attachment_Results': record_data.get('Attachment_Results', [])
            }
            
            self.data.append(formatted_record)
            self._update_excel()
            
            print(f"[OK] 已更新邮件记录: {record_data['Subject']}")
            return True
            
        except Exception as e:
            logging.error(f"添加邮件记录失败: {e}")
            return False
    
    def _update_excel(self):
        """更新Excel文件"""
        try:
            from openpyxl import Workbook
            from openpyxl.utils import get_column_letter
            
            # 创建工作簿
            wb = Workbook()
            ws = wb.active
            ws.title = '文档列表' if self.report_type == "documents" else '邮件列表'
            
            if self.report_type == "documents":
                # 文档表头
                headers = ['序号', '文档名称', '文档中文名称', '文档原文链接', '文档翻译链接', '文档总结链接', '原始文件链接']
                for col, header in enumerate(headers, 1):
                    ws.cell(row=1, column=col, value=header)
                
                # 写入数据
                for row_idx, record in enumerate(self.data, 2):
                    ws.cell(row=row_idx, column=1, value=record.get('序号', ''))
                    ws.cell(row=row_idx, column=2, value=record.get('文档名称', ''))
                    ws.cell(row=row_idx, column=3, value=record.get('文档中文名称', ''))
                    
                    # 写入超链接公式
                    link_cols = [
                        ('文档原文链接', 4),
                        ('文档翻译链接', 5),
                        ('文档总结链接', 6),
                        ('原始文件链接', 7)
                    ]
                    
                    for link_name, col_num in link_cols:
                        if link_name in record and record[link_name]:
                            # 直接写入公式，保留等号
                            formula = record[link_name]
                            # 使用formula参数确保Excel识别为公式
                            ws.cell(row=row_idx, column=col_num).value = formula
                
                # 设置列宽
                column_widths = {
                    'A': 8,   # 序号
                    'B': 40,  # 文档名称
                    'C': 40,  # 文档中文名称
                    'D': 15,  # 文档原文链接
                    'E': 15,  # 文档翻译链接
                    'F': 15,  # 文档总结链接
                    'G': 18   # 原始文件链接
                }
            else:
                # 邮件表头（动态添加每个附件的三列）
                headers_base = [
                    '序号', '主题', '主题翻译', '发件人', '收件人', '抄送方', '暗送方', 
                    '日期', '发件人名称', 'MD文件链接', '原文链接', '翻译链接', '摘要链接', '原始邮件链接',
                    '附件名称', '附件链接'
                ]
                # 计算最大附件数
                max_attachments = 0
                for rec in self.data:
                    # 无法直接取 Attachment_Results，这里依据文本列无法准确判断，保守取0
                    pass
                # 退一步：根据当前添加记录的三列文本长度推断最大附件数不可靠，改为从record中取可选缓存字段
                # 若 record 中存在 'Attachment_Results'（添加邮件记录时可传入），则用其长度
                for rec in self.data:
                    items = rec.get('Attachment_Results') if isinstance(rec, dict) else None
                    if isinstance(items, list):
                        max_attachments = max(max_attachments, len(items))

                headers_dynamic = []
                for i in range(max_attachments):
                    idx = i + 1
                    headers_dynamic += [f'附件{idx}-原文', f'附件{idx}-翻译', f'附件{idx}-摘要']

                headers = headers_base + headers_dynamic
                for col, header in enumerate(headers, 1):
                    ws.cell(row=1, column=col, value=header)
                
                # 写入数据
                for row_idx, record in enumerate(self.data, 2):
                    # 本方法中需要prefix/_posix用于构造动态链接
                    output_folder_name = self.output_dir.name
                    prefix = f"{output_folder_name}/"
                    def _posix(p):
                        return (p or "").replace('\\\\', '/').replace('\\', '/')

                    ws.cell(row=row_idx, column=1, value=record.get('序号', ''))
                    ws.cell(row=row_idx, column=2, value=record.get('主题', ''))
                    ws.cell(row=row_idx, column=3, value=record.get('主题翻译', ''))
                    ws.cell(row=row_idx, column=4, value=record.get('发件人', ''))
                    ws.cell(row=row_idx, column=5, value=record.get('收件人', ''))
                    ws.cell(row=row_idx, column=6, value=record.get('抄送方', ''))
                    ws.cell(row=row_idx, column=7, value=record.get('暗送方', ''))
                    ws.cell(row=row_idx, column=8, value=record.get('日期', ''))
                    ws.cell(row=row_idx, column=9, value=record.get('发件人名称', ''))
                    
                    # 写入超链接公式
                    link_cols = [
                        ('MD文件链接', 10),
                        ('原文链接', 11),
                        ('翻译链接', 12),
                        ('摘要链接', 13),
                        ('原始邮件链接', 14),
                        ('附件链接', 16)
                    ]
                    
                    for link_name, col_num in link_cols:
                        if link_name in record and record[link_name]:
                            # 直接写入公式，保留等号
                            formula = record[link_name]
                            # 使用formula参数确保Excel识别为公式
                            ws.cell(row=row_idx, column=col_num).value = formula
                    
                    ws.cell(row=row_idx, column=15, value=record.get('附件名称', ''))
                    # 动态写入每个附件的三列，从第17列开始
                    # 获取本条记录的 Attachment_Results 原始结构（若有）
                    att_items = record.get('Attachment_Results', [])
                    start_col = 17
                    for i, item in enumerate(att_items or []):
                        v1 = f"=HYPERLINK(\"{prefix}{_posix(item.get('md_path',''))}\", \"打开原文\")" if item.get('md_path') else ""
                        v2 = f"=HYPERLINK(\"{prefix}{_posix(item.get('md_translation_path',''))}\", \"打开翻译\")" if item.get('md_translation_path') else ""
                        v3 = f"=HYPERLINK(\"{prefix}{_posix(item.get('md_summary_path',''))}\", \"打开摘要\")" if item.get('md_summary_path') else ""
                        ws.cell(row=row_idx, column=start_col + i*3 + 0, value=v1)
                        ws.cell(row=row_idx, column=start_col + i*3 + 1, value=v2)
                        ws.cell(row=row_idx, column=start_col + i*3 + 2, value=v3)
                
                # 设置列宽
                column_widths = {
                    'A': 8,   # 序号
                    'B': 30,  # 主题
                    'C': 30,  # 主题翻译
                    'D': 25,  # 发件人
                    'E': 25,  # 收件人
                    'F': 25,  # 抄送方
                    'G': 25,  # 暗送方
                    'H': 20,  # 日期
                    'I': 15,  # 发件人名称
                    'J': 15,  # MD文件链接
                    'K': 15,  # 原文链接
                    'L': 15,  # 翻译链接
                    'M': 15,  # 摘要链接
                    'N': 15,  # 原始邮件链接
                    'O': 40,  # 附件名称
                    'P': 15   # 附件链接
                }
                # 根据动态附件列扩展列宽设置
                # 计算最大附件数，同上
                max_attachments = 0
                for rec in self.data:
                    items = rec.get('Attachment_Results') if isinstance(rec, dict) else None
                    if isinstance(items, list):
                        max_attachments = max(max_attachments, len(items))
                # 从Q列开始（17列 -> Q），每个附件3列
                base_ord = ord('Q')
                for i in range(max_attachments*3):
                    col_letter = chr(base_ord + i)
                    column_widths[col_letter] = 30
            
            # 设置列宽
            for col_letter, width in column_widths.items():
                ws.column_dimensions[col_letter].width = width
            
            # 保存文件
            wb.save(self.excel_path)
            
        except Exception as e:
            logging.error(f"更新Excel文件失败: {e}")
    
    def get_excel_path(self):
        """获取Excel文件路径"""
        return str(self.excel_path)
    
    def get_record_count(self):
        """获取记录数量"""
        return len(self.data)
    
    def finalize(self):
        """完成处理，显示最终统计"""
        print(f"\n📊 处理完成统计:")
        print(f"   - 总处理数量: {len(self.data)}")
        print(f"   - Excel报表: {self.excel_path}")
        print(f"   - 报表类型: {'文档处理' if self.report_type == 'documents' else '邮件处理'}")