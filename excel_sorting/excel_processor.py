import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import re
import json
import requests
from collections import defaultdict
from typing import Optional, Dict, Any, List

class ExcelProcessor:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Excel智能处理工具")
        self.root.geometry("500x400")
        
        self.file_path: str = ""
        self.df: Optional[pd.DataFrame] = None
        self.selected_sheet = None
        self.api_key = ""  # AI API密钥
        self.api_model = "deepseek-chat"  # 默认使用DeepSeek
        
        self.create_widgets()
    
    def create_widgets(self):
        # 标题
        title_label = tk.Label(self.root, text="Excel智能处理工具", font=("Arial", 16))
        title_label.pack(pady=20)
        
        # 选择文件按钮
        select_btn = tk.Button(self.root, text="选择Excel文件", command=self.select_file, 
                              bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=10)
        select_btn.pack(pady=10)
        
        # 文件路径显示
        self.path_label = tk.Label(self.root, text="未选择文件", wraplength=400, 
                                  font=("Arial", 10), fg="gray")
        self.path_label.pack(pady=10)
        
        # 文件信息显示框
        self.info_frame = tk.Frame(self.root)
        self.info_frame.pack(pady=10, fill=tk.BOTH, expand=True)
        
        self.info_text = tk.Text(self.info_frame, height=8, width=60)
        scrollbar = tk.Scrollbar(self.info_frame, orient="vertical", command=self.info_text.yview)
        self.info_text.configure(yscrollcommand=scrollbar.set)
        
        self.info_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 按钮框架
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)
        
        # 智能分析按钮
        self.process_btn = tk.Button(button_frame, text="智能分析", command=self.process_excel, 
                                    bg="#2196F3", fg="white", font=("Arial", 12), 
                                    padx=20, pady=10, state=tk.DISABLED)
        self.process_btn.pack(side=tk.LEFT, padx=5)
        
        # 数据整合按钮
        self.consolidate_btn = tk.Button(button_frame, text="数据整合", command=self.consolidate_data, 
                                        bg="#FF9800", fg="white", font=("Arial", 12), 
                                        padx=20, pady=10, state=tk.DISABLED)
        self.consolidate_btn.pack(side=tk.LEFT, padx=5)
        
        # 数据合并按钮（新增）
        self.merge_btn = tk.Button(button_frame, text="数据合并", command=self.merge_data, 
                                  bg="#9C27B0", fg="white", font=("Arial", 12), 
                                  padx=20, pady=10, state=tk.DISABLED)
        self.merge_btn.pack(side=tk.LEFT, padx=5)
    
    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[
                ("Excel文件", "*.xlsx *.xls"),
                ("所有文件", "*.*")
            ]
        )
        
        if file_path:
            self.file_path = file_path
            self.path_label.config(text=f"已选择: {os.path.basename(file_path)}", fg="black")
            
            # 显示文件基本信息
            self.show_file_info()
            
            # 启用处理按钮
            self.process_btn.config(state=tk.NORMAL)
            self.consolidate_btn.config(state=tk.NORMAL)
            self.merge_btn.config(state=tk.NORMAL)
    
    def show_file_info(self):
        try:
            # 添加类型检查
            if not self.file_path:
                raise ValueError("未选择文件")
                
            # 获取文件大小
            file_size = os.path.getsize(self.file_path)
            size_mb = round(file_size / (1024 * 1024), 2)
            
            # 读取Excel文件的基本信息
            excel_file = pd.ExcelFile(self.file_path)
            sheet_names = excel_file.sheet_names
            
            info = f"文件信息:\n"
            info += f"文件名: {os.path.basename(self.file_path)}\n"
            info += f"文件大小: {size_mb} MB\n"
            info += f"工作表数量: {len(sheet_names)}\n"
            info += f"工作表名称: {', '.join(sheet_names)}\n\n"
            
            # 显示第一个工作表的前几行作为预览
            self.selected_sheet = sheet_names[0]
            self.df = pd.read_excel(self.file_path, sheet_name=self.selected_sheet)
            info += f"第一个工作表 '{self.selected_sheet}' 预览:\n"
            if self.df is not None:
                info += str(self.df.head()) + "\n"
            else:
                info += "无法加载数据预览\n"
            
            self.info_text.delete(1.0, tk.END)
            self.info_text.insert(tk.END, info)
            
        except Exception as e:
            messagebox.showerror("错误", f"读取文件信息失败: {str(e)}")
    
    def process_excel(self):
        if self.df is not None:
            # 这里可以添加智能处理逻辑
            analysis_result = self.analyze_data()
            
            # 显示分析结果
            result_window = tk.Toplevel(self.root)
            result_window.title("数据分析结果")
            result_window.geometry("600x400")
            
            result_text = tk.Text(result_window, wrap=tk.WORD)
            scrollbar = tk.Scrollbar(result_window, orient="vertical", command=result_text.yview)
            result_text.configure(yscrollcommand=scrollbar.set)
            
            result_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            result_text.insert(tk.END, analysis_result)
    
    def analyze_data(self):
        if self.df is None:
            return "没有数据可分析"
        
        result = "智能分析结果:\n"
        result += "=" * 50 + "\n\n"
        
        # 基本统计信息
        result += "1. 数据概览:\n"
        result += f"   行数: {len(self.df)}\n"
        result += f"   列数: {len(self.df.columns)}\n"
        result += f"   列名: {list(self.df.columns)}\n\n"
        
        # 数据类型
        result += "2. 数据类型:\n"
        for col in self.df.columns:
            result += f"   {col}: {self.df[col].dtype}\n"
        result += "\n"
        
        # 缺失值分析
        result += "3. 缺失值分析:\n"
        missing_data = self.df.isnull().sum()
        for col, missing_count in missing_data.items():
            if missing_count > 0:
                percentage = (missing_count / len(self.df)) * 100
                result += f"   {col}: {missing_count} ({percentage:.2f}%)\n"
        if missing_data.sum() == 0:
            result += "   没有缺失值\n"
        result += "\n"
        
        # 数值列统计
        numeric_columns = self.df.select_dtypes(include=['number']).columns
        if len(numeric_columns) > 0:
            result += "4. 数值列统计:\n"
            result += str(self.df[numeric_columns].describe()) + "\n\n"
        
        # 重复行检查
        duplicate_rows = self.df.duplicated().sum()
        result += "5. 重复行检查:\n"
        result += f"   发现 {duplicate_rows} 个重复行\n\n"
        
        # 建议
        result += "6. 智能建议:\n"
        if duplicate_rows > 0:
            result += "   - 建议处理重复行数据\n"
        if missing_data.sum() > 0:
            result += "   - 建议处理缺失值\n"
        if len(numeric_columns) > 0:
            result += "   - 可以进行数值分析和可视化\n"
        result += "   - 可以根据业务需求进行数据清洗和转换\n"
        
        return result
    
    def consolidate_data(self):
        """新增功能：列选择和数据整合"""
        if self.df is None or self.file_path == "":
            messagebox.showwarning("警告", "请先选择一个Excel文件")
            return
            
        # 创建AI设置窗口
        ai_window = tk.Toplevel(self.root)
        ai_window.title("AI整合设置")
        ai_window.geometry("450x350")
        
        # AI模型选择（仅DeepSeek）
        model_frame = tk.Frame(ai_window)
        model_frame.pack(pady=10, padx=20, anchor="w")
        
        tk.Label(model_frame, text="选择AI模型:", font=("Arial", 12)).pack(anchor="w")
        model_var = tk.StringVar(value=self.api_model)
        model_combo = ttk.Combobox(model_frame, textvariable=model_var, 
                                  values=["deepseek-chat"], 
                                  state="readonly", width=25)
        model_combo.pack(pady=5)
        
        # API密钥输入
        api_frame = tk.Frame(ai_window)
        api_frame.pack(pady=10, padx=20, anchor="w")
        
        tk.Label(api_frame, text="DeepSeek API密钥:", font=("Arial", 12)).pack(anchor="w")
        api_entry = tk.Entry(api_frame, width=35, show="*")
        api_entry.pack(pady=5)
        api_entry.insert(0, self.api_key)
        
        # 说明文本
        info_frame = tk.Frame(ai_window)
        info_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        tk.Label(info_frame, text="说明:", font=("Arial", 10, "bold")).pack(anchor="w")
        info_text = tk.Text(info_frame, height=8, width=50)
        info_text.pack(fill="both", expand=True)
        info_text.insert(tk.END, "1. 选择DeepSeek模型和输入API密钥后点击确定\n"
                         "2. 在接下来的界面中选择要整合的列\n"
                         "3. 可选择使用AI智能整合（语义级分析）或传统方法\n"
                         "4. AI将智能分析相似内容并进行合并\n\n"
                         "支持的模型：\n"
                         "- DeepSeek: deepseek-chat\n\n"
                         "注意：使用AI功能需要有效的DeepSeek API密钥")
        info_text.config(state=tk.DISABLED)
        
        def save_ai_settings():
            self.api_key = api_entry.get().strip()
            self.api_model = model_var.get()
            ai_window.destroy()
            
            # 继续原来的数据整合流程
            self._continue_consolidation()
        
        # 确定按钮
        ok_btn = tk.Button(ai_window, text="确定", command=save_ai_settings, 
                          bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=5)
        ok_btn.pack(pady=10)
    
    def _continue_consolidation(self):
        """继续数据整合流程"""
        # 创建列选择窗口
        column_window = tk.Toplevel(self.root)
        column_window.title("选择要整合的列")
        column_window.geometry("450x550")
        
        # 添加说明标签
        instruction_label = tk.Label(column_window, text="请选择要进行整合分析的列:", font=("Arial", 12))
        instruction_label.pack(pady=10)
        
        # 创建列表框显示所有列
        columns_frame = tk.Frame(column_window)
        columns_frame.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)
        
        # 添加滚动条
        columns_listbox = tk.Listbox(columns_frame, selectmode=tk.MULTIPLE, exportselection=0)
        scrollbar = tk.Scrollbar(columns_frame, orient="vertical", command=columns_listbox.yview)
        columns_listbox.configure(yscrollcommand=scrollbar.set)
        
        # 添加列名到列表框
        if self.df is not None:
            for col in self.df.columns:
                columns_listbox.insert(tk.END, col)
        
        columns_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 全选/取消全选按钮
        select_frame = tk.Frame(column_window)
        select_frame.pack(pady=5)
        
        def select_all():
            columns_listbox.select_set(0, tk.END)
            
        def deselect_all():
            columns_listbox.selection_clear(0, tk.END)
            
        select_all_btn = tk.Button(select_frame, text="全选", command=select_all)
        deselect_all_btn = tk.Button(select_frame, text="取消全选", command=deselect_all)
        select_all_btn.pack(side=tk.LEFT, padx=5)
        deselect_all_btn.pack(side=tk.LEFT, padx=5)
        
        # 添加AI整合选项
        ai_option_frame = tk.Frame(column_window)
        ai_option_frame.pack(pady=10)
        
        ai_var = tk.BooleanVar()
        ai_checkbox = tk.Checkbutton(ai_option_frame, text="使用AI智能整合（语义级分析）", variable=ai_var, 
                                    font=("Arial", 10))
        ai_checkbox.pack(side=tk.LEFT)
        
        # 说明标签
        tip_label = tk.Label(column_window, text="提示：AI整合能更好地识别语义相似的内容", 
                            font=("Arial", 9), fg="gray")
        tip_label.pack()
        
        # 整合按钮
        def start_consolidation():
            selected_indices = columns_listbox.curselection()
            if not selected_indices:
                messagebox.showwarning("警告", "请至少选择一列")
                return
                
            selected_columns = [columns_listbox.get(i) for i in selected_indices]
            use_ai = ai_var.get()
            column_window.destroy()
            if use_ai:
                self.perform_ai_consolidation(selected_columns)
            else:
                self.perform_consolidation(selected_columns)
        
        consolidate_btn = tk.Button(column_window, text="开始整合", command=start_consolidation, 
                                   bg="#FF9800", fg="white", font=("Arial", 12), padx=20, pady=10)
        consolidate_btn.pack(pady=10)
    
    def merge_data(self):
        """新增功能：数据合并 - 专门用于问题表述合并"""
        if self.df is None or self.file_path == "":
            messagebox.showwarning("警告", "请先选择一个Excel文件")
            return
            
        # 创建合并方法选择窗口
        method_window = tk.Toplevel(self.root)
        method_window.title("选择合并方法")
        method_window.geometry("450x300")
        
        # 添加说明标签
        instruction_label = tk.Label(method_window, text="请选择数据合并的方法:", font=("Arial", 12))
        instruction_label.pack(pady=10)
        
        # 方法选择变量
        method_var = tk.StringVar(value="ai")
        
        # AI方法选项
        ai_frame = tk.Frame(method_window)
        ai_frame.pack(pady=10, padx=20, anchor="w", fill="x")
        
        ai_radio = tk.Radiobutton(ai_frame, text="AI智能合并（推荐）", variable=method_var, value="ai",
                                 font=("Arial", 11), indicatoron=False, width=30, bd=2, relief="raised")
        ai_radio.pack(anchor="w")
        tk.Label(ai_frame, text="使用DeepSeek AI分析语义，智能合并相似问题表述", 
                font=("Arial", 9), fg="gray").pack(anchor="w", padx=(20, 0))
        
        # 传统方法选项
        traditional_frame = tk.Frame(method_window)
        traditional_frame.pack(pady=10, padx=20, anchor="w", fill="x")
        
        traditional_radio = tk.Radiobutton(traditional_frame, text="传统方法合并", variable=method_var, value="traditional",
                                          font=("Arial", 11), indicatoron=False, width=30, bd=2, relief="raised")
        traditional_radio.pack(anchor="w")
        tk.Label(traditional_frame, text="使用正则表达式和规则进行相似内容合并", 
                font=("Arial", 9), fg="gray").pack(anchor="w", padx=(20, 0))
        
        # 说明文本
        info_frame = tk.Frame(method_window)
        info_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        tk.Label(info_frame, text="说明:", font=("Arial", 10, "bold")).pack(anchor="w")
        info_text = tk.Text(info_frame, height=6, width=50)
        info_text.pack(fill="both", expand=True)
        info_text.insert(tk.END, "AI智能合并：\n"
                         "- 使用DeepSeek AI进行语义分析\n"
                         "- 更准确地识别相似问题的不同表述\n"
                         "- 需要有效的API密钥\n\n"
                         "传统方法合并：\n"
                         "- 基于正则表达式和规则匹配\n"
                         "- 无需网络连接\n"
                         "- 适合简单文本匹配")
        info_text.config(state=tk.DISABLED)
        
        def confirm_method():
            method = method_var.get()
            method_window.destroy()
            
            if method == "ai":
                # 如果选择AI方法，继续原来的AI设置流程
                self._continue_merge_with_ai()
            else:
                # 如果选择传统方法，直接进入列选择
                self._continue_merge_traditional()
        
        # 确定按钮
        ok_btn = tk.Button(method_window, text="下一步", command=confirm_method, 
                          bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=5)
        ok_btn.pack(pady=10)
    
    def _continue_merge_with_ai(self):
        """继续AI数据合并流程（包含API设置）"""
        # 创建AI设置窗口
        ai_window = tk.Toplevel(self.root)
        ai_window.title("AI合并设置")
        ai_window.geometry("450x350")
        
        # AI模型选择（仅DeepSeek）
        model_frame = tk.Frame(ai_window)
        model_frame.pack(pady=10, padx=20, anchor="w")
        
        tk.Label(model_frame, text="选择AI模型:", font=("Arial", 12)).pack(anchor="w")
        model_var = tk.StringVar(value=self.api_model)
        model_combo = ttk.Combobox(model_frame, textvariable=model_var, 
                                  values=["deepseek-chat"], 
                                  state="readonly", width=25)
        model_combo.pack(pady=5)
        
        # API密钥输入
        api_frame = tk.Frame(ai_window)
        api_frame.pack(pady=10, padx=20, anchor="w")
        
        tk.Label(api_frame, text="DeepSeek API密钥:", font=("Arial", 12)).pack(anchor="w")
        api_entry = tk.Entry(api_frame, width=35, show="*")
        api_entry.pack(pady=5)
        api_entry.insert(0, self.api_key)
        
        # 说明文本
        info_frame = tk.Frame(ai_window)
        info_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        tk.Label(info_frame, text="说明:", font=("Arial", 10, "bold")).pack(anchor="w")
        info_text = tk.Text(info_frame, height=8, width=50)
        info_text.pack(fill="both", expand=True)
        info_text.insert(tk.END, "数据合并功能说明：\n"
                         "1. 选择需要合并的列（通常是问题列）\n"
                         "2. AI将分析列中相似问题的不同表述\n"
                         "3. 将同一问题的不同表述合并为统一表达\n"
                         "4. 生成新的Excel文件，文件名添加\"合并\"字样\n\n"
                         "例如：\n"
                         "- \"怎么退款？\"\n"
                         "- \"如何办理退款？\"\n"
                         "- \"退款流程是什么？\"\n"
                         "将被合并为统一表述\n\n"
                         "注意：需要有效的DeepSeek API密钥")
        info_text.config(state=tk.DISABLED)
        
        def save_ai_settings():
            self.api_key = api_entry.get().strip()
            self.api_model = model_var.get()
            ai_window.destroy()
            
            # 继续数据合并流程
            self._continue_merge()
        
        # 确定按钮
        ok_btn = tk.Button(ai_window, text="确定", command=save_ai_settings, 
                          bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=5)
        ok_btn.pack(pady=10)
    
    def _continue_merge_traditional(self):
        """继续传统方法数据合并流程"""
        # 直接进入列选择，不涉及API设置
        self._continue_merge(use_ai=False)
    
    def _continue_merge(self, use_ai=True):
        """继续数据合并流程"""
        # 创建列选择窗口
        column_window = tk.Toplevel(self.root)
        column_window.title("选择要合并的列")
        column_window.geometry("450x500")
        
        # 添加说明标签
        instruction_label = tk.Label(column_window, text="请选择要进行问题合并的列:", font=("Arial", 12))
        instruction_label.pack(pady=10)
        
        # 创建列表框显示所有列
        columns_frame = tk.Frame(column_window)
        columns_frame.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)
        
        # 添加滚动条
        columns_listbox = tk.Listbox(columns_frame, selectmode=tk.MULTIPLE, exportselection=0)
        scrollbar = tk.Scrollbar(columns_frame, orient="vertical", command=columns_listbox.yview)
        columns_listbox.configure(yscrollcommand=scrollbar.set)
        
        # 添加列名到列表框
        if self.df is not None:
            for col in self.df.columns:
                columns_listbox.insert(tk.END, col)
        
        columns_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 全选/取消全选按钮
        select_frame = tk.Frame(column_window)
        select_frame.pack(pady=5)
        
        def select_all():
            columns_listbox.select_set(0, tk.END)
            
        def deselect_all():
            columns_listbox.selection_clear(0, tk.END)
            
        select_all_btn = tk.Button(select_frame, text="全选", command=select_all)
        deselect_all_btn = tk.Button(select_frame, text="取消全选", command=deselect_all)
        select_all_btn.pack(side=tk.LEFT, padx=5)
        deselect_all_btn.pack(side=tk.LEFT, padx=5)
        
        # 合并按钮
        def start_merge():
            selected_indices = columns_listbox.curselection()
            if not selected_indices:
                messagebox.showwarning("警告", "请至少选择一列")
                return
                
            selected_columns = [columns_listbox.get(i) for i in selected_indices]
            column_window.destroy()
            if use_ai:
                self.perform_merge(selected_columns)
            else:
                self.perform_traditional_merge(selected_columns)
        
        merge_btn = tk.Button(column_window, text="开始合并", command=start_merge, 
                             bg="#9C27B0", fg="white", font=("Arial", 12), padx=20, pady=10)
        merge_btn.pack(pady=10)
    
    def perform_merge(self, selected_columns):
        """执行数据合并操作"""
        if self.df is None:
            messagebox.showerror("错误", "没有可用的数据")
            return
            
        if not self.api_key:
            messagebox.showerror("错误", "请先设置API密钥")
            return
            
        try:
            # 对每个选定的列进行AI问题合并
            merged_df = self.df.copy()
            
            for col in selected_columns:
                if col in merged_df.columns:
                    # 使用AI对该列进行问题合并
                    merged_values = self.ai_merge_similar_questions(merged_df[col])
                    
                    # 创建映射字典
                    mapping_dict: Dict[Any, Any] = {}
                    for original, merged in merged_values.items():
                        mapping_dict[original] = merged
                    
                    # 应用映射（使用lambda确保类型正确）
                    merged_df[col] = merged_df[col].apply(
                        lambda x: mapping_dict.get(x, x) if pd.notna(x) else x
                    )
            
            # 保存合并后的数据到新文件
            self.save_merged_file(merged_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"数据合并过程中出现错误: {str(e)}")
            # 对于数据合并功能，如果没有传统方法可以回退，显示错误信息
            messagebox.showerror("错误", "数据合并失败，请检查API设置或网络连接")
    
    def perform_traditional_merge(self, selected_columns):
        """使用传统方法执行数据合并操作"""
        if self.df is None:
            messagebox.showerror("错误", "没有可用的数据")
            return
            
        try:
            # 对每个选定的列进行传统方法问题合并
            merged_df = self.df.copy()
            
            for col in selected_columns:
                if col in merged_df.columns:
                    # 使用传统方法对该列进行问题合并
                    merged_values = self.traditional_merge_similar_questions(merged_df[col])
                    
                    # 创建映射字典
                    mapping_dict: Dict[Any, Any] = {}
                    for original, merged in merged_values.items():
                        mapping_dict[original] = merged
                    
                    # 应用映射（使用lambda确保类型正确）
                    merged_df[col] = merged_df[col].apply(
                        lambda x: mapping_dict.get(x, x) if pd.notna(x) else x
                    )
            
            # 保存合并后的数据到新文件
            self.save_merged_file(merged_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"传统方法数据合并过程中出现错误: {str(e)}")
    
    def traditional_merge_similar_questions(self, series):
        """使用传统方法将相似问题的不同表述合并为统一表述"""
        # 将所有值转为字符串并去除空白
        values = [str(v).strip() for v in series.dropna().unique()]
        
        if len(values) <= 1:
            return {v: v for v in values}
        
        try:
            # 使用简单的规则来合并相似的问题表述
            # 创建分组字典
            groups = defaultdict(list)
            
            # 规则1: 忽略大小写和空格差异
            for value in values:
                # 规范化处理：小写、去空格、去特殊符号
                normalized = re.sub(r'\s+', '', value.lower())
                # 移除常见标点符号
                cleaned = re.sub(r'[^\w\u4e00-\u9fff]', '', normalized)
                groups[cleaned].append(value)
            
            # 创建合并映射
            merge_mapping = {}
            for key, group_values in groups.items():
                # 选择最合适的值作为统一表述（最长的或者最常见的）
                if len(group_values) > 1:
                    # 如果有多个相似值，选择最长的作为代表
                    representative = max(group_values, key=len)
                    for val in group_values:
                        merge_mapping[val] = representative
                else:
                    # 单独的值保持不变
                    merge_mapping[group_values[0]] = group_values[0]
            
            return merge_mapping
            
        except Exception as e:
            print(f"传统方法合并出错: {e}")
            # 出错时返回原始值映射
            return {v: v for v in values}
    
    def ai_merge_similar_questions(self, series):
        """使用AI将相似问题的不同表述合并为统一表述"""
        # 将所有值转为字符串并去除空白
        values = [str(v).strip() for v in series.dropna().unique()]
        
        if len(values) <= 1:
            return {v: v for v in values}
        
        try:
            # 使用AI将相似问题合并为统一表述
            # 构造提示词
            prompt = f"""
你是一个专业的数据分析师，请分析以下列表中的问题表述，将表达相同问题但表述不同的内容合并为统一的表述。

列表内容：
{values}

请严格按照以下JSON格式返回结果：
{{
    "原始问题1": "统一表述1",
    "原始问题2": "统一表述1",
    "原始问题3": "统一表述2",
    ...
}}

要求：
1. 每个原始问题必须出现在结果中，作为键
2. 值是该问题的统一表述（可以是原始问题中的一个，也可以是新生成的统一表述）
3. 表达相同问题的不同表述应该映射到相同的统一表述
4. 只返回JSON格式的结果，不要添加其他说明
5. 确保返回的JSON格式正确，可以被Python的json.loads()解析
            """
            
            # 调用AI API
            ai_result = self.call_ai_api(prompt)
            
            if ai_result:
                # 解析AI返回的合并结果
                try:
                    parsed_result = json.loads(ai_result)
                    # 验证结果格式
                    if isinstance(parsed_result, dict):
                        return parsed_result
                except (json.JSONDecodeError, TypeError):
                    # 如果AI返回的不是有效的JSON，回退到原有逻辑
                    pass
            
        except Exception as e:
            print(f"AI合并出错: {e}")
        
        # 如果AI处理失败，返回原始值映射
        messagebox.showinfo("提示", "AI处理失败，将使用传统方法进行处理")
        return {v: v for v in values}
    
    def call_ai_api(self, prompt: str) -> str:
        """调用DeepSeek API"""
        if not self.api_key:
            raise ValueError("API密钥未设置")
        
        # 验证API密钥格式
        if not self.api_key.startswith("sk-"):
            error_msg = "API密钥格式不正确，请检查密钥是否以'sk-'开头"
            print(f"DeepSeek API密钥验证失败: {error_msg}")
            messagebox.showerror("API密钥错误", error_msg)
            return ""
        
        headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.api_key}"
        }
        
        # 使用DeepSeek API端点
        url = "https://api.deepseek.com/v1/chat/completions"
        
        data = {
            "model": self.api_model,
            "messages": [
                {"role": "system", "content": "你是一个数据处理专家，擅长识别文本内容的相似性。"},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.3,
            "max_tokens": 2000
        }
        
        try:
            response = requests.post(url, headers=headers, json=data, timeout=60)
            
            # 特殊错误处理
            if response.status_code == 404:
                error_msg = "API端点未找到，请检查模型名称是否正确"
                print(f"调用DeepSeek API出错: {error_msg}")
                messagebox.showerror("API错误", f"404错误: {error_msg}\n请检查模型名称: {self.api_model}")
                return ""
            elif response.status_code == 429:
                error_msg = "API调用频率超限，请稍后再试或检查API配额"
                print(f"调用DeepSeek API出错: {error_msg}")
                messagebox.showerror("API错误", f"429错误: {error_msg}\n建议: 等待几分钟后重试")
                return ""
            elif response.status_code == 401:
                error_msg = "API密钥无效或格式不正确，请检查密钥是否正确"
                print(f"调用DeepSeek API出错: {error_msg}")
                messagebox.showerror("API错误", f"401错误: {error_msg}\n请检查以下几点:\n1. API密钥是否正确\n2. 密钥是否以'sk-'开头\n3. 密钥是否已过期")
                return ""
            elif response.status_code == 400:
                error_msg = "请求参数错误，请检查输入内容"
                print(f"调用DeepSeek API出错: {error_msg}")
                messagebox.showerror("API错误", f"400错误: {error_msg}\n请检查输入数据格式")
                return ""
            elif response.status_code >= 400:
                error_msg = f"API调用失败，状态码: {response.status_code}"
                print(f"调用DeepSeek API出错: {error_msg}")
                messagebox.showerror("API错误", f"HTTP {response.status_code}错误: {error_msg}")
                return ""
            
            response.raise_for_status()
            
            result = response.json()
            return result["choices"][0]["message"]["content"].strip()
        except requests.exceptions.Timeout:
            error_msg = "API调用超时，请检查网络连接或稍后再试"
            print(f"调用DeepSeek API出错: {error_msg}")
            messagebox.showerror("API错误", f"超时错误: {error_msg}")
            return ""
        except requests.exceptions.ConnectionError:
            error_msg = "网络连接错误，请检查网络连接"
            print(f"调用DeepSeek API出错: {error_msg}")
            messagebox.showerror("API错误", f"连接错误: {error_msg}")
            return ""
        except Exception as e:
            error_msg = str(e)
            print(f"调用DeepSeek API出错: {error_msg}")
            messagebox.showwarning("警告", f"DeepSeek API调用失败: {error_msg}\n将使用传统方法进行处理")
            return ""
    
    def perform_consolidation(self, selected_columns):
        """执行传统数据整合操作"""
        if self.df is None:
            messagebox.showerror("错误", "没有可用的数据")
            return
            
        try:
            # 对每个选定的列进行相似性分析和合并
            consolidated_df = self.df.copy()
            
            for col in selected_columns:
                if col in consolidated_df.columns:
                    # 对该列进行相似性分组
                    grouped_values = self.group_similar_values(consolidated_df[col])
                    
                    # 创建映射字典
                    mapping_dict: Dict[Any, Any] = {}
                    for group, values in grouped_values.items():
                        for value in values:
                            mapping_dict[value] = group
                    
                    # 应用映射（使用lambda确保类型正确）
                    consolidated_df[col] = consolidated_df[col].apply(
                        lambda x: mapping_dict.get(x, x) if pd.notna(x) else x
                    )
            
            # 保存整合后的数据到新文件
            self.save_consolidated_file(consolidated_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"数据整合过程中出现错误: {str(e)}")
    
    def perform_ai_consolidation(self, selected_columns):
        """使用AI执行数据整合操作"""
        if self.df is None:
            messagebox.showerror("错误", "没有可用的数据")
            return
            
        if not self.api_key:
            messagebox.showerror("错误", "请先设置API密钥")
            return
            
        try:
            # 对每个选定的列进行AI相似性分析和合并
            consolidated_df = self.df.copy()
            
            for col in selected_columns:
                if col in consolidated_df.columns:
                    # 使用AI对该列进行相似性分组
                    grouped_values = self.ai_group_similar_values(consolidated_df[col])
                    
                    # 创建映射字典
                    mapping_dict: Dict[Any, Any] = {}
                    for group, values in grouped_values.items():
                        for value in values:
                            mapping_dict[value] = group
                    
                    # 应用映射（使用lambda确保类型正确）
                    consolidated_df[col] = consolidated_df[col].apply(
                        lambda x: mapping_dict.get(x, x) if pd.notna(x) else x
                    )
            
            # 保存整合后的数据到新文件
            self.save_consolidated_file(consolidated_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"AI数据整合过程中出现错误: {str(e)}")
            # 尝试使用传统方法
            try:
                messagebox.showinfo("提示", "AI整合失败，将尝试使用传统方法进行整合")
                self.perform_consolidation(selected_columns)
            except Exception as fallback_error:
                messagebox.showerror("错误", f"传统方法也失败: {str(fallback_error)}")
    
    def ai_group_similar_values(self, series):
        """使用AI基于语义相似度对值进行分组"""
        # 将所有值转为字符串并去除空白
        values = [str(v).strip() for v in series.dropna().unique()]
        
        if len(values) <= 1:
            return {v: [v] for v in values}
        
        # 创建分组字典
        groups = defaultdict(list)
        
        try:
            # 使用AI判断哪些值应该归为一组
            # 构造提示词
            prompt = f"""
你是一个专业的数据处理专家，请分析以下列表中的文本内容，将语义相同或相似的内容归为一组。

列表内容：
{values}

请严格按照以下JSON格式返回结果：
{{
    "group1": ["value1", "value2", ...],
    "group2": ["value3", "value4", ...]
}}

要求：
1. 每个原始值必须且只能出现在一个组中
2. 如果某个值没有相似的值，则单独成组
3. 组名使用"group1"、"group2"等格式
4. 只返回JSON格式的结果，不要添加其他说明
5. 确保返回的JSON格式正确，可以被Python的json.loads()解析
            """
            
            # 调用AI API
            ai_result = self.call_ai_api(prompt)
            
            if ai_result:
                # 解析AI返回的分组结果
                try:
                    parsed_result = json.loads(ai_result)
                    # 验证结果格式
                    if isinstance(parsed_result, dict):
                        return parsed_result
                except (json.JSONDecodeError, TypeError):
                    # 如果AI返回的不是有效的JSON，回退到原有逻辑
                    pass
            
        except Exception as e:
            print(f"AI分组出错: {e}")
        
        # 如果AI处理失败，回退到原有的正则表达式方法
        messagebox.showinfo("提示", "AI处理失败，将使用传统方法进行处理")
        return self.group_similar_values(series)
    
    def group_similar_values(self, series):
        """基于正则表达式和相似度对值进行分组"""
        # 将所有值转为字符串并去除空白
        values = [str(v).strip() for v in series.dropna().unique()]
        
        # 创建分组字典
        groups = defaultdict(list)
        
        # 简单的相似性规则（可以根据需要扩展）
        for value in values:
            # 规则1: 忽略大小写和空格差异
            normalized = re.sub(r'\s+', '', value.lower())
            
            # 规则2: 移除特殊字符
            cleaned = re.sub(r'[^\w\u4e00-\u9fff]', '', normalized)
            
            # 使用清理后的值作为分组键
            groups[cleaned].append(value)
        
        # 过滤掉只有一个值的组（不需要合并）
        filtered_groups = {k: v for k, v in groups.items() if len(v) > 1}
        
        # 对于没有匹配的值，保持原样
        single_values = {v[0]: v for k, v in groups.items() if len(v) == 1}
        
        # 合并结果
        result = {}
        group_counter = 1
        
        # 处理有多值的组
        for key, values in filtered_groups.items():
            # 选择最常出现的值或最长的值作为代表
            representative = max(values, key=lambda x: (values.count(x), len(x)))
            result[f"组{group_counter}_{representative}"] = values
            group_counter += 1
        
        # 处理单值组
        for key, values in single_values.items():
            result[key] = values
            
        return result
    
    def save_consolidated_file(self, consolidated_df):
        """保存整合后的文件"""
        try:
            # 添加类型检查
            if not self.file_path:
                raise ValueError("未选择文件")
                
            # 生成新文件名
            base_name = os.path.splitext(os.path.basename(self.file_path))[0]
            extension = os.path.splitext(self.file_path)[1]
            new_filename = f"{base_name}整合{extension}"
            new_filepath = os.path.join(os.path.dirname(self.file_path), new_filename)
            
            # 保存文件
            if extension == '.xlsx':
                consolidated_df.to_excel(new_filepath, index=False)
            else:
                consolidated_df.to_excel(new_filepath.replace('.xls', '.xlsx'), index=False)
            
            # 显示成功消息
            messagebox.showinfo("成功", f"数据整合完成！\n文件已保存为: {new_filename}")
            
            # 显示整合结果摘要
            self.show_consolidation_summary(consolidated_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"保存文件时出现错误: {str(e)}")
    
    def save_merged_file(self, merged_df):
        """保存合并后的文件，文件名添加'合并'字样"""
        try:
            # 添加类型检查
            if not self.file_path:
                raise ValueError("未选择文件")
                
            # 生成新文件名（添加"合并"字样）
            base_name = os.path.splitext(os.path.basename(self.file_path))[0]
            extension = os.path.splitext(self.file_path)[1]
            new_filename = f"{base_name}合并{extension}"
            new_filepath = os.path.join(os.path.dirname(self.file_path), new_filename)
            
            # 保存文件
            if extension == '.xlsx':
                merged_df.to_excel(new_filepath, index=False)
            else:
                merged_df.to_excel(new_filepath.replace('.xls', '.xlsx'), index=False)
            
            # 显示成功消息
            messagebox.showinfo("成功", f"数据合并完成！\n文件已保存为: {new_filename}")
            
            # 显示合并结果摘要
            self.show_merge_summary(merged_df)
            
        except Exception as e:
            messagebox.showerror("错误", f"保存文件时出现错误: {str(e)}")
    
    def show_merge_summary(self, merged_df):
        """显示合并结果摘要"""
        # 检查数据有效性
        if self.df is None or merged_df is None:
            messagebox.showerror("错误", "数据不可用")
            return
            
        summary_window = tk.Toplevel(self.root)
        summary_window.title("合并结果摘要")
        summary_window.geometry("500x400")
        
        summary_text = tk.Text(summary_window, wrap=tk.WORD)
        scrollbar = tk.Scrollbar(summary_window, orient="vertical", command=summary_text.yview)
        summary_text.configure(yscrollcommand=scrollbar.set)
        
        summary_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 添加摘要信息
        summary = "数据合并摘要:\n"
        summary += "=" * 50 + "\n\n"
        
        # 安全地获取长度信息
        original_rows = len(self.df) if self.df is not None else 0
        merged_rows = len(merged_df) if merged_df is not None else 0
        
        summary += f"原始数据行数: {original_rows}\n"
        summary += f"合并后行数: {merged_rows}\n\n"
        
        # 说明
        summary += "说明:\n"
        summary += "1. 合并功能将相似问题的不同表述统一为标准表述\n"
        summary += "2. 其他列的数据保持不变\n"
        summary += "3. 合并后的文件已保存到原目录\n"
        
        summary_text.insert(tk.END, summary)
    
    def show_consolidation_summary(self, consolidated_df):
        """显示整合结果摘要"""
        # 检查数据有效性
        if self.df is None or consolidated_df is None:
            messagebox.showerror("错误", "数据不可用")
            return
            
        summary_window = tk.Toplevel(self.root)
        summary_window.title("整合结果摘要")
        summary_window.geometry("500x400")
        
        summary_text = tk.Text(summary_window, wrap=tk.WORD)
        scrollbar = tk.Scrollbar(summary_window, orient="vertical", command=summary_text.yview)
        summary_text.configure(yscrollcommand=scrollbar.set)
        
        summary_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 添加摘要信息
        summary = "数据整合摘要:\n"
        summary += "=" * 50 + "\n\n"
        
        # 安全地获取长度信息
        original_rows = len(self.df) if self.df is not None else 0
        consolidated_rows = len(consolidated_df) if consolidated_df is not None else 0
        
        summary += f"原始数据行数: {original_rows}\n"
        summary += f"整合后行数: {consolidated_rows}\n\n"
        
        # 检查是否有重复行被删除
        try:
            original_duplicates = self.df.duplicated().sum() if self.df is not None else 0
            consolidated_duplicates = consolidated_df.duplicated().sum() if consolidated_df is not None else 0
            
            summary += f"原始数据中的重复行: {original_duplicates}\n"
            summary += f"整合后数据中的重复行: {consolidated_duplicates}\n\n"
            
            if original_duplicates > consolidated_duplicates:
                summary += "提示: 整合过程可能减少了部分重复数据\n"
        except Exception as e:
            summary += f"重复行检查时出现错误: {str(e)}\n\n"
        
        summary_text.insert(tk.END, summary)
    
    def run(self):
        self.root.mainloop()

# 主程序入口
if __name__ == "__main__":
    app = ExcelProcessor()
    app.run()