import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
from docx import Document
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment

class WordToExcelConverter:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Word转Excel转换器")
        self.root.geometry("600x550")
        
        self.word_file_path = ""
        self.excel_file_path = ""
        self.conversion_mode = "paragraphs"  # paragraphs, tables, or outline
        self.max_outline_level = 5  # 最大层级数
        
        self.create_widgets()
    
    def create_widgets(self):
        # 标题
        title_label = tk.Label(self.root, text="Word转Excel转换器", font=("Arial", 16))
        title_label.pack(pady=20)
        
        # 选择Word文件按钮
        select_word_btn = tk.Button(self.root, text="选择Word文件", command=self.select_word_file, 
                                   bg="#4CAF50", fg="white", font=("Arial", 12), padx=20, pady=10)
        select_word_btn.pack(pady=10)
        
        # Word文件路径显示
        self.word_path_label = tk.Label(self.root, text="未选择Word文件", wraplength=500, 
                                       font=("Arial", 10), fg="gray")
        self.word_path_label.pack(pady=5)
        
        # 转换模式选择
        mode_frame = tk.Frame(self.root)
        mode_frame.pack(pady=10)
        
        tk.Label(mode_frame, text="转换模式:", font=("Arial", 12)).pack(anchor="w")
        mode_var = tk.StringVar(value="段落模式")
        mode_combo = ttk.Combobox(mode_frame, textvariable=mode_var, 
                                 values=["段落模式", "表格模式", "大纲模式"], 
                                 state="readonly", width=20)
        mode_combo.pack(pady=5)
        mode_combo.bind("<<ComboboxSelected>>", lambda e: self.on_mode_change(mode_var.get()))
        
        # 段落模式说明
        self.para_info = tk.Text(self.root, height=4, width=70)
        self.para_info.pack(pady=10)
        self.para_info.insert(tk.END, "段落模式: 将Word文档中的每个段落作为Excel的一行\n"
                        "表格模式: 将Word文档中的表格转换为Excel表格\n"
                        "大纲模式: 按照标题层级结构将内容转换为多列展示")
        self.para_info.config(state=tk.DISABLED)
        
        # 文件信息显示框
        info_frame = tk.Frame(self.root)
        info_frame.pack(pady=10, fill=tk.BOTH, expand=True)
        
        tk.Label(info_frame, text="Word文件内容预览:", font=("Arial", 12)).pack(anchor="w")
        
        self.info_text = tk.Text(info_frame, height=10, width=70)
        scrollbar = tk.Scrollbar(info_frame, orient="vertical", command=self.info_text.yview)
        self.info_text.configure(yscrollcommand=scrollbar.set)
        
        self.info_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 转换按钮
        self.convert_btn = tk.Button(self.root, text="转换为Excel", command=self.convert_to_excel, 
                                    bg="#2196F3", fg="white", font=("Arial", 12), 
                                    padx=20, pady=10, state=tk.DISABLED)
        self.convert_btn.pack(pady=20)
    
    def on_mode_change(self, mode):
        """当转换模式改变时更新说明文本"""
        self.para_info.config(state=tk.NORMAL)
        self.para_info.delete(1.0, tk.END)
        
        if mode == "段落模式":
            self.conversion_mode = "paragraphs"
            self.para_info.insert(tk.END, "段落模式: 将Word文档中的每个段落作为Excel的一行")
        elif mode == "表格模式":
            self.conversion_mode = "tables"
            self.para_info.insert(tk.END, "表格模式: 将Word文档中的表格转换为Excel表格")
        elif mode == "大纲模式":
            self.conversion_mode = "outline"
            self.para_info.insert(tk.END, "大纲模式: 按照标题层级结构将内容转换为多列展示\n"
                                "汉字标号为最高层级，其次是数字标号，最后是无标号的空格开头行")
        
        self.para_info.config(state=tk.DISABLED)
    
    def select_word_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Word文件",
            filetypes=[
                ("Word文件", "*.docx *.doc"),
                ("所有文件", "*.*")
            ]
        )
        
        if file_path:
            self.word_file_path = file_path
            self.word_path_label.config(text=f"已选择: {os.path.basename(file_path)}", fg="black")
            
            # 显示文件基本信息
            self.show_word_info()
            
            # 启用转换按钮
            self.convert_btn.config(state=tk.NORMAL)
    
    def show_word_info(self):
        try:
            # 获取文件大小
            file_size = os.path.getsize(self.word_file_path)
            size_mb = round(file_size / (1024 * 1024), 2)
            
            # 读取Word文件的基本信息
            doc = Document(self.word_file_path)
            
            info = f"文件信息:\n"
            info += f"文件名: {os.path.basename(self.word_file_path)}\n"
            info += f"文件大小: {size_mb} MB\n"
            info += f"段落数量: {len(doc.paragraphs)}\n"
            info += f"表格数量: {len(doc.tables)}\n\n"
            
            # 显示前几个段落作为预览
            info += "内容预览:\n"
            for i, paragraph in enumerate(doc.paragraphs[:10]):  # 只显示前10个段落
                if paragraph.text.strip():
                    info += f"{i+1}. {paragraph.text[:100]}{'...' if len(paragraph.text) > 100 else ''}\n"
            
            if len(doc.paragraphs) > 10:
                info += f"\n... 还有 {len(doc.paragraphs) - 10} 个段落\n"
            
            self.info_text.delete(1.0, tk.END)
            self.info_text.insert(tk.END, info)
            
        except Exception as e:
            messagebox.showerror("错误", f"读取文件信息失败: {str(e)}")
    
    def convert_to_excel(self):
        if not self.word_file_path:
            messagebox.showwarning("警告", "请先选择Word文件")
            return
            
        try:
            # 生成默认的Excel文件路径（与Word文件同名，但扩展名为.xlsx）
            base_name = os.path.splitext(os.path.basename(self.word_file_path))[0]
            default_excel_path = os.path.join(os.path.dirname(self.word_file_path), f"{base_name}.xlsx")
            
            # 执行转换
            if self.conversion_mode == "paragraphs":
                self.convert_paragraphs_to_excel(default_excel_path)
            elif self.conversion_mode == "tables":
                self.convert_tables_to_excel(default_excel_path)
            elif self.conversion_mode == "outline":
                self.convert_outline_to_excel(default_excel_path)
                
            messagebox.showinfo("成功", f"转换完成！\n文件已保存为: {os.path.basename(default_excel_path)}")
            
        except Exception as e:
            messagebox.showerror("错误", f"转换过程中出现错误: {str(e)}")
    
    def convert_paragraphs_to_excel(self, excel_file_path):
        """将Word段落转换为Excel"""
        doc = Document(self.word_file_path)
        
        # 提取段落内容
        paragraphs_data = []
        for i, paragraph in enumerate(doc.paragraphs):
            if paragraph.text.strip():  # 只处理非空段落
                paragraphs_data.append({
                    "序号": i + 1,
                    "内容": paragraph.text
                })
        
        # 创建DataFrame并保存为Excel
        df = pd.DataFrame(paragraphs_data)
        df.to_excel(excel_file_path, index=False)
    
    def convert_tables_to_excel(self, excel_file_path):
        """将Word表格转换为Excel"""
        doc = Document(self.word_file_path)
        
        if not doc.tables:
            messagebox.showwarning("警告", "文档中没有找到表格")
            return
            
        # 创建Excel写入器
        with pd.ExcelWriter(excel_file_path, engine='openpyxl') as writer:
            # 处理每个表格
            for i, table in enumerate(doc.tables):
                # 提取表格数据
                table_data = []
                for row in table.rows:
                    row_data = []
                    for cell in row.cells:
                        row_data.append(cell.text)
                    table_data.append(row_data)
                
                # 转换为DataFrame
                if table_data:
                    df = pd.DataFrame(table_data)
                    # 保存到不同的工作表
                    sheet_name = f"表格{i+1}" if i > 0 else "表格1"
                    df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
        
        messagebox.showinfo("提示", f"已转换 {len(doc.tables)} 个表格")
    
    def convert_outline_to_excel(self, excel_file_path):
        """将Word大纲结构转换为Excel"""
        doc = Document(self.word_file_path)
        
        # 分析文档结构
        outline_data = self.parse_outline_structure(doc.paragraphs)
        
        # 创建DataFrame
        df = pd.DataFrame(outline_data)
        
        # 删除末级为空的行
        df = self.remove_empty_last_level_rows(df)
        
        # 保存为Excel
        df.to_excel(excel_file_path, index=False)
        
        # 对大纲模式应用单元格合并和居中
        self.merge_and_center_cells(excel_file_path)
    
    def remove_empty_last_level_rows(self, df):
        """删除末级为空的行"""
        if df.empty:
            return df
            
        # 获取最后一列的列名
        last_column = df.columns[-1]
        
        # 删除最后一列为空的行
        df_filtered = df[df[last_column].notna() & (df[last_column] != "")]
        
        return df_filtered
    
    def parse_outline_structure(self, paragraphs):
        """解析大纲结构"""
        outline_items = []
        
        # 首先提取所有带编号的段落
        for paragraph in paragraphs:
            text = paragraph.text.strip()
            if text:
                level = self.get_outline_level(text)
                if level > 0:  # 是标题
                    outline_items.append({
                        'text': text,
                        'level': level,
                        'indent': self.get_indent_level(text)
                    })
                elif text.startswith(' ') or text.startswith('\t'):  # 缩进内容
                    outline_items.append({
                        'text': text,
                        'level': self.max_outline_level,  # 最低层级
                        'indent': self.get_indent_level(text)
                    })
                else:  # 普通段落
                    outline_items.append({
                        'text': text,
                        'level': self.max_outline_level,  # 最低层级
                        'indent': 0
                    })
        
        # 构建层级结构
        structured_data = self.build_outline_hierarchy(outline_items)
        return structured_data
    
    def get_outline_level(self, text):
        """获取大纲层级"""
        # 汉字编号（最高层级）
        chinese_num_pattern = r'^[一二三四五六七八九十百千]+[、.]'
        if re.match(chinese_num_pattern, text):
            return 1
            
        # 阿拉伯数字编号
        arabic_num_pattern = r'^\d+[\.、]'
        if re.match(arabic_num_pattern, text):
            return 2
            
        # 字母编号
        letter_pattern = r'^[A-Za-z][\.、]'
        if re.match(letter_pattern, text):
            return 3
            
        # 括号编号
        bracket_pattern = r'^[(（]\d+[)）][\.、]?'
        if re.match(bracket_pattern, text):
            return 4
            
        # 无编号但有缩进的内容（最低层级）
        if text.startswith(' ') or text.startswith('\t'):
            return 5
            
        # 其他情况视为普通段落（最低层级）
        return 5
    
    def get_indent_level(self, text):
        """获取缩进级别"""
        indent = 0
        for char in text:
            if char == ' ':
                indent += 1
            elif char == '\t':
                indent += 4  # 假设一个tab等于4个空格
            else:
                break
        return indent // 4  # 每4个空格为一个缩进级别
    
    def build_outline_hierarchy(self, outline_items):
        """构建大纲层级结构"""
        # 初始化结果列表
        result = []
        
        # 当前各层级的内容跟踪
        current_levels = [''] * (self.max_outline_level + 1)
        
        for item in outline_items:
            level = item['level']
            text = item['text']
            
            # 更新当前层级内容
            current_levels[level] = text
            
            # 清除更低层级的内容
            for i in range(level + 1, self.max_outline_level + 1):
                current_levels[i] = ''
            
            # 创建一行数据
            row_data = {}
            for i in range(1, self.max_outline_level + 1):
                row_data[f'层级{i}'] = current_levels[i]
            
            # 只添加有内容的行
            if any(current_levels[1:]):
                result.append(row_data)
        
        return result
    
    def merge_and_center_cells(self, excel_file_path):
        """合并相同内容的单元格并居中"""
        try:
            # 加载工作簿
            wb = load_workbook(excel_file_path)
            ws = wb.active
            
            # 检查工作表是否存在
            if ws is None:
                print("无法获取工作表")
                wb.close()
                return
            
            # 获取最大行数和列数
            max_row = ws.max_row if ws.max_row is not None else 1
            max_col = ws.max_column if ws.max_column is not None else 1
            
            # 设置居中对齐样式
            center_alignment = Alignment(horizontal="center", vertical="center")
            
            # 遍历每一列
            for col in range(1, max_col + 1):
                row = 2  # 从第二行开始（第一行是标题）
                while row <= max_row:
                    current_cell = ws.cell(row=row, column=col)
                    current_value = current_cell.value
                    
                    # 如果当前单元格为空，跳到下一行
                    if current_value is None or current_value == "":
                        row += 1
                        continue
                    
                    # 查找连续相同值的范围
                    start_row = row
                    end_row = row
                    
                    # 向下查找相同值
                    while end_row + 1 <= max_row:
                        next_cell = ws.cell(row=end_row + 1, column=col)
                        if next_cell.value == current_value:
                            end_row += 1
                        else:
                            break
                    
                    # 如果有连续相同值，合并单元格
                    if end_row > start_row:
                        # 合并单元格
                        ws.merge_cells(start_row=start_row, start_column=col, 
                                      end_row=end_row, end_column=col)
                        
                        # 获取合并后的单元格（左上角单元格）
                        merged_cell = ws.cell(row=start_row, column=col)
                        # 应用居中对齐
                        merged_cell.alignment = center_alignment
                    
                    # 移动到下一个不相同的值
                    row = end_row + 1
            
            # 保存工作簿
            wb.save(excel_file_path)
            wb.close()
            
        except Exception as e:
            print(f"合并单元格时出错: {str(e)}")
            # 不中断主流程，只是打印错误信息
    
    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = WordToExcelConverter()
    app.run()