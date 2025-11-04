# Word转Excel转换器

这是一个用于将Word文档转换为Excel文件的Python工具。

## 功能特点

- 可视化界面操作
- 支持段落模式和表格模式转换
- 段落模式：将Word文档中的每个段落作为Excel的一行
- 表格模式：将Word文档中的表格转换为Excel表格
- 支持.docx格式的Word文件

## 安装依赖

```bash
pip install -r requirements.txt
```

## 使用方法

```bash
python word_to_excel_converter.py
```

## 功能说明

1. 点击"选择Word文件"按钮选择要转换的Word文件
2. 工具会自动显示文件基本信息和内容预览
3. 选择转换模式：
   - 段落模式：将文档中的每个段落转换为Excel的一行
   - 表格模式：将文档中的表格转换为Excel表格
4. 点击"转换为Excel"按钮，选择保存位置和文件名
5. 转换完成后会显示成功消息

## 支持的文件格式

- .docx (Word 2007及以后版本)
- .doc (需要先转换为.docx格式)

## 转换模式说明

### 段落模式
- 将Word文档中的每个段落作为Excel的一行
- 第一列为序号，第二列为段落内容
- 适用于纯文本内容的转换

### 表格模式
- 将Word文档中的表格转换为Excel表格
- 每个Word表格会转换为一个Excel工作表
- 适用于包含表格数据的文档

## 使用步骤

1. 运行程序：`python word_to_excel_converter.py`
2. 点击"选择Word文件"按钮选择要转换的.docx文件
3. 查看文件内容预览
4. 选择转换模式（段落模式或表格模式）
5. 点击"转换为Excel"按钮
6. 选择保存位置和文件名
7. 等待转换完成