# OFD转PDF工具

一个基于Python的OFD文档转PDF文档工具，支持单个文件转换和批量转换。

## 功能特性

- 支持单个OFD文件转换为PDF
- 支持批量转换目录中的OFD文件
- 简单易用的命令行界面
- 提供Python API供其他项目调用
- 转换速度快，质量高

## 安装方法

### 方法一：直接使用

1. 克隆或下载本项目
2. 安装依赖：

```bash
pip install -r requirements.txt
```

### 方法二：作为Python库使用

```bash
pip install .
```

## 使用方法

### 命令行使用

```bash
# 基本用法：转换单个OFD文件
python ofd2pdf.py input.ofd

# 指定输出文件名
python ofd2pdf.py input.ofd -o output.pdf

# 批量转换目录中的OFD文件
python ofd2pdf.py input_dir -b

# 批量转换并指定输出目录
python ofd2pdf.py input_dir -b -o output_dir

# 查看版本
python ofd2pdf.py -v
```

### Python API使用

```python
from ofdtopdf import ofd_to_pdf, batch_ofd_to_pdf

# 单个文件转换
result = ofd_to_pdf('input.ofd')
print(f"转换成功: {result}")

# 指定输出路径
result = ofd_to_pdf('input.ofd', 'output.pdf')
print(f"转换成功: {result}")

# 批量转换
success_files = batch_ofd_to_pdf('input_dir')
print(f"成功转换 {len(success_files)} 个文件")

# 批量转换并指定输出目录
success_files = batch_ofd_to_pdf('input_dir', 'output_dir')
print(f"成功转换 {len(success_files)} 个文件到 output_dir")
```

## 示例

### 转换单个文件

```bash
python ofd2pdf.py document.ofd
```

输出：
```
成功转换: document.pdf
```

### 批量转换

```bash
python ofd2pdf.py ofd_files -b -o pdf_files
```

输出：
```
成功转换 5 个文件到 pdf_files
  - file1.pdf
  - file2.pdf
  - file3.pdf
  - file4.pdf
  - file5.pdf
```

## 依赖库

- PyMuPDF>=1.24.0：用于PDF和OFD文件的处理

## 许可证

MIT License
