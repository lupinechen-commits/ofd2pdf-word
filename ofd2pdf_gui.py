#!/usr/bin/env python3
import os
import importlib
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

# 导入OFD转PDF功能
from ofdtopdf.converter import ofd_to_pdf, batch_ofd_to_pdf

# 重新加载converter模块，避免缓存问题
import ofdtopdf.converter
importlib.reload(ofdtopdf.converter)

# 尝试导入PDF转Word功能
PDF_TO_WORD_AVAILABLE = ofdtopdf.converter.PYWIN32_AVAILABLE
try:
    from ofdtopdf.converter import pdf_to_word, batch_pdf_to_word
except ImportError:
    PDF_TO_WORD_AVAILABLE = False

class DocumentConverterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("文档转换工具 - OFD转PDF/PDF转Word")
        self.root.geometry("600x450")
        self.root.resizable(True, True)
        self.root.minsize(500, 400)  # 设置最小窗口尺寸
        
        # 设置应用图标（可选，需要图标文件）
        # if os.path.exists("icon.ico"):
        #     self.root.iconbitmap("icon.ico")
        
        # 变量定义
        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.is_batch_var = tk.BooleanVar()
        self.conversion_type_var = tk.StringVar(value="ofd2pdf")  # 默认OFD转PDF
        
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建转换类型选择区域
        type_frame = ttk.LabelFrame(main_frame, text="转换设置", padding="10")
        type_frame.pack(fill=tk.X, pady=5)
        
        # 转换类型选择
        ttk.Label(type_frame, text="转换类型:").grid(row=0, column=0, sticky=tk.W, pady=5)
        
        # 始终显示PDF转Word选项，无论pywin32是否可用
        conversion_types = [
            ("OFD转PDF", "ofd2pdf"),
            ("PDF转Word", "pdf2word")
        ]
        
        # 如果PDF转Word不可用，确保默认选择OFD转PDF
        if not PDF_TO_WORD_AVAILABLE:
            self.conversion_type_var.set("ofd2pdf")  # 确保默认值正确
        
        for i, (text, value) in enumerate(conversion_types):
            ttk.Radiobutton(type_frame, text=text, variable=self.conversion_type_var, value=value, command=self.toggle_conversion_type).grid(row=0, column=i+1, padx=10, pady=5, sticky=tk.W)
        
        
        # 创建输入文件选择区域
        input_frame = ttk.LabelFrame(main_frame, text="输入设置", padding="10")
        input_frame.pack(fill=tk.X, pady=5)
        
        # 输入文件选择
        self.input_label = ttk.Label(input_frame, text="OFD文件/目录:")
        self.input_label.grid(row=0, column=0, sticky=tk.W, pady=5)
        input_entry = ttk.Entry(input_frame, textvariable=self.input_path_var, width=45)
        input_entry.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(input_frame, text="浏览", command=self.select_input).grid(row=0, column=2, padx=5, pady=5)
        
        # 批处理选项
        self.batch_label = ttk.Checkbutton(input_frame, text="批量转换目录中的OFD文件", variable=self.is_batch_var, command=self.toggle_batch_mode)
        self.batch_label.grid(row=1, column=0, columnspan=3, sticky=tk.W, pady=5)
        
        # 创建输出设置区域
        output_frame = ttk.LabelFrame(main_frame, text="输出设置", padding="10")
        output_frame.pack(fill=tk.X, pady=5)
        
        # 输出文件选择
        ttk.Label(output_frame, text="输出PDF文件/目录:").grid(row=0, column=0, sticky=tk.W, pady=5)
        output_entry = ttk.Entry(output_frame, textvariable=self.output_path_var, width=45)
        output_entry.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(output_frame, text="浏览", command=self.select_output).grid(row=0, column=2, padx=5, pady=5)
        
        # 添加说明标签，明确原文件会被保留
        ttk.Label(main_frame, text="提示：转换后原OFD文件将被保留，不会被删除", foreground="green").pack(pady=5)
        
        # 创建转换按钮
        self.convert_button = ttk.Button(main_frame, text="开始转换", command=self.start_conversion)
        self.convert_button.pack(pady=10)
        
        # 创建状态显示区域
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        status_frame = ttk.LabelFrame(main_frame, text="状态", padding="10")
        status_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # 创建滚动条和文本框用于状态显示
        status_scroll = ttk.Scrollbar(status_frame)
        status_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建多行文本框显示状态
        self.status_text = tk.Text(status_frame, wrap=tk.WORD, height=8, yscrollcommand=status_scroll.set)
        self.status_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        status_scroll.config(command=self.status_text.yview)
        
        # 创建进度条
        self.progress_bar = ttk.Progressbar(main_frame, orient=tk.HORIZONTAL, length=100, mode='indeterminate')
        self.progress_bar.pack(fill=tk.X, pady=5)
        
        # 初始化批处理模式
        self.toggle_batch_mode()
        
        # 初始化状态文本
        self.append_status("就绪")
    
    def select_input(self):
        """选择输入文件或目录"""
        conversion_type = self.conversion_type_var.get()
        if self.is_batch_var.get():
            # 批量模式，选择目录
            if conversion_type == "ofd2pdf":
                directory = filedialog.askdirectory(title="选择OFD文件所在目录")
            else:
                directory = filedialog.askdirectory(title="选择PDF文件所在目录")
            if directory:
                self.input_path_var.set(directory)
        else:
            # 单个文件模式，选择文件
            if conversion_type == "ofd2pdf":
                file = filedialog.askopenfilename(
                    title="选择OFD文件",
                    filetypes=[("OFD文件", "*.ofd"), ("所有文件", "*.*")]
                )
                if file:
                    self.input_path_var.set(file)
                    # 自动设置输出路径
                    if not self.output_path_var.get():
                        output_pdf = os.path.splitext(file)[0] + '.pdf'
                        self.output_path_var.set(output_pdf)
            else:
                file = filedialog.askopenfilename(
                    title="选择PDF文件",
                    filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
                )
                if file:
                    self.input_path_var.set(file)
                    # 自动设置输出路径
                    if not self.output_path_var.get():
                        output_word = os.path.splitext(file)[0] + '.docx'
                        self.output_path_var.set(output_word)
    
    def select_output(self):
        """选择输出文件或目录"""
        conversion_type = self.conversion_type_var.get()
        if self.is_batch_var.get():
            # 批量模式，选择目录
            if conversion_type == "ofd2pdf":
                directory = filedialog.askdirectory(title="选择输出PDF目录")
            else:
                directory = filedialog.askdirectory(title="选择输出WPS目录")
            if directory:
                self.output_path_var.set(directory)
        else:
            # 单个文件模式，选择文件
            if conversion_type == "ofd2pdf":
                file = filedialog.asksaveasfilename(
                    title="保存PDF文件",
                    defaultextension=".pdf",
                    filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
                )
            else:
                file = filedialog.asksaveasfilename(
                    title="保存Word文件",
                    defaultextension=".docx",
                    filetypes=[("Word文件", "*.docx"), ("所有文件", "*.*")]
                )
            if file:
                self.output_path_var.set(file)
    
    def append_status(self, message):
        """向状态文本框添加消息"""
        from datetime import datetime
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.status_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.status_text.see(tk.END)  # 滚动到最底部
        
    def clear_status(self):
        """清空状态文本框"""
        self.status_text.delete(1.0, tk.END)
    
    def toggle_conversion_type(self):
        """切换转换类型时更新界面文本"""
        conversion_type = self.conversion_type_var.get()
        if conversion_type == "ofd2pdf":
            # OFD转PDF模式
            self.input_label.config(text="OFD文件/目录:")
            self.batch_label.config(text="批量转换目录中的OFD文件")
        else:
            # PDF转Word模式
            self.input_label.config(text="PDF文件/目录:")
            self.batch_label.config(text="批量转换目录中的PDF文件")
        # 重新调用toggle_batch_mode更新输出路径
        self.toggle_batch_mode()
    
    def toggle_batch_mode(self):
        """切换批处理模式"""
        conversion_type = self.conversion_type_var.get()
        if self.is_batch_var.get():
            # 批量模式，清空输出路径
            self.output_path_var.set("")
        else:
            # 单个文件模式，如果输入路径已设置，自动生成输出路径
            input_path = self.input_path_var.get()
            if input_path and os.path.isfile(input_path):
                if conversion_type == "ofd2pdf":
                    output_file = os.path.splitext(input_path)[0] + '.pdf'
                else:
                    output_file = os.path.splitext(input_path)[0] + '.docx'
                self.output_path_var.set(output_file)
    
    def start_conversion(self):
        """开始转换"""
        input_path = self.input_path_var.get().strip()
        output_path = self.output_path_var.get().strip()
        is_batch = self.is_batch_var.get()
        conversion_type = self.conversion_type_var.get()
        
        # 验证输入
        if not input_path:
            if conversion_type == "ofd2pdf":
                messagebox.showerror("错误", "请选择输入OFD文件或目录")
            else:
                messagebox.showerror("错误", "请选择输入PDF文件或目录")
            return
        
        if not os.path.exists(input_path):
            messagebox.showerror("错误", "输入路径不存在")
            return
        
        if is_batch:
            if not os.path.isdir(input_path):
                messagebox.showerror("错误", "批处理模式下，输入路径必须是目录")
                return
            
            # 批量模式下，如果未指定输出目录，使用输入目录
            if not output_path:
                output_path = input_path
        else:
            if not os.path.isfile(input_path):
                messagebox.showerror("错误", "单文件模式下，输入路径必须是文件")
                return
            
            # 单文件模式下，如果未指定输出文件，自动生成
            if not output_path:
                if conversion_type == "ofd2pdf":
                    output_path = os.path.splitext(input_path)[0] + '.pdf'
                else:
                    output_path = os.path.splitext(input_path)[0] + '.wps'
        
        # 清空状态并更新
        self.clear_status()
        self.append_status("=" * 70)
        if conversion_type == "ofd2pdf":
            self.append_status("OFD转PDF转换任务开始")
        else:
            self.append_status("PDF转Word转换任务开始")
        self.append_status(f"输入: {input_path}")
        self.append_status(f"输出: {output_path}")
        self.append_status(f"模式: {'批量转换' if is_batch else '单个文件转换'}")
        self.append_status(f"转换类型: {'OFD转PDF' if conversion_type == 'ofd2pdf' else 'PDF转Word'}")
        self.append_status(f"当前时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.append_status("=" * 70)
        
        self.convert_button.config(state=tk.DISABLED)
        self.progress_bar.start()
        
        # 使用after方法在后台线程执行转换，避免GUI冻结
        self.root.after(100, self._do_conversion, input_path, output_path, is_batch, conversion_type)
    
    def _do_conversion(self, input_path, output_path, is_batch, conversion_type):
        """执行转换操作"""
        try:
            if conversion_type == "ofd2pdf":
                # OFD转PDF转换
                if is_batch:
                    # 批量转换
                    self.append_status("开始批量转换目录中的OFD文件...")
                    # 获取目录中所有OFD文件
                    ofd_files = [f for f in os.listdir(input_path) if f.lower().endswith('.ofd')]
                    total_files = len(ofd_files)
                    self.append_status(f"找到 {total_files} 个OFD文件")
                    
                    success_files = batch_ofd_to_pdf(input_path, output_path)
                    self.append_status("=" * 70)
                    self.append_status(f"批量转换完成！")
                    self.append_status(f"总文件数: {total_files}")
                    self.append_status(f"成功转换: {len(success_files)}")
                    self.append_status(f"失败文件数: {total_files - len(success_files)}")
                    
                    if success_files:
                        self.append_status("成功转换的文件:")
                        for file in success_files:
                            self.append_status(f"  ✅ {os.path.basename(file)}")
                    
                    messagebox.showinfo("成功", f"批量转换完成！成功转换 {len(success_files)} 个文件")
                else:
                    # 单个文件转换
                    self.append_status(f"开始转换 {os.path.basename(input_path)}...")
                    result = ofd_to_pdf(input_path, output_path)
                    self.append_status("=" * 70)
                    self.append_status(f"转换完成！")
                    self.append_status(f"输出文件: {result}")
                    self.append_status(f"原文件已保留: {input_path}")
                    
                    # 显示文件大小信息
                    if os.path.exists(result):
                        ofd_size = os.path.getsize(input_path) / 1024 / 1024  # MB
                        pdf_size = os.path.getsize(result) / 1024 / 1024  # MB
                        self.append_status(f"文件大小: OFD {ofd_size:.2f} MB → PDF {pdf_size:.2f} MB")
                    
                    messagebox.showinfo("成功", f"转换完成！输出文件: {result}")
            else:
                # PDF转Word转换
                if not PDF_TO_WORD_AVAILABLE:
                    # PDF转Word功能不可用
                    error_msg = "PDF转Word功能需要pywin32库，请安装后使用: pip install pywin32"
                    self.append_status(f"❌ {error_msg}")
                    messagebox.showerror("转换失败", error_msg)
                    return
                
                # PDF转Word功能可用
                if is_batch:
                    # 批量转换
                    self.append_status("开始批量转换目录中的PDF文件...")
                    # 获取目录中所有PDF文件
                    pdf_files = [f for f in os.listdir(input_path) if f.lower().endswith('.pdf')]
                    total_files = len(pdf_files)
                    self.append_status(f"找到 {total_files} 个PDF文件")
                    
                    success_files = batch_pdf_to_word(input_path, output_path)
                    self.append_status("=" * 70)
                    self.append_status(f"批量转换完成！")
                    self.append_status(f"总文件数: {total_files}")
                    self.append_status(f"成功转换: {len(success_files)}")
                    self.append_status(f"失败文件数: {total_files - len(success_files)}")
                    
                    if success_files:
                        self.append_status("成功转换的文件:")
                        for file in success_files:
                            self.append_status(f"  ✅ {os.path.basename(file)}")
                    
                    messagebox.showinfo("成功", f"批量转换完成！成功转换 {len(success_files)} 个文件")
                else:
                    # 单个文件转换
                    self.append_status(f"开始转换 {os.path.basename(input_path)}...")
                    result = pdf_to_word(input_path, output_path)
                    self.append_status("=" * 70)
                    self.append_status(f"转换完成！")
                    self.append_status(f"输出文件: {result}")
                    self.append_status(f"原文件已保留: {input_path}")
                    
                    # 显示文件大小信息
                    if os.path.exists(result):
                        pdf_size = os.path.getsize(input_path) / 1024 / 1024  # MB
                        word_size = os.path.getsize(result) / 1024 / 1024  # MB
                        self.append_status(f"文件大小: PDF {pdf_size:.2f} MB → Word {word_size:.2f} MB")
                    
                    messagebox.showinfo("成功", f"转换完成！输出文件: {result}")
        except Exception as e:
            error_msg = f"转换失败: {str(e)}"
            self.append_status("=" * 70)
            self.append_status(f"❌ {error_msg}")
            messagebox.showerror("转换失败", f"转换过程中出现错误: {str(e)}")
        finally:
            # 恢复UI状态
            self.progress_bar.stop()
            self.append_status(f"任务结束时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            self.append_status("=" * 70)
            self.convert_button.config(state=tk.NORMAL)

def main():
    root = tk.Tk()
    app = DocumentConverterGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
