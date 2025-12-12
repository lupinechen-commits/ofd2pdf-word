#!/usr/bin/env python3
import argparse
import os
from ofdtopdf.converter import ofd_to_pdf, batch_ofd_to_pdf, pdf_to_word, batch_pdf_to_word

def main():
    parser = argparse.ArgumentParser(description='文档转换工具 - 支持OFD转PDF、PDF转Word')
    
    # 添加位置参数
    parser.add_argument('input', help='输入文件或目录路径')
    
    # 添加可选参数
    parser.add_argument('-o', '--output', help='输出文件或目录路径')
    parser.add_argument('-b', '--batch', action='store_true', help='批量转换目录中的文件')
    parser.add_argument('-t', '--type', choices=['ofd2pdf', 'pdf2word'], default='ofd2pdf', 
                        help='转换类型: ofd2pdf (OFD转PDF), pdf2word (PDF转Word)')
    parser.add_argument('-v', '--version', action='version', version='docconverter 1.0.2')
    
    args = parser.parse_args()
    
    try:
        if args.type == 'ofd2pdf':
            # OFD转PDF转换
            if args.batch:
                # 批量转换模式
                if not os.path.isdir(args.input):
                    print(f"错误: {args.input} 不是目录")
                    return 1
                
                output_dir = args.output if args.output else args.input
                success_files = batch_ofd_to_pdf(args.input, output_dir)
                print(f"成功转换 {len(success_files)} 个OFD文件到PDF")
                for file in success_files:
                    print(f"  - {os.path.basename(file)}")
            else:
                # 单个文件转换模式
                if not os.path.isfile(args.input):
                    print(f"错误: {args.input} 不是文件")
                    return 1
                
                if not args.input.lower().endswith('.ofd'):
                    print(f"错误: {args.input} 不是OFD文件")
                    return 1
                
                output_file = args.output if args.output else None
                result = ofd_to_pdf(args.input, output_file)
                print(f"成功转换OFD到PDF: {result}")
        elif args.type == 'pdf2word':
            # PDF转Word转换
            if args.batch:
                # 批量转换模式
                if not os.path.isdir(args.input):
                    print(f"错误: {args.input} 不是目录")
                    return 1
                
                output_dir = args.output if args.output else args.input
                success_files = batch_pdf_to_word(args.input, output_dir)
                print(f"成功转换 {len(success_files)} 个PDF文件到Word")
                for file in success_files:
                    print(f"  - {os.path.basename(file)}")
            else:
                # 单个文件转换模式
                if not os.path.isfile(args.input):
                    print(f"错误: {args.input} 不是文件")
                    return 1
                
                if not args.input.lower().endswith('.pdf'):
                    print(f"错误: {args.input} 不是PDF文件")
                    return 1
                
                output_file = args.output if args.output else None
                result = pdf_to_word(args.input, output_file)
                print(f"成功转换PDF到Word: {result}")
        
        return 0
    except Exception as e:
        print(f"错误: {str(e)}")
        return 1

if __name__ == '__main__':
    exit(main())
