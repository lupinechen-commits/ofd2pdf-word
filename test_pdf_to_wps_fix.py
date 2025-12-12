import sys
import os

# 测试修复后的pdf_to_wps函数
print("测试修复后的pdf_to_wps函数...")

try:
    from ofdtopdf.converter import pdf_to_wps
    
    # 测试不存在的文件
    test_file = "不存在的文件.pdf"
    output_file = "test_output.wps"
    
    print(f"测试打开不存在的文件: {test_file}")
    try:
        result = pdf_to_wps(test_file, output_file)
        print(f"❌ 预期失败，但成功转换: {result}")
    except Exception as e:
        print(f"✅ 正确处理了不存在的文件: {e}")
    
    # 清理测试文件
    if os.path.exists(output_file):
        os.remove(output_file)
        print(f"清理测试文件: {output_file}")
    
    print("测试完成")
    
except ImportError as e:
    print(f"无法导入pdf_to_wps函数: {e}")
    import traceback
    traceback.print_exc()