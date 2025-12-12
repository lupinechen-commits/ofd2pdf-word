import os
from ofdtopdf.converter import pdf_to_wps

# 测试真实PDF文件的转换
test_pdf = "工作通知：关于做好2025年产品质量监督工作的通知-ofd文件.pdf"
output_file = "test_result.wps"

print(f"测试文件: {test_pdf}")

if os.path.exists(test_pdf):
    print(f"✅ 测试文件存在")
    
    try:
        result = pdf_to_wps(test_pdf, output_file)
        print(f"✅ PDF转WPS成功: {result}")
        
        # 检查输出文件是否存在
        if os.path.exists(output_file):
            file_size = os.path.getsize(output_file) / 1024 / 1024  # MB
            print(f"✅ 输出文件已生成，大小: {file_size:.2f} MB")
        else:
            print(f"❌ 输出文件不存在")
            
        # 清理测试文件
        if os.path.exists(output_file):
            os.remove(output_file)
            print(f"清理测试文件: {output_file}")
            
    except Exception as e:
        print(f"❌ PDF转WPS失败: {e}")
        import traceback
        traceback.print_exc()
else:
    print(f"❌ 测试文件不存在: {test_pdf}")
    
print("测试完成")