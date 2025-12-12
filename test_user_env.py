import sys
print(f"当前Python版本: {sys.version}")
print(f"Python路径: {sys.executable}")
print(f"命令行参数: {sys.argv}")

# 检查pywin32导入
try:
    import pythoncom
    import win32com.client
    print("✅ pywin32导入成功")
except ImportError as e:
    print(f"❌ pywin32导入失败: {e}")
    import traceback
    traceback.print_exc()

# 检查OFD转PDF功能
try:
    from ofdtopdf.converter import ofd_to_pdf
    print("✅ ofd_to_pdf导入成功")
except ImportError as e:
    print(f"❌ ofd_to_pdf导入失败: {e}")

# 检查PDF转WPS功能
try:
    from ofdtopdf.converter import pdf_to_wps
    print("✅ pdf_to_wps导入成功")
except ImportError as e:
    print(f"❌ pdf_to_wps导入失败: {e}")
    import traceback
    traceback.print_exc()