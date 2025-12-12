import sys
print(f"Python版本: {sys.version}")
print(f"Python路径: {sys.executable}")

try:
    import pythoncom
    import win32com.client
    print("✅ pythoncom和win32com.client导入成功")
    PYWIN32_AVAILABLE = True
except ImportError as e:
    print(f"❌ 导入失败: {e}")
    PYWIN32_AVAILABLE = False

print(f"PYWIN32_AVAILABLE: {PYWIN32_AVAILABLE}")

# 测试PDF转WPS导入
try:
    from ofdtopdf.converter import pdf_to_wps
    print("✅ pdf_to_wps导入成功")
except ImportError as e:
    print(f"❌ pdf_to_wps导入失败: {e}")
    import traceback
    traceback.print_exc()