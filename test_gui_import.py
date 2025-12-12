import importlib
import ofd2pdf_gui

print(f'PDF_TO_WPS_AVAILABLE in GUI: {ofd2pdf_gui.PDF_TO_WPS_AVAILABLE}')

# 重新加载模块并检查
importlib.reload(ofd2pdf_gui)
print(f'PDF_TO_WPS_AVAILABLE after reload: {ofd2pdf_gui.PDF_TO_WPS_AVAILABLE}')

# 测试直接导入pdf_to_wps
try:
    from ofdtopdf.converter import pdf_to_wps, batch_pdf_to_wps
    print("直接导入pdf_to_wps和batch_pdf_to_wps成功")
except ImportError as e:
    print(f"直接导入失败: {e}")
    import traceback
    traceback.print_exc()