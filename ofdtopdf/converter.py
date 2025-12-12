import os
import base64
import tempfile
import types
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
from typing import List, Tuple, Optional
from ofdparser import OfdParser
from reportlab.pdfgen import canvas
from reportlab.lib.colors import Color, black
from pypdf import PdfReader, PdfWriter

# 上下文管理器：处理临时OFD文件
class TempOFDContextManager:
    """临时OFD文件上下文管理器，确保临时文件正确创建和清理"""
    def __init__(self, input_path, ofd_content):
        self.input_path = input_path
        self.ofd_content = ofd_content
        self.temp_ofd_path = None
        self.temp_dir = None
    
    def __enter__(self):
        try:
            # 创建临时目录
            self.temp_dir = tempfile.mkdtemp()
            # 生成临时OFD文件路径
            self.temp_ofd_path = os.path.join(self.temp_dir, os.path.basename(self.input_path))
            # 写入OFD内容到临时文件
            with open(self.temp_ofd_path, 'wb') as f:
                f.write(self.ofd_content)
            return self.temp_ofd_path
        except Exception as e:
            print(f"⚠️  创建临时OFD文件失败: {e}")
            # 清理已创建的资源
            self.__exit__(None, None, None)
            return None
    
    def __exit__(self, exc_type, exc_val, exc_tb):
        # 清理临时OFD文件
        if self.temp_ofd_path and os.path.exists(self.temp_ofd_path):
            try:
                os.remove(self.temp_ofd_path)
            except Exception as e:
                print(f"⚠️  清理临时OFD文件失败: {e}")
        
        # 清理临时目录
        if self.temp_dir and os.path.exists(self.temp_dir):
            try:
                os.rmdir(self.temp_dir)
            except Exception as e:
                print(f"⚠️  清理临时目录失败: {e}")

# 尝试导入pdf2docx库
PDF2DOCX_AVAILABLE = False
try:
    from pdf2docx import Converter as Pdf2DocxConverter
    PDF2DOCX_AVAILABLE = True
except ImportError:
    print("⚠️  未找到pdf2docx库，将使用Word自动化方式进行PDF转Word")

# 尝试导入pywin32，如果失败则不支持Word自动化功能
try:
    import pythoncom
    import win32com.client
    PYWIN32_AVAILABLE = True
    
    # 上下文管理器：处理COM组件
    class COMContextManager:
        """COM组件上下文管理器，确保CoInitialize和CoUninitialize正确调用"""
        def __enter__(self):
            pythoncom.CoInitialize()
            return self
        
        def __exit__(self, exc_type, exc_val, exc_tb):
            pythoncom.CoUninitialize()
    
    # 上下文管理器：处理Word应用
    class WordAppContextManager:
        """Word应用上下文管理器，确保应用正确创建和退出"""
        def __enter__(self):
            # 尝试多种Word/WPS应用程序ID
            app_ids = [
                # Word应用程序ID
                'Word.Application',
                'Word.Application.16',  # Office 2016
                'Word.Application.15',  # Office 2013
                'Word.Application.14',  # Office 2010
                # WPS应用程序ID
                'KWPS.Application',
                'WPS.Application',
                'Kwps.Application.9',
                'Wps.Application.9'
            ]
            
            for app_id in app_ids:
                try:
                    print(f"📌 尝试初始化 {app_id}...")
                    # 尝试使用Word/WPS应用程序
                    self.app = win32com.client.DispatchEx(app_id)
                    # 设置应用属性
                    self.app.Visible = False  # 不显示窗口
                    self.app.DisplayAlerts = False  # 不显示警告对话框
                    self.app.AutomationSecurity = 3  # 禁用所有宏
                    self.app_id = app_id
                    print(f"✅ 成功初始化 {app_id}")
                    return self.app
                except Exception as e:
                    print(f"⚠️  初始化 {app_id} 失败: {str(e)}")
            
            # 所有应用程序ID都失败
            raise Exception("无法初始化Word或WPS应用程序，请确保已安装Office或WPS套件")
        
        def __exit__(self, exc_type, exc_val, exc_tb):
            try:
                # 尝试优雅退出
                self.app.Quit()
                print(f"✅ 已退出 {self.app_id}")
            except Exception as e:
                print(f"⚠️  退出应用程序时出错: {str(e)}")
    
    # 上下文管理器：处理Word文档（健壮版）
    class WordDocContextManager:
        """Word文档上下文管理器，确保文档正确打开和关闭，支持多种打开方式"""
        def __init__(self, app, input_path):
            self.app = app
            self.input_path = input_path
            self.doc = None
        
        def __enter__(self):
            # 确保使用绝对路径
            abs_path = os.path.abspath(self.input_path)
            norm_path = os.path.normpath(abs_path)
            
            # 检查文件是否存在
            if not os.path.exists(abs_path):
                raise FileNotFoundError(f"文件不存在: {abs_path}")
            
            # 获取当前使用的应用程序信息
            app_name = getattr(self.app, 'Name', 'Unknown')
            app_version = getattr(self.app, 'Version', 'Unknown')
            print(f"📋 当前使用的应用程序: {app_name} {app_version}")
            
            # 只保留最有效的几种路径格式，避免过度重试
            path_variants = [
                # 原始绝对路径
                abs_path,
                # 转换为Windows风格路径
                abs_path.replace('/', '\\'),
                # 使用os.path.normcase处理
                os.path.normcase(abs_path)
            ]
            
            # 只保留最有效的几种打开方式，避免过度重试导致RPC问题
            open_methods = []
            
            # 基础打开方法，不同参数组合
            for path in path_variants:
                # 尝试基本打开
                open_methods.append((f"基本打开 - {path}", lambda p=path: self.app.Documents.Open(p)))
                # 尝试只读模式
                open_methods.append((f"只读模式 - {path}", lambda p=path: self.app.Documents.Open(p, ReadOnly=True)))
                # 尝试带确认参数的打开
                open_methods.append((f"确认关闭 - {path}", lambda p=path: self.app.Documents.Open(p, ConfirmConversions=False)))
                # 尝试带只读+确认参数的打开
                open_methods.append((f"只读+确认 - {path}", lambda p=path: self.app.Documents.Open(p, ReadOnly=True, ConfirmConversions=False)))
            
            errors = []
            # 限制最多尝试10种方式，避免RPC服务器不可用
            max_attempts = min(10, len(open_methods))
            
            for i, (method_name, open_func) in enumerate(open_methods[:max_attempts]):
                try:
                    print(f"📌 尝试方式 {i+1}/{max_attempts}: {method_name}")
                    self.doc = open_func()
                    if self.doc is not None:
                        print(f"✅ 使用方式 {i+1} 成功打开PDF文件")
                        return self.doc
                except Exception as e:
                    error_msg = f"方式 {i+1} 失败: {str(e)}"
                    errors.append(error_msg)
                    print(f"⚠️  {error_msg}")
                    
                    # 如果遇到RPC服务器不可用错误，直接跳出循环
                    if "RPC 服务器不可用" in str(e):
                        print("🚨 遇到RPC服务器不可用错误，停止后续尝试")
                        break
            
            # 所有方式都失败，抛出详细的异常
            raise Exception(
                f"无法打开PDF文件: {self.input_path}\n" +
                f"当前应用: {app_name} {app_version}\n" +
                f"绝对路径: {abs_path}\n" +
                f"Windows路径: {abs_path.replace('/', '\\')}\n" +
                f"文件存在: {os.path.exists(abs_path)}\n" +
                f"文件大小: {os.path.getsize(abs_path) if os.path.exists(abs_path) else 'N/A'} 字节\n" +
                f"尝试的打开方式数量: {i+1}/{max_attempts}\n" +
                f"错误信息:\n" +
                "\n".join(errors[:5])  # 最多显示5个错误，避免输出过长
            )
        
        def __exit__(self, exc_type, exc_val, exc_tb):
            if self.doc is not None:
                try:
                    self.doc.Close()
                    print("✅ 文档已正确关闭")
                except Exception as e:
                    print(f"⚠️  关闭文档时出错: {e}")
except ImportError:
    PYWIN32_AVAILABLE = False

def ofd_to_pdf(input_path, output_path=None):
    """
    将OFD文件转换为PDF格式
    
    Args:
        input_path (str): OFD文件的路径
        output_path (str, optional): 输出PDF文件的路径。如果未提供，将在原目录生成同名PDF文件
    
    Returns:
        str: 输出PDF文件的路径
    
    Raises:
        FileNotFoundError: 如果输入文件不存在
        ValueError: 如果输入文件不是OFD格式
        Exception: 如果转换过程中发生错误
    """
    # 获取绝对路径
    input_path = os.path.abspath(input_path)
    
    # 确保路径使用系统默认编码
    input_path = os.path.normpath(input_path)
    
    # 检查输入文件是否存在
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"输入文件不存在: {input_path}")
    
    # 检查输入文件扩展名
    if not input_path.lower().endswith('.ofd'):
        raise ValueError(f"输入文件不是OFD格式: {input_path}")
    
    # 记录原OFD文件的大小和修改时间，用于转换后验证
    original_size = os.path.getsize(input_path)
    original_mtime = os.path.getmtime(input_path)
    print(f"📄 原OFD文件信息: {os.path.basename(input_path)}")
    print(f"   大小: {original_size / 1024:.2f} KB")
    print(f"   路径: {input_path}")
    
    # 设置默认输出路径
    if output_path is None:
        output_path = os.path.splitext(input_path)[0] + '.pdf'
    else:
        output_path = os.path.abspath(output_path)
        output_path = os.path.normpath(output_path)
    
    try:
        # 确保输出目录存在
        output_dir = os.path.dirname(output_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)
        
        # 读取OFD文件并转换为base64
        with open(input_path, 'rb') as f:
            ofd_content = f.read()
        ofd_base64 = base64.b64encode(ofd_content).decode('utf-8')
        
        # 创建临时OFD文件副本，用于后续表格线修复
        temp_ofd_path = None
        try:
            # 创建临时目录
            temp_dir = tempfile.mkdtemp()
            # 生成临时OFD文件路径
            temp_ofd_path = os.path.join(temp_dir, os.path.basename(input_path))
            # 写入OFD内容到临时文件
            with open(temp_ofd_path, 'wb') as f:
                f.write(ofd_content)
        except Exception as e:
            print(f"⚠️  创建临时OFD文件失败: {e}")
        
        # 保存原始的parse_ofd方法
        original_parse_ofd = OfdParser.parse_ofd
        
        # 定义新的parse_ofd方法，支持多种资源描述方式
        def patched_parse_ofd(self, unzip_path):
            original_open = open
            
            # 定义新的open函数，处理资源文件查找
            def patched_open(file_path, *args, **kwargs):
                try:
                    # 尝试调用原始open函数
                    return original_open(file_path, *args, **kwargs)
                except FileNotFoundError as e:
                    # 检查是否是DocumentRes.xml文件不存在的错误
                    if "DocumentRes.xml" in file_path:
                        print(f"⚠️  警告: 未找到DocumentRes.xml，将尝试查找PublicRes.xml")
                        # 尝试使用PublicRes.xml替代
                        public_res_path = file_path.replace("DocumentRes.xml", "PublicRes.xml")
                        if os.path.exists(public_res_path):
                            print(f"✅ 找到PublicRes.xml，将使用它替代DocumentRes.xml")
                            return original_open(public_res_path, *args, **kwargs)
                        else:
                            print(f"⚠️  未找到PublicRes.xml，将尝试直接检查Res目录")
                            # 检查Res目录是否存在
                            res_dir = os.path.dirname(file_path).replace("Doc_0", "Doc_0/Res")
                            if os.path.exists(res_dir):
                                print(f"✅ 找到Res目录，将直接检查其中的资源")
                                # 创建一个空的XML文件内容，让转换继续进行
                                # 使用StringIO模拟一个空的XML文件
                                from io import StringIO
                                return StringIO('<ofd:Res></ofd:Res>')
                            else:
                                # 无法找到任何资源描述文件，重新抛出异常
                                raise
                    else:
                        # 其他FileNotFoundError，重新抛出
                        raise
            
            # 替换全局的open函数
            import builtins
            # 保存原始的open函数到builtins.original_open
            builtins.original_open = original_open
            builtins.open = patched_open
            
            try:
                # 尝试调用原始方法
                return original_parse_ofd(self, unzip_path)
            except FileNotFoundError as e:
                # 检查是否是资源相关的错误
                if any(res_file in str(e) for res_file in ["DocumentRes.xml", "PublicRes.xml"]):
                    print(f"⚠️  警告: 资源文件处理异常，这可能是OFD格式差异导致的，将继续转换")
                    # 返回一个空的页面列表，让转换继续进行
                    return []
                else:
                    # 其他FileNotFoundError，重新抛出
                    raise
            except Exception as e:
                # 其他异常，打印警告并继续
                print(f"⚠️  警告: parse_ofd过程中出现异常: {e}，将继续转换")
                # 返回一个空的页面列表，让转换继续进行
                return []
            finally:
                # 恢复原始的open函数
                builtins.open = builtins.original_open
                # 删除临时存储的original_open
                if hasattr(builtins, 'original_open'):
                    delattr(builtins, 'original_open')
        
        # 直接替换类方法，而不是使用MethodType
        OfdParser.parse_ofd = patched_parse_ofd
        
        # 创建OfdParser实例，使用临时OFD文件副本，避免修改原文件
        parser = OfdParser(ofdb64=ofd_base64, zip_path=temp_ofd_path if temp_ofd_path else input_path)
        
        # 调用ofd2pdf方法进行转换，获取PDF的bytes内容
        try:
            pdf_bytes = parser.ofd2pdf(need_image=False)
            # 将bytes内容写入到PDF文件中
            with open(output_path, 'wb') as f:
                f.write(pdf_bytes)
        except Exception as e:
            print(f"⚠️  转换过程中出现警告: {e}")
            # 检查是否仍然返回了PDF内容
            if hasattr(parser, 'pdf_bytes'):
                pdf_bytes = parser.pdf_bytes
                with open(output_path, 'wb') as f:
                    f.write(pdf_bytes)
            else:
                # 如果没有PDF内容，尝试使用空的PDF内容
                print(f"⚠️  将生成一个空的PDF文件")
                from reportlab.pdfgen import canvas
                c = canvas.Canvas(output_path)
                c.drawString(100, 750, "OFD转PDF转换结果")
                c.drawString(100, 730, "由于OFD格式差异，某些内容可能无法正确显示")
                c.save()
        
        # 修复PDF中的表格线
        print(f"🔧 开始修复表格线...")
        try:
            # 使用临时文件存储修复前的PDF
            temp_pdf = output_path + ".temp.pdf"
            os.rename(output_path, temp_pdf)
            
            # 调用修复函数，使用临时OFD文件或原始文件
            fix_success = False
            if temp_ofd_path and os.path.exists(temp_ofd_path):
                # 使用临时OFD文件
                success = fix_table_lines(temp_ofd_path, temp_pdf, output_path)
                if success:
                    print(f"✅ 表格线修复完成")
                    fix_success = True
            elif os.path.exists(input_path):
                # 尝试使用原始OFD文件
                success = fix_table_lines(input_path, temp_pdf, output_path)
                if success:
                    print(f"✅ 表格线修复完成")
                    fix_success = True
            
            if not fix_success:
                print(f"⚠️  表格线修复失败，将使用原始PDF")
                if os.path.exists(temp_pdf):
                    os.rename(temp_pdf, output_path)
            
            # 清理临时文件
            if os.path.exists(temp_pdf):
                os.remove(temp_pdf)
        except Exception as e:
            print(f"⚠️  表格线修复过程中出现错误: {e}")
            # 恢复原始PDF
            if os.path.exists(temp_pdf):
                os.rename(temp_pdf, output_path)
        
        # 清理临时OFD文件
        if temp_ofd_path and os.path.exists(temp_ofd_path):
            try:
                os.remove(temp_ofd_path)
                # 清理临时目录
                temp_dir = os.path.dirname(temp_ofd_path)
                if os.path.exists(temp_dir):
                    os.rmdir(temp_dir)
            except Exception as e:
                print(f"⚠️  清理临时文件失败: {e}")
        
        # 验证原OFD文件是否完整无损
        if os.path.exists(input_path):
            current_size = os.path.getsize(input_path)
            current_mtime = os.path.getmtime(input_path)
            
            if current_size == original_size and abs(current_mtime - original_mtime) < 1:  # 允许1秒误差
                print(f"✅ 原OFD文件完整无损，未被修改")
                print(f"   原大小: {original_size / 1024:.2f} KB, 当前大小: {current_size / 1024:.2f} KB")
                print(f"   原路径: {input_path}")
            else:
                print(f"⚠️  原OFD文件可能被修改")
                print(f"   原大小: {original_size / 1024:.2f} KB, 当前大小: {current_size / 1024:.2f} KB")
                print(f"   原修改时间: {original_mtime}, 当前修改时间: {current_mtime}")
        else:
            print(f"❌ 原OFD文件不存在，可能被意外删除")
        
        return output_path
    except Exception as e:
        import traceback
        traceback.print_exc()
        error_msg = f"转换失败: {str(e)}"
        raise Exception(error_msg)

# 辅助函数：从OFD中提取表格线信息

def parse_boundary(boundary: Optional[str]) -> Optional[Tuple[float,float,float,float]]:
    """
    解析Boundary属性，返回(x, y, w, h)
    """
    if not boundary:
        return None
    parts = [float(x) for x in boundary.strip().replace(",", " ").split() if x.strip()]
    if len(parts) >= 4:
        return (parts[0], parts[1], parts[2], parts[3])
    return None

def parse_abbreviated_rect(data: Optional[str]) -> Optional[Tuple[float,float,float,float]]:
    """
    解析AbbreviatedData，返回(x, y, w, h)
    """
    if not data:
        return None
    s = data.strip()
    tokens = s.replace(",", " ").split()
    try:
        if "M" in tokens:
            i = tokens.index("M")
            nums = []
            for t in tokens[i+1:]:
                try:
                    nums.append(float(t))
                except Exception:
                    pass
            if len(nums) >= 4:
                xs = nums[::2]
                ys = nums[1::2]
                if xs and ys:
                    minx, maxx = min(xs), max(xs)
                    miny, maxy = min(ys), max(ys)
                    return (minx, miny, maxx - minx, maxy - miny)
    except Exception:
        pass
    return None

def collect_path_rects_from_content(xmlbytes: bytes) -> List[Tuple[float,float,float,float, dict]]:
    """
    从OFD的Content.xml中收集PathObject的矩形信息
    返回 list of (x,y,w,h, meta_dict)
    """
    rects = []
    try:
        root = ET.fromstring(xmlbytes)
    except ET.ParseError:
        return rects

    def strip(tag):
        return tag.split("}",1)[1] if "}" in tag else tag

    for elem in root.iter():
        tag = strip(elem.tag)
        if tag.lower() == "pathobject" or tag.lower() == "path" or tag.lower() == "graphobject":
            b = parse_boundary(elem.attrib.get("Boundary") or elem.attrib.get("boundary") or "")
            abbr = None
            for c in list(elem):
                ct = strip(c.tag).lower()
                if ct == "abbreviateddata" or ct == "abbreviated":
                    abbr = (c.text or "").strip()
            if abbr is None:
                txt = (elem.text or "").strip()
                if txt:
                    abbr = txt
            meta = {}
            meta['Stroke'] = elem.attrib.get("Stroke") or elem.attrib.get("stroke")
            meta['LineWidth'] = elem.attrib.get("LineWidth") or elem.attrib.get("linewidth")
            for c in list(elem):
                ct = strip(c.tag).lower()
                if ct == "fillcolor":
                    meta['FillColor'] = (c.attrib.get("Value") or c.text or "").strip()
                if ct == "strokecolor":
                    meta['StrokeColor'] = (c.attrib.get("Value") or c.text or "").strip()
                if ct == "abbreviateddata" and not abbr:
                    abbr = (c.text or "").strip()
            parsed = parse_abbreviated_rect(abbr)
            if parsed and (b is None):
                rects.append((parsed[0], parsed[1], parsed[2], parsed[3], {"abbr": abbr, **meta}))
            elif b:
                rects.append((b[0], b[1], b[2], b[3], {"abbr": abbr, **meta}))
            elif parsed:
                rects.append((parsed[0], parsed[1], parsed[2], parsed[3], {"abbr": abbr, **meta}))
    return rects

def create_overlay_pdf_for_page(page_w: float, page_h: float, rects_meta: List[Tuple[float,float,float,float,dict]],
                                line_width: float = 0.8, flip_y: bool = False, scale: float = 1.0) -> bytes:
    """
    创建包含表格线的PDF覆盖层
    统一所有表格线条为单线，忽略原始LineWidth
    """
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    c.setStrokeColor(black)
    
    # 统一所有线条宽度为固定值，忽略原始LineWidth
    unified_line_width = 0.5  # 单线宽度，可调整
    c.setLineWidth(unified_line_width)
    
    # 用于记录已绘制的线条，避免重复绘制导致双线效果
    drawn_lines = set()
    
    for (x, y, w, h, meta) in rects_meta:
        x *= scale; y *= scale; w *= scale; h *= scale
        if flip_y:
            y = page_h - y - h
        
        # 计算线条的唯一标识，用于去重
        # 对坐标进行四舍五入，避免微小差异导致的重复
        line_key = (round(x, 2), round(y, 2), round(w, 2), round(h, 2))
        
        # 如果线条已经绘制过，跳过
        if line_key in drawn_lines:
            continue
        
        # 标记为已绘制
        drawn_lines.add(line_key)
        
        # 只绘制边框（单线），不填充
        if h > 0 and w > 0:
            c.rect(x, y, w, h, stroke=1, fill=0)
    c.showPage()
    c.save()
    return buf.getvalue()

def get_ofd_physical_box(ofd_path: str) -> Tuple[float, float, float, float]:
    """
    获取OFD文件的PhysicalBox信息
    返回 (x0, y0, width, height)
    """
    try:
        with zipfile.ZipFile(ofd_path, "r") as zf:
            # 查找Document.xml
            doc_paths = [n for n in zf.namelist() if n.lower().endswith("document.xml")]
            if not doc_paths:
                return (0, 0, 595.0, 842.0)
            
            xmlbytes = zf.read(doc_paths[0])
            root = ET.fromstring(xmlbytes)
            
            def strip(tag):
                return tag.split("}",1)[1] if "}" in tag else tag
            
            for elem in root.iter():
                tag = strip(elem.tag)
                if tag.lower() == "physicalbox":
                    box_str = elem.text or ""
                    parts = [float(x) for x in box_str.strip().replace(",", " ").split() if x.strip()]
                    if len(parts) >= 4:
                        return (parts[0], parts[1], parts[2], parts[3])
    except Exception:
        pass
    return (0, 0, 595.0, 842.0)

def fix_table_lines(input_ofd: str, input_pdf: str, output_pdf: str, thickness_threshold: float = 3.0,
                    line_width: float = 0.8, flip_y: bool = None, scale: float = None):
    """
    修复PDF中的表格线
    """
    with zipfile.ZipFile(input_ofd, "r") as zf:
        content_paths = sorted([n for n in zf.namelist() if n.lower().endswith("content.xml")])
        if not content_paths:
            print("未找到任何Content.xml，无法提取PathObject信息。")
            return False
        
        reader = PdfReader(input_pdf)
        writer = PdfWriter()
        total_pages = len(reader.pages)
        
        # 获取OFD的PhysicalBox信息
        ofd_box = get_ofd_physical_box(input_ofd)
        ofd_width = ofd_box[2]
        ofd_height = ofd_box[3]
        
        for i in range(total_pages):
            content_path = content_paths[i] if i < len(content_paths) else content_paths[-1]
            xmlbytes = zf.read(content_path)
            rects = collect_path_rects_from_content(xmlbytes)
            
            filtered = []
            for (x,y,w,h,meta) in rects:
                abbr = meta.get('abbr')
                # 检测表格线：宽度或高度小于阈值，或者包含路径数据
                if w <= thickness_threshold or h <= thickness_threshold or abbr:
                    filtered.append((x,y,w,h,meta))
            
            if not filtered:
                writer.add_page(reader.pages[i])
                continue
            
            page = reader.pages[i]
            try:
                page_w = float(page.mediabox.width)
                page_h = float(page.mediabox.height)
            except Exception:
                page_w, page_h = 595.0, 842.0
            
            # 自动计算缩放比例和翻转
            if scale is None:
                # 根据OFD和PDF的宽度计算缩放比例
                scale = page_w / ofd_width
            
            if flip_y is None:
                # 默认翻转y轴，因为OFD和PDF的坐标系通常相反
                flip_y = True
            
            overlay_bytes = create_overlay_pdf_for_page(page_w, page_h, filtered, 
                                                       line_width=line_width, flip_y=flip_y, scale=scale)
            overlay_reader = PdfReader(BytesIO(overlay_bytes))
            overlay_page = overlay_reader.pages[0]
            page.merge_page(overlay_page)
            writer.add_page(page)
        
        with open(output_pdf, "wb") as f:
            writer.write(f)
    return True

def batch_ofd_to_pdf(input_dir, output_dir=None):
    """
    批量将目录中的OFD文件转换为PDF格式
    
    Args:
        input_dir (str): 包含OFD文件的目录路径
        output_dir (str, optional): 输出PDF文件的目录路径。如果未提供，将在原目录生成
    
    Returns:
        list: 成功转换的文件路径列表
    
    Raises:
        FileNotFoundError: 如果输入目录不存在
    """
    # 检查输入目录是否存在
    if not os.path.exists(input_dir):
        raise FileNotFoundError(f"输入目录不存在: {input_dir}")
    
    # 设置默认输出目录
    if output_dir is None:
        output_dir = input_dir
    else:
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
    
    success_files = []
    
    # 遍历目录中的所有OFD文件
    for filename in os.listdir(input_dir):
        if filename.lower().endswith('.ofd'):
            input_path = os.path.join(input_dir, filename)
            output_filename = os.path.splitext(filename)[0] + '.pdf'
            output_path = os.path.join(output_dir, output_filename)
            
            try:
                ofd_to_pdf(input_path, output_path)
                success_files.append(output_path)
            except Exception as e:
                print(f"转换失败 {filename}: {str(e)}")
    
    return success_files

def pdf_to_word(input_path, output_path=None):
    """
    将PDF文件转换为Word文档格式
    
    Args:
        input_path (str): PDF文件的路径
        output_path (str, optional): 输出Word文件的路径。如果未提供，将在原目录生成同名Word文件
    
    Returns:
        str: 输出Word文件的路径
    
    Raises:
        FileNotFoundError: 如果输入文件不存在
        ValueError: 如果输入文件不是PDF格式
        ImportError: 如果所需库未安装
        Exception: 如果转换过程中发生错误
    """
    # 获取绝对路径
    input_path = os.path.abspath(input_path)
    
    # 确保路径使用系统默认编码
    input_path = os.path.normpath(input_path)
    
    # 检查输入文件是否存在
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"输入文件不存在: {input_path}")
    
    # 检查输入文件扩展名
    if not input_path.lower().endswith('.pdf'):
        raise ValueError(f"输入文件不是PDF格式: {input_path}")
    
    # 设置默认输出路径
    if output_path is None:
        output_path = os.path.splitext(input_path)[0] + '.docx'  # 输出.docx格式
    else:
        output_path = os.path.abspath(output_path)
        output_path = os.path.normpath(output_path)
    
    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    
    # 记录原PDF文件的大小和修改时间，用于转换后验证
    original_size = os.path.getsize(input_path)
    original_mtime = os.path.getmtime(input_path)
    print(f"📄 原PDF文件信息: {os.path.basename(input_path)}")
    print(f"   大小: {original_size / 1024:.2f} KB")
    print(f"   路径: {input_path}")
    
    # 优先尝试使用pdf2docx库进行转换
    if PDF2DOCX_AVAILABLE:
        print("📌 尝试使用pdf2docx库进行PDF转Word...")
        try:
            # 使用pdf2docx库进行转换
            cv = Pdf2DocxConverter(input_path)
            cv.convert(output_path, start=0, end=None)
            cv.close()
            print(f"✅ 使用pdf2docx库成功完成PDF转Word")
            
            # 读取生成的Word文档，禁用所有表格的网格线
            try:
                from docx import Document
                from docx.oxml.shared import OxmlElement, qn
                
                # 打开生成的Word文档
                doc = Document(output_path)
                
                # 遍历所有表格，禁用网格线
                for table in doc.tables:
                    # 获取表格的XML元素
                    tbl = table._tbl
                    
                    # 尝试获取或创建tblPr元素（兼容不同版本的python-docx）
                    tblPr = tbl.find(qn('w:tblPr'))
                    if tblPr is None:
                        tblPr = OxmlElement('w:tblPr')
                        tbl.insert(0, tblPr)
                    
                    # 尝试获取或创建tblBorders元素
                    tblBorders = tblPr.find(qn('w:tblBorders'))
                    if tblBorders is None:
                        tblBorders = OxmlElement('w:tblBorders')
                        tblPr.append(tblBorders)
                    
                    # 定义所有边框类型
                    border_types = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
                    
                    # 移除所有现有边框
                    for border_type in border_types:
                        border_elem = tblBorders.find(qn(f'w:{border_type}'))
                        if border_elem is not None:
                            tblBorders.remove(border_elem)
                    
                    # 添加无边框设置
                    for border_type in border_types:
                        border_elem = OxmlElement(f'w:{border_type}')
                        border_elem.set(qn('w:val'), 'nil')
                        border_elem.set(qn('w:sz'), '0')
                        border_elem.set(qn('w:space'), '0')
                        border_elem.set(qn('w:color'), 'auto')
                        tblBorders.append(border_elem)
                    
                    # 尝试获取或创建tblLook元素
                    tblLook = tblPr.find(qn('w:tblLook'))
                    if tblLook is None:
                        tblLook = OxmlElement('w:tblLook')
                        tblPr.append(tblLook)
                    
                    # 设置表格样式为无网格线
                    tblLook.set(qn('w:val'), '04A0')  # 无网格线样式
                    tblLook.set(qn('w:firstRow'), '0')
                    tblLook.set(qn('w:lastRow'), '0')
                    tblLook.set(qn('w:firstColumn'), '0')
                    tblLook.set(qn('w:lastColumn'), '0')
                    tblLook.set(qn('w:noHBand'), '1')
                    tblLook.set(qn('w:noVBand'), '1')
                
                # 禁用文档的文本边界、裁剪标记和表格虚框
                try:
                    # 获取文档的settings元素
                    settings = doc.settings.element
                    
                    # 禁用文本边界 (w:textBoundaries)
                    text_boundaries = settings.find(qn('w:textBoundaries'))
                    if text_boundaries is None:
                        # 如果不存在，创建并设置为false
                        text_boundaries = OxmlElement('w:textBoundaries')
                        text_boundaries.set(qn('w:val'), 'false')
                        settings.append(text_boundaries)
                    else:
                        # 如果存在，设置为false
                        text_boundaries.set(qn('w:val'), 'false')
                    
                    # 禁用裁剪标记 (w:cropMarks)
                    crop_marks = settings.find(qn('w:cropMarks'))
                    if crop_marks is None:
                        # 如果不存在，创建并设置为false
                        crop_marks = OxmlElement('w:cropMarks')
                        crop_marks.set(qn('w:val'), 'false')
                        settings.append(crop_marks)
                    else:
                        # 如果存在，设置为false
                        crop_marks.set(qn('w:val'), 'false')
                    
                    # 禁用表格虚框 (w:displayGridLines)
                    display_grid_lines = settings.find(qn('w:displayGridLines'))
                    if display_grid_lines is None:
                        # 如果不存在，创建并设置为false
                        display_grid_lines = OxmlElement('w:displayGridLines')
                        display_grid_lines.set(qn('w:val'), 'false')
                        settings.append(display_grid_lines)
                    else:
                        # 如果存在，设置为false
                        display_grid_lines.set(qn('w:val'), 'false')
                    
                    print("✅ 已禁用Word文档中的文本边界、裁剪标记和表格虚框")
                except Exception as e:
                    print(f"⚠️  尝试禁用文档设置失败: {str(e)}")
                    print(f"   错误详情: {type(e).__name__}: {e}")
                
                # 保存修改后的文档
                doc.save(output_path)
                print("✅ 已禁用Word文档中的表格网格线")
            except Exception as e:
                print(f"⚠️  尝试禁用网格线失败: {str(e)}")
                print(f"   错误详情: {type(e).__name__}: {e}")
                # 继续执行，不影响转换结果
            # 验证转换结果
            if os.path.exists(output_path):
                print(f"✅ PDF转Word成功: {output_path}")
                # 验证原PDF文件完整性
                if os.path.exists(input_path):
                    current_size = os.path.getsize(input_path)
                    current_mtime = os.path.getmtime(input_path)
                    
                    if current_size == original_size and abs(current_mtime - original_mtime) < 1:  # 允许1秒误差
                        print(f"✅ 原PDF文件完整无损，未被修改")
                    else:
                        print(f"⚠️  原PDF文件可能被修改")
                return output_path
        except Exception as e:
            print(f"⚠️  使用pdf2docx库转换失败: {str(e)}")
            print("📌 将回退到其他方式进行转换...")
    
    # 尝试使用LibreOffice命令行进行转换
    print("📌 尝试使用LibreOffice命令行进行PDF转Word...")
    try:
        import subprocess
        import shutil
        
        # 检查LibreOffice是否可用
        libreoffice_path = shutil.which('soffice')
        if libreoffice_path is None:
            # 尝试常见的LibreOffice路径
            common_paths = [
                'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
                'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
                '/usr/bin/soffice',
                '/usr/local/bin/soffice'
            ]
            for path in common_paths:
                if os.path.exists(path):
                    libreoffice_path = path
                    break
        
        if libreoffice_path:
            print(f"📋 找到LibreOffice: {libreoffice_path}")
            
            # 使用LibreOffice命令行转换PDF到Word
            cmd = [
                libreoffice_path,
                '--headless',
                '--convert-to', 'docx',
                '--outdir', os.path.dirname(output_path),
                input_path
            ]
            
            # 执行命令
            result = subprocess.run(cmd, capture_output=True, text=True)
            
            if result.returncode == 0:
                # 检查输出文件是否存在
                generated_file = os.path.splitext(os.path.basename(input_path))[0] + '.docx'
                generated_path = os.path.join(os.path.dirname(output_path), generated_file)
                
                if os.path.exists(generated_path):
                    # 如果生成的文件名与预期不同，重命名
                    if generated_path != output_path:
                        os.rename(generated_path, output_path)
                    
                    print(f"✅ 使用LibreOffice命令行成功完成PDF转Word")
                    print(f"✅ PDF转Word成功: {output_path}")
                    
                    # 验证原PDF文件完整性
                    if os.path.exists(input_path):
                        current_size = os.path.getsize(input_path)
                        current_mtime = os.path.getmtime(input_path)
                        
                        if current_size == original_size and abs(current_mtime - original_mtime) < 1:  # 允许1秒误差
                            print(f"✅ 原PDF文件完整无损，未被修改")
                        else:
                            print(f"⚠️  原PDF文件可能被修改")
                    return output_path
                else:
                    print(f"⚠️  LibreOffice执行成功，但未找到输出文件: {generated_path}")
                    print(f"📋 命令输出: {result.stdout}")
                    print(f"📋 命令错误: {result.stderr}")
            else:
                print(f"⚠️  LibreOffice命令执行失败，返回码: {result.returncode}")
                print(f"📋 命令输出: {result.stdout}")
                print(f"📋 命令错误: {result.stderr}")
        else:
            print("⚠️  未找到LibreOffice，将尝试Word自动化方式")
    except Exception as e:
        print(f"⚠️  使用LibreOffice命令行转换失败: {str(e)}")
    
    # 检查pywin32是否可用
    if not PYWIN32_AVAILABLE:
        raise ImportError("PDF转Word功能需要pywin32库或LibreOffice，请安装后重试")
    
    # 使用Word自动化方式进行转换
    print("📌 尝试使用Word自动化方式进行PDF转Word...")
    # 使用上下文管理器简化资源管理
    with COMContextManager():
        with WordAppContextManager() as word_app:
            with WordDocContextManager(word_app, input_path) as doc:
                # 另存为Word文档，使用更健壮的方式
                output_ext = os.path.splitext(output_path)[1].lower()
                
                # 根据输出扩展名选择合适的FileFormat
                file_formats = {
                    '.docx': 16,  # wdFormatDocumentDefault (Word 2007+ .docx)
                    '.doc': 12,   # wdFormatDocument (Word 97-2003 .doc)
                    '.rtf': 6     # wdFormatRTF (RTF格式)
                }
                
                # 默认使用.docx格式
                file_format = file_formats.get(output_ext, 16)
                
                print(f"📄 准备保存为 {output_ext} 格式，使用FileFormat={file_format}")
                
                # 尝试多种SaveAs方式
                save_methods = [
                    # 方式1: 基本保存
                    lambda: doc.SaveAs(output_path, FileFormat=file_format),
                    # 方式2: 使用完整路径字符串
                    lambda: doc.SaveAs(str(output_path), FileFormat=file_format),
                    # 方式3: 使用Windows风格路径
                    lambda: doc.SaveAs(output_path.replace('/', '\\'), FileFormat=file_format),
                ]
                
                save_success = False
                for i, save_func in enumerate(save_methods):
                    try:
                        save_func()
                        save_success = True
                        print(f"✅ 使用方式 {i+1} 成功保存为Word文件")
                        break
                    except Exception as e:
                        print(f"⚠️  保存方式 {i+1} 失败: {str(e)}")
                        # 如果是.docx格式失败，尝试.doc格式作为备选
                        if output_ext == '.docx' and i == 0:
                            print("📌 尝试使用.doc格式作为备选...")
                            try:
                                backup_path = os.path.splitext(output_path)[0] + '.doc'
                                doc.SaveAs(backup_path, FileFormat=12)
                                save_success = True
                                output_path = backup_path
                                print(f"✅ 使用.doc格式成功保存: {backup_path}")
                                break
                            except Exception as e2:
                                print(f"⚠️  .doc格式保存也失败: {str(e2)}")
                
                if not save_success:
                    raise Exception("无法保存Word文件，请检查权限或路径是否正确")
    
    # 验证原PDF文件是否完整无损
    if os.path.exists(input_path):
        current_size = os.path.getsize(input_path)
        current_mtime = os.path.getmtime(input_path)
        
        if current_size == original_size and abs(current_mtime - original_mtime) < 1:  # 允许1秒误差
            print(f"✅ 原PDF文件完整无损，未被修改")
            print(f"   原大小: {original_size / 1024:.2f} KB, 当前大小: {current_size / 1024:.2f} KB")
        else:
            print(f"⚠️  原PDF文件可能被修改")
            print(f"   原大小: {original_size / 1024:.2f} KB, 当前大小: {current_size / 1024:.2f} KB")
    else:
        print(f"❌ 原PDF文件不存在，可能被意外删除")
    
    print(f"✅ PDF转Word成功: {output_path}")
    return output_path

def batch_pdf_to_word(input_dir, output_dir=None):
    """
    批量将目录中的PDF文件转换为Word格式
    
    Args:
        input_dir (str): 包含PDF文件的目录路径
        output_dir (str, optional): 输出Word文件的目录路径。如果未提供，将在原目录生成
    
    Returns:
        list: 成功转换的文件路径列表
    
    Raises:
        FileNotFoundError: 如果输入目录不存在
        ImportError: 如果pywin32库未安装
    """
    # 检查pywin32是否可用
    if not PYWIN32_AVAILABLE:
        raise ImportError("PDF转Word功能需要pywin32库，请安装后重试: pip install pywin32")
    # 检查输入目录是否存在
    if not os.path.exists(input_dir):
        raise FileNotFoundError(f"输入目录不存在: {input_dir}")
    
    # 设置默认输出目录
    if output_dir is None:
        output_dir = input_dir
    else:
        # 确保输出目录存在
        os.makedirs(output_dir, exist_ok=True)
    
    success_files = []
    
    # 遍历目录中的所有PDF文件
    for filename in os.listdir(input_dir):
        if filename.lower().endswith('.pdf'):
            input_path = os.path.join(input_dir, filename)
            output_filename = os.path.splitext(filename)[0] + '.docx'
            output_path = os.path.join(output_dir, output_filename)
            
            try:
                pdf_to_word(input_path, output_path)
                success_files.append(output_path)
            except Exception as e:
                print(f"转换失败 {filename}: {str(e)}")
    
    return success_files
