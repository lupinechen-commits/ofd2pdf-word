#!/usr/bin/env python3
"""
overlay_from_pathobjects.py

从 OFD 的 PathObject（以及 Boundary / AbbreviatedData）推断表格线/窄矩形并叠加到已生成的 PDF。

用法:
    pip install reportlab pypdf
    python overlay_from_pathobjects.py input.ofd generated.pdf output_fixed.pdf

可选参数:
    --thickness-threshold FLOAT   把高度或宽度小于该值（OFD坐标单位）视为“线”，默认 3.0
    --line-width FLOAT            绘制时使用的线宽（pt），默认 0.8
    --flip-y                      如果 overlay 显示上下颠倒，可启用（将 y -> page_h - y - h）
    --scale FLOAT                 若坐标需要缩放（例如 OFD 单位与 PDF 单位不一致），可设置缩放倍数，默认 1.0

注意:
 - 脚本做 best-effort：假定转换器生成的 PDF 使用与 OFD Content.xml 相同的坐标系或可通过 --scale/--flip-y 调整。
 - 若你愿意，把原始 OFD 的 Document.xml 中 PhysicalBox 信息和生成 PDF 的尺寸告诉我，我可以帮你确定 scale/flip 的默认值。
"""
from __future__ import annotations
import sys
import os
import zipfile
import xml.etree.ElementTree as ET
from typing import List, Tuple, Optional
from io import BytesIO
import argparse
from reportlab.pdfgen import canvas
from reportlab.lib.colors import Color, black
from pypdf import PdfReader, PdfWriter

NUMS = lambda s: [float(x) for x in s.strip().replace(",", " ").split() if x.strip()]

def parse_boundary(boundary: Optional[str]) -> Optional[Tuple[float,float,float,float]]:
    if not boundary:
        return None
    parts = NUMS(boundary)
    if len(parts) >= 4:
        x, y, w, h = parts[0], parts[1], parts[2], parts[3]
        return (x, y, w, h)
    return None

def parse_abbreviated_rect(data: Optional[str]) -> Optional[Tuple[float,float,float,float]]:
    """
    简单解析 AbbreviatedData 里类似 'M 0 0 L W 0 L W H L 0 H C' 的矩形形式
    返回 (x0,y0,w,h) 假定 path 相对坐标从 (0,0) 开始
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
                    w = maxx - minx
                    h = maxy - miny
                    return (minx, miny, w, h)
    except Exception:
        pass
    return None

def collect_path_rects_from_content(xmlbytes: bytes) -> List[Tuple[float,float,float,float, dict]]:
    """
    返回 list of (x,y,w,h, meta_dict)
    meta_dict may include Stroke(bool), FillColor, StrokeColor, LineWidth, AbbrData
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
        if tag.lower() == "pathobject" or tag.lower() == "path":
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
            meta['LineWidth'] = elem.attrib.get("LineWidth") or elem.attrib.get("linewidth") or elem.attrib.get("LineWidth")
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
                x0,y0,w0,h0 = parsed
                if b:
                    bx,by,bw,bh = b
                    rects.append((bx + x0, by + y0, w0, h0, {"abbr": abbr, **meta}))
                else:
                    rects.append((x0, y0, w0, h0, {"abbr": abbr, **meta}))
            elif b:
                rects.append((b[0], b[1], b[2], b[3], {"abbr": abbr, **meta}))
            else:
                if parsed:
                    rects.append((parsed[0], parsed[1], parsed[2], parsed[3], {"abbr": abbr, **meta}))
    return rects

def create_overlay_pdf_for_page(page_w: float, page_h: float, rects_meta: List[Tuple[float,float,float,float,dict]],
                                line_width: float = 0.8, flip_y: bool = False, scale: float = 1.0) -> bytes:
    buf = BytesIO()
    c = canvas.Canvas(buf, pagesize=(page_w, page_h))
    # only set stroke color here; do not call setFillColor(None) (reportlab doesn't accept None)
    c.setStrokeColor(black)
    for (x, y, w, h, meta) in rects_meta:
        x *= scale; y *= scale; w *= scale; h *= scale
        if flip_y:
            y = page_h - y - h
        lw = line_width
        if meta.get('LineWidth'):
            try:
                lw = float(meta['LineWidth'])
            except Exception:
                pass
        c.setLineWidth(lw)
        color_val = meta.get('StrokeColor') or meta.get('FillColor')
        if color_val:
            parts = [p for p in color_val.replace(",", " ").split() if p.strip()]
            try:
                nums = [float(x)/255.0 for x in parts[:3]]
                if len(nums) >= 3:
                    c.setStrokeColor(Color(nums[0], nums[1], nums[2]))
            except Exception:
                c.setStrokeColor(black)
        else:
            c.setStrokeColor(black)
        if h <= 0 or w <= 0:
            continue
        c.rect(x, y, w, h, stroke=1, fill=0)
    c.showPage()
    c.save()
    return buf.getvalue()

def overlay_pdf(original_pdf_path: str, ofd_path: str, out_pdf_path: str, thickness_threshold: float = 3.0,
                line_width: float = 0.8, flip_y: bool = False, scale: float = 1.0):
    with zipfile.ZipFile(ofd_path, "r") as zf:
        names = zf.namelist()
        content_paths = sorted([n for n in names if n.lower().endswith("content.xml")])
        if not content_paths:
            print("未找到任何 Content.xml，无法提取 PathObject 信息。")
            return
        reader = PdfReader(original_pdf_path)
        writer = PdfWriter()
        total_pages = len(reader.pages)
        for i in range(total_pages):
            content_path = content_paths[i] if i < len(content_paths) else content_paths[-1]
            xmlbytes = zf.read(content_path)
            rects = collect_path_rects_from_content(xmlbytes)
            filtered = []
            for (x,y,w,h,meta) in rects:
                abbr = meta.get('abbr')
                cond = False
                if w <= thickness_threshold or h <= thickness_threshold:
                    cond = True
                if abbr:
                    cond = True
                if cond:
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
            overlay_bytes = create_overlay_pdf_for_page(page_w, page_h, filtered, line_width=line_width, flip_y=flip_y, scale=scale)
            overlay_reader = PdfReader(BytesIO(overlay_bytes))
            overlay_page = overlay_reader.pages[0]
            orig = reader.pages[i]
            orig.merge_page(overlay_page)
            writer.add_page(orig)
        with open(out_pdf_path, "wb") as f:
            writer.write(f)
    print("叠加完成，写出:", out_pdf_path)

def parse_args():
    p = argparse.ArgumentParser(description="从 OFD 的 PathObject 中推断表格线并叠加到 PDF")
    p.add_argument("ofd", help="输入 OFD 文件 (.ofd)")
    p.add_argument("pdf_in", help="已生成的 PDF（表格线缺失）")
    p.add_argument("pdf_out", help="输出修复后的 PDF")
    p.add_argument("--thickness-threshold", type=float, default=3.0, help="把高度或宽度小于该值视为线（OFD 单位），默认 3.0")
    p.add_argument("--line-width", type=float, default=0.8, help="绘制线条时使用的线宽（pt），默认 0.8")
    p.add_argument("--flip-y", action="store_true", help="如果 overlay 显示上下颠倒，启用此选项")
    p.add_argument("--scale", type=float, default=1.0, help="坐标缩放因子（若 OFD 坐标与 PDF 单位不一致），默认 1.0")
    return p.parse_args()

def main():
    args = parse_args()
    if not os.path.isfile(args.ofd):
        print("OFD 文件不存在:", args.ofd); sys.exit(2)
    if not os.path.isfile(args.pdf_in):
        print("输入 PDF 不存在:", args.pdf_in); sys.exit(2)
    overlay_pdf(args.pdf_in, args.ofd, args.pdf_out, thickness_threshold=args.thickness_threshold,
                line_width=args.line_width, flip_y=args.flip_y, scale=args.scale)

if __name__ == '__main__':
    main()