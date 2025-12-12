#!/usr/bin/env python3
"""
全面扫描 OFD(zip) 中所有 XML 文件，查找可能与表格线/边框/画笔/线相关的线索。

用法:
    python check_ofd_border_attrs.py path/to/file.ofd

输出内容（逐个 XML 文件）：
 - 文件路径
 - 出现次数最多的若干属性名（按文件统计）
 - 包含关键词的属性名与示例值（关键词包括 border/stroke/pen/line/table/rect/boundary/width/colour/colour/brush 等）
 - 含有数值序列（可能是坐标或 boundary）的元素文本或属性示例
 - 若包含 PublicRes.xml / DocumentRes.xml，会单独高亮
依赖: 仅 Python 标准库
"""
from __future__ import annotations
import sys
import zipfile
import os
import re
import collections
import xml.etree.ElementTree as ET
from typing import List

KEYWORDS = ("border", "stroke", "pen", "line", "table", "rect", "boundary", "bbox", "box", "width", "color", "colour", "brush", "stroke-width", "line-width", "lineWidth", "dash")

NUM_PATTERN = re.compile(r"[-+]?\d+(\.\d+)?(?:[eE][-+]?\d+)?")

def list_xml_files(zf: zipfile.ZipFile) -> List[str]:
    return [n for n in zf.namelist() if n.lower().endswith(".xml")]

def analyze_xml_bytes(path: str, data: bytes):
    try:
        root = ET.fromstring(data)
    except ET.ParseError as e:
        return {"parse_error": str(e)}

    attr_counter = collections.Counter()
    hits = []
    numeric_value_hits = []
    # walk elements
    for elem in root.iter():
        # tag name (strip namespace)
        tag = elem.tag
        if "}" in tag:
            tag = tag.split("}",1)[1]
        # attributes
        for k, v in elem.attrib.items():
            attr_counter[k] += 1
            lowk = k.lower()
            lowv = (v or "").lower()
            # keyword in attr name or value?
            for kw in KEYWORDS:
                if kw in lowk or kw in lowv:
                    hits.append({"tag": tag, "attr": k, "value": v})
                    break
            # numeric-looking attribute value?
            if NUM_PATTERN.search(v or "") and ("/" in v or " " in v or "," in v or len(NUM_PATTERN.findall(v or "")) >= 2):
                numeric_value_hits.append({"tag": tag, "attr": k, "value": v})
        # element text
        txt = (elem.text or "").strip()
        if txt:
            lowtxt = txt.lower()
            for kw in KEYWORDS:
                if kw in lowtxt:
                    hits.append({"tag": tag, "attr": "(text)", "value": txt})
                    break
            if NUM_PATTERN.search(txt) and ("," in txt or " " in txt or len(NUM_PATTERN.findall(txt)) >= 2):
                numeric_value_hits.append({"tag": tag, "attr": "(text)", "value": txt})
    return {
        "attr_counts": attr_counter,
        "keyword_hits": hits,
        "numeric_hits": numeric_value_hits,
    }

def pretty_print_analysis(name: str, analysis: dict):
    print(f"\n-- {name} --")
    if "parse_error" in analysis:
        print("  无法解析 XML:", analysis["parse_error"])
        return
    attr_counts = analysis["attr_counts"]
    print(f"  属性总类数量: {len(attr_counts)}，出现频次前 10：")
    for k, cnt in attr_counts.most_common(10):
        print(f"    {k}: {cnt}")
    kh = analysis["keyword_hits"]
    nh = analysis["numeric_hits"]
    if kh:
        print(f"  包含关键词的属性/文本（最多展示前 20）：共 {len(kh)} 条")
        for i, s in enumerate(kh[:20], start=1):
            val = s['value']
            if len(val) > 160:
                val = val[:160] + "..."
            print(f"    {i}. <{s['tag']}> {s['attr']} = {repr(val)}")
    else:
        print("  未在属性名/属性值/文本中检测到关键词（border/stroke/pen/...）")
    if nh:
        print(f"  包含可能的数值序列（坐标/边界等）示例，共 {len(nh)} 条（前 20）：")
        for i, s in enumerate(nh[:20], start=1):
            val = s['value']
            if len(val) > 160:
                val = val[:160] + "..."
            print(f"    {i}. <{s['tag']}> {s['attr']} = {repr(val)}")
    else:
        print("  未检测到明显的数值序列（可能没有以属性或元素文本存放边界坐标）")

def main():
    if len(sys.argv) != 2:
        print("用法: python check_ofd_border_attrs.py path/to/file.ofd")
        sys.exit(2)
    ofd_path = sys.argv[1]
    if not os.path.isfile(ofd_path):
        print("未找到文件:", ofd_path)
        sys.exit(2)
    with zipfile.ZipFile(ofd_path, "r") as zf:
        xmls = list_xml_files(zf)
        print(f"OFD 包内 XML 文件数: {len(xmls)}")
        # prioritize PublicRes.xml / DocumentRes.xml / Doc_*/Document.xml / Content.xml
        priority = []
        for candidate in ("DocumentRes.xml", "PublicRes.xml", "Document.xml"):
            for n in xmls:
                if os.path.basename(n).lower() == candidate.lower():
                    priority.append(n)
        # add all Content.xml first
        content_xmls = [n for n in xmls if os.path.basename(n).lower() == "content.xml"]
        priority.extend(content_xmls)
        # then rest
        rest = [n for n in xmls if n not in priority]
        ordered = priority + rest
        for name in ordered:
            try:
                data = zf.read(name)
            except Exception as e:
                print(f"\n-- {name} --")
                print("  读取失败:", e)
                continue
            analysis = analyze_xml_bytes(name, data)
            pretty_print_analysis(name, analysis)

if __name__ == "__main__":
    main()