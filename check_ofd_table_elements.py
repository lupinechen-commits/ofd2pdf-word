#!/usr/bin/env python3
"""
诊断脚本：分析 OFD 包（zip）中每页 Content.xml 是否包含可能表示表格线的元素。

用法:
    python check_ofd_table_elements.py path/to/file.ofd

输出：
 - 列出包内 Content.xml（每页）是否包含包含 Path/Rect/Boundary/Border/TextObject 标签
 - 打印首个匹配元素的片段（便于粘贴到聊天中供我进一步分析）
依赖: 仅 Python 标准库
"""
from __future__ import annotations
import sys
import zipfile
import os
import xml.etree.ElementTree as ET
from typing import List

def list_ofd_contents(ofd_path: str) -> List[str]:
    with zipfile.ZipFile(ofd_path, "r") as zf:
        return zf.namelist()

def find_content_xmls(names: List[str]) -> List[str]:
    # Content.xml 通常在 Doc_*/Pages/Page_*/Content.xml
    candidates = [n for n in names if n.lower().endswith("content.xml")]
    return sorted(candidates)

def scan_content_for_table_elements(ofd_path: str, content_paths: List[str]):
    with zipfile.ZipFile(ofd_path, "r") as zf:
        for cp in content_paths:
            print(f"\n-- {cp} --")
            data = zf.read(cp)
            try:
                root = ET.fromstring(data)
            except ET.ParseError as e:
                print("  无法解析 XML:", e)
                continue

            tags_of_interest = ("Path", "Rect", "Boundary", "Border", "Stroke", "Line", "Polygon", "PolyLine", "Canvas", "Graphic", "Draw")
            found = {}
            # walk tree, collect first few occurrences
            for elem in root.iter():
                tag = elem.tag
                # strip namespace if any
                if "}" in tag:
                    tag = tag.split("}", 1)[1]
                if tag in tags_of_interest:
                    lst = found.setdefault(tag, [])
                    # show element snippet (tag and attributes and short text)
                    snippet = {
                        "attrib": dict(elem.attrib),
                        "text": (elem.text or "").strip()[:200]
                    }
                    lst.append(snippet)
                    if sum(len(v) for v in found.values()) >= 10:
                        break

            if not found:
                print("  未发现 Path/Rect/Boundary/Border 相关标签 (可能表格线以其他方式定义或嵌入资源)。")
            else:
                for k, v in found.items():
                    print(f"  发现标签 {k} 共 {len(v)} 个（示例属性/文本）：")
                    for i, s in enumerate(v[:3], start=1):
                        print(f"    {i}. attrib={s['attrib']}, text_sample={repr(s['text'])[:120]}")
                print("  （若你愿意，请把上面某个 Content.xml 的完整片段粘过来，我可以根据具体 XML 建议更精确的修复。）")

def main():
    if len(sys.argv) != 2:
        print("用法: python check_ofd_table_elements.py path/to/file.ofd")
        sys.exit(2)
    ofd = sys.argv[1]
    if not os.path.isfile(ofd):
        print("未找到文件:", ofd)
        sys.exit(2)
    names = list_ofd_contents(ofd)
    print(f"OFD 包内文件总数: {len(names)}")
    content_paths = find_content_xmls(names)
    if not content_paths:
        print("未发现任何 Content.xml（请确认这是标准 OFD 文件）")
        sys.exit(0)
    print("检测到以下 Content.xml：")
    for c in content_paths:
        print(" -", c)
    scan_content_for_table_elements(ofd, content_paths)

if __name__ == "__main__":
    main()