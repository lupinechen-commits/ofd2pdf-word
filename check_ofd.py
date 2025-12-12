#!/usr/bin/env python3
"""
小工具：检查 OFD 文件内部资源与 cv2 依赖
用法:
    python check_ofd.py path/to/file.ofd

输出：
 - 是否能 import cv2（以及建议的 pip 安装命令）
 - 列出 OFD(zip) 内文件清单的前若干条（帮助快速定位资源）
 - 查找名为 DocumentRes.xml 的所有匹配项并打印其路径
 - 列出可能的资源目录（Res/Resource/Document/Resources 等）
"""
from __future__ import annotations
import sys
import os
import zipfile
import argparse
import traceback

def check_cv2():
    try:
        import cv2  # type: ignore
        print("✓ cv2 (OpenCV) 已安装，可用于图片处理。")
        return True
    except Exception as e:
        print("⚠️  未检测到 cv2 (OpenCV)。如果需要处理图片，建议安装：")
        print("   - 对于服务器/无 GUI 环境：pip install opencv-python-headless")
        print("   - 对于桌面环境：pip install opencv-python")
        print("   也可以使用 Pillow 作为轻量替代：pip install Pillow")
        return False

def list_ofd_contents(ofd_path: str, max_show: int = 50):
    try:
        with zipfile.ZipFile(ofd_path, 'r') as zf:
            names = zf.namelist()
            print(f"\nOFD 包内文件总数: {len(names)}，前 {min(len(names), max_show)} 项：")
            for i, n in enumerate(names[:max_show], start=1):
                print(f"  {i:3d}. {n}")
            return names
    except zipfile.BadZipFile:
        print("错误: 该文件似乎不是一个标准的 ZIP 包 (OFD 文件通常是 zip 格式)。")
    except Exception:
        print("读取 OFD 时发生异常：")
        traceback.print_exc()
    return []

def find_documentres(names: list[str]):
    matches = [n for n in names if os.path.basename(n).lower() == "documentres.xml".lower()]
    if matches:
        print("\n找到 DocumentRes.xml 的位置：")
        for m in matches:
            print("  - " + m)
    else:
        print("\n⚠️ 未在 OFD 包中找到 DocumentRes.xml（按文件名匹配）。")
    return matches

def heuristics_resources(names: list[str]):
    suspects = []
    lower = [n.lower() for n in names]
    candidate_dirs = set()
    for n in names:
        ln = n.lower()
        # 常见资源目录名
        for token in ("/res/", "/resource/", "/resources/", "/document/res/", "/document/resource/"):
            if token in ln:
                candidate_dirs.add(os.path.dirname(n))
    if candidate_dirs:
        print("\n可能的资源目录（由名称启发式推断）：")
        for d in sorted(candidate_dirs)[:20]:
            print("  - " + d)
    else:
        print("\n未显著检测到常见资源目录（Res/Resource）。你可以查看包内完整清单以进一步诊断。")
    # 列出所有 xml 文件，供进一步检查
    xmls = [n for n in names if n.lower().endswith(".xml")]
    print(f"\n包内 XML 文件总数: {len(xmls)}，前 20 项：")
    for x in xmls[:20]:
        print("  - " + x)
    return candidate_dirs, xmls

def main():
    parser = argparse.ArgumentParser(description="检查 OFD 内容与 cv2 依赖的简易工具")
    parser.add_argument("ofd", help="OFD 文件路径 (.ofd)")
    args = parser.parse_args()

    ofd_path = args.ofd
    if not os.path.isfile(ofd_path):
        print(f"错误: 未找到文件: {ofd_path}")
        sys.exit(2)

    print(f"检查文件: {ofd_path}")
    has_cv2 = check_cv2()

    names = list_ofd_contents(ofd_path)
    if not names:
        print("无法列出 OFD 内容，停止。")
        sys.exit(3)

    matches = find_documentres(names)
    heuristics_resources(names)

    if not has_cv2:
        print("\n建议：如果你看到缺少图片/缩略图相关的错误，先尝试安装 opencv：")
        print("  pip install opencv-python-headless   # 无 GUI 环境")
        print("或")
        print("  pip install opencv-python            # 含 GUI 的桌面环境")
    else:
        print("\n注意：即便安装了 cv2，若 DocumentRes.xml 确实不存在，脚本仍需处理资源路径差异。")

    if not matches:
        print("\n下一步排查建议：")
        print(" - 打开 OFD 包内的 XML 列表（上面有 XML 文件清单），查找是否有类似于 DocumentResource.xml / DocRes.xml / Resources.xml 的文件名")
        print(" - 有些 OFD 把资源放在 Document/DocumentRes.xml 或 Res/DocumentRes.xml 等路径，脚本应改为在所有子目录中查找 DocumentRes.xml")
        print(" - 如果资源以图片文件直接存放（例如 /Res/Image/xxx.png），脚本可以在没有 DocumentRes.xml 的情况下直接基于文件后缀处理图片")
    else:
        print("\n如果你仍然遇到转换问题，请把上面找到的 DocumentRes.xml 路径粘贴给我，我可以帮你改写转换脚本去读取正确位置。")

if __name__ == "__main__":
    main()