# -*- coding: utf-8 -*-
"""快速检测 PDF：页数、大小、页面尺寸、文字层字符数（判断文字版 / 扫描版）。

用法: python check_pdf.py 书.pdf [书2.pdf ...]
依赖: pip install pypdf
"""
import os
import sys

try:
    from pypdf import PdfReader
except ImportError:
    raise SystemExit("缺少 pypdf，请运行: pip install pypdf")


def inspect(path):
    r = PdfReader(path)
    n = len(r.pages)
    size_mb = os.path.getsize(path) / 1e6
    step = max(1, n // 5)
    samples = []
    for i in range(0, n, step):
        try:
            samples.append(len((r.pages[i].extract_text() or "").strip()))
        except Exception:
            samples.append(0)
    avg = sum(samples) // max(1, len(samples))
    box = r.pages[0].mediabox
    w_cm = float(box.width) / 72 * 2.54
    h_cm = float(box.height) / 72 * 2.54
    kind = "文字版" if avg >= 80 else "扫描版/无文字层"
    print(f"{os.path.basename(path)}")
    print(f"  页数={n}  大小={size_mb:.1f}MB  页面={w_cm:.1f}×{h_cm:.1f}cm")
    print(f"  抽样文字层字符数={samples}  均值={avg}  → {kind}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("用法: python check_pdf.py 书.pdf [书2.pdf ...]")
    for p in sys.argv[1:]:
        try:
            inspect(p)
        except Exception as e:
            print(f"{p}: ERROR {e}")
