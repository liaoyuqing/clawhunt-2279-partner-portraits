# -*- coding: utf-8 -*-
"""把交付 PDF 渲染成逐页 PNG，落到 docs/checks/render/，用于版式目检与留证。

用法: python scripts/render_preview.py [--dpi 96]
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PDF = ROOT / "deliverables" / "partner-portraits-and-boundaries.pdf"
OUT = ROOT / "docs" / "checks" / "render"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dpi", type=int, default=96)
    args = ap.parse_args()

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    if not PDF.exists():
        print("缺少 PDF: %s" % PDF)
        return 1

    import fitz  # PyMuPDF

    OUT.mkdir(parents=True, exist_ok=True)
    for old in OUT.glob("page-*.png"):
        old.unlink()

    doc = fitz.open(str(PDF))
    zoom = args.dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)
    print("=" * 60)
    print("渲染 PDF 为逐页 PNG")
    print("=" * 60)
    print("源文件: %s（%d 页，%.1f KB）" % (PDF.relative_to(ROOT), doc.page_count, PDF.stat().st_size / 1024))
    print("DPI: %d  ->  缩放 %.3f" % (args.dpi, zoom))
    print("")
    for idx, page in enumerate(doc, start=1):
        pix = page.get_pixmap(matrix=matrix)
        path = OUT / ("page-%02d.png" % idx)
        pix.save(str(path))
        print("  %-16s %4dx%-4d %7.1f KB  文本 %d 字符"
              % (path.name, pix.width, pix.height, path.stat().st_size / 1024,
                 len(page.get_text().strip())))
    doc.close()
    total = sum(p.stat().st_size for p in OUT.glob("page-*.png"))
    print("")
    print("共 %d 张，合计 %.1f KB，输出目录 %s" % (len(list(OUT.glob("page-*.png"))),
                                                total / 1024, OUT.relative_to(ROOT)))
    print("结论: PASS，全部页面渲染成功")
    return 0


if __name__ == "__main__":
    sys.exit(main())
