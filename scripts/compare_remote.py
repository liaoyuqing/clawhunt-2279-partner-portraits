# -*- coding: utf-8 -*-
"""比对本地与远端归档中的 docx 文本内容（docx 二进制含构建时间戳，逐字节比对会误报）。

用法: python scripts/compare_remote.py <解包后的仓库根目录>
"""
from __future__ import annotations

import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]


def text_of(path: Path) -> str:
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            parts.extend(c.text for c in row.cells)
    return "\n".join(parts)


def main() -> int:
    if len(sys.argv) < 2:
        print("用法: python scripts/compare_remote.py <远端解包目录>")
        return 2
    remote = Path(sys.argv[1])
    pairs = [
        ("deliverables/partner-portraits-and-boundaries.docx", "docx 正文"),
        ("deliverables/partner-portraits-and-boundaries.pdf", None),
        ("README.md", "README"),
        ("docs/partner-portraits.md", "Markdown 版"),
        ("docs/checks/structure-check.txt", "结构自检输出"),
    ]
    ok = True
    for rel, kind in pairs:
        lp, rp = ROOT / rel, remote / rel
        if not rp.exists():
            print("  [FAIL] 远端缺失 %s" % rel)
            ok = False
            continue
        if kind == "docx 正文":
            a, b = text_of(lp), text_of(rp)
            same = a == b
            print("  [%s] %-42s 文本 %d / %d 字符" % ("PASS" if same else "FAIL", rel, len(a), len(b)))
        elif kind is None:
            print("  [info] %-42s %d / %d 字节（PDF 二进制，按字节）"
                  % (rel, lp.stat().st_size, rp.stat().st_size))
            continue
        else:
            a = lp.read_text(encoding="utf-8").strip()
            b = rp.read_text(encoding="utf-8").strip()
            same = a == b
            print("  [%s] %-42s 内容 %d / %d 字符" % ("PASS" if same else "FAIL", rel, len(a), len(b)))
        ok = ok and same
    print("")
    print("结论: " + ("PASS，本地与远端交付内容一致" if ok else "FAIL，存在内容差异"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
