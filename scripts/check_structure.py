# -*- coding: utf-8 -*-
"""交付物结构自检：三张画像卡、每卡五栏目、合作边界说明齐备。

用法: python scripts/check_structure.py [--out docs/checks/structure-check.txt]
退出码 0 表示全部断言通过；1 表示有断言失败（输出中列出失败项）。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parents[1]

# Windows 控制台默认 GBK，自检输出含大量中文；统一改为 UTF-8，保证管道与日志可读。
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:  # pragma: no cover - 老版本 Python 无 reconfigure
    pass
DOCX = ROOT / "deliverables" / "partner-portraits-and-boundaries.docx"
PDF = ROOT / "deliverables" / "partner-portraits-and-boundaries.pdf"

FIELDS = ["与平台合作的动机", "能提供给会员的价值", "希望获得的回报", "合作形式", "可能的冲突与边界"]
CARD_CODES = ["A", "B", "C"]
PRINCIPLES = ["不背书", "不代决策", "数据最小化", "不涉资金", "冲突披露", "可退出"]

lines = []
failures = []


def say(text=""):
    lines.append(text)
    print(text)


def check(cond, label, detail=""):
    if cond:
        say("  [PASS] " + label)
    else:
        say("  [FAIL] " + label + (("  -> " + detail) if detail else ""))
        failures.append(label)


def cell_grids(path):
    doc = Document(str(path))
    grids = []
    for table in doc.tables:
        grids.append([[c.text.strip() for c in row.cells] for row in table.rows])
    return grids


def paragraphs(path):
    doc = Document(str(path))
    return [p.text.strip() for p in doc.paragraphs if p.text.strip()]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="docs/checks/structure-check.txt")
    args = ap.parse_args()

    say("=" * 68)
    say("结构自检 · partner-portraits-and-boundaries.docx")
    say("=" * 68)

    say("\n[1] 文件存在性")
    check(DOCX.exists(), "docx 存在: deliverables/partner-portraits-and-boundaries.docx")
    check(PDF.exists(), "pdf 存在: deliverables/partner-portraits-and-boundaries.pdf")
    if DOCX.exists():
        say("       docx 字节数: %d" % DOCX.stat().st_size)
    if PDF.exists():
        say("       pdf  字节数: %d" % PDF.stat().st_size)
    if not DOCX.exists():
        say("\n结论: FAIL（docx 缺失，后续检查中止）")
        return 1

    grids = cell_grids(DOCX)
    paras = paragraphs(DOCX)
    all_text = "\n".join(paras + ["\n".join("\t".join(r) for r in g) for g in grids])

    say("\n[2] AC1 三类伙伴各一张画像卡")
    field_col = []
    for g in grids:
        first_col = [r[0] for r in g]
        if first_col[:1] == ["栏目"] and len(first_col) == 6:
            field_col.append(first_col[1:])
    check(len(field_col) == 3, "五栏目画像表数量 == 3", "实际 %d" % len(field_col))
    for idx, code in enumerate(CARD_CODES):
        found = any(("画像卡 %s" % code) in p for p in paras)
        check(found, "存在卡片标题「画像卡 %s」" % code)

    say("\n[3] AC1 每卡固定五个栏目且内容非空")
    card_grids = [g for g in grids if [row[0] for row in g][:1] == ["栏目"] and len(g) == 6]
    for idx, cols in enumerate(field_col):
        code = CARD_CODES[idx] if idx < len(CARD_CODES) else "?"
        check(cols == FIELDS, "卡片 %s 栏目顺序 == 五栏目" % code, "实际 %s" % cols)
        body = [row[1] for row in card_grids[idx][1:]]
        empties = [FIELDS[i] for i, v in enumerate(body) if len(v) < 20]
        check(not empties, "卡片 %s 五栏目内容均 >=20 字" % code, "过短: %s" % empties)

    say("\n[4] AC2 每类都写明合作边界")
    for idx, cols in enumerate(field_col):
        code = CARD_CODES[idx] if idx < len(CARD_CODES) else "?"
        boundary_text = [row[1] for row in card_grids[idx][1:]][4]
        hit = any(k in boundary_text for k in ("不背书", "不承诺", "不代", "不做", "不得", "不替"))
        check(hit and len(boundary_text) >= 60, "卡片 %s「可能的冲突与边界」包含否定式约定" % code,
              "长度 %d" % len(boundary_text))
    check(any("合作边界说明" in p for p in paras), "存在「5 合作边界说明」章节")
    principle_tables = [g for g in grids if [r[0] for r in g][1:] == PRINCIPLES]
    check(len(principle_tables) == 1, "六条通用原则表存在且齐全", "命中 %d" % len(principle_tables))
    matrix = [g for g in grids if len(g) == 8 and len(g[0]) == 4 and g[0][0] == "行为"]
    check(len(matrix) == 1, "三方行为边界矩阵存在（8 行 4 列）", "命中 %d" % len(matrix))
    if matrix:
        cells = [c for row in matrix[0][1:] for c in row[1:]]
        check(all(c[:1] in ("P", "F") for c in cells), "矩阵单元格取值为 P 或 F",
              "异常: %s" % [c for c in cells if c[:1] not in ("P", "F")])
        say("       P 单元格 %d 个 / F 单元格 %d 个" % (sum(1 for c in cells if c[:1] == "P"),
                                                     sum(1 for c in cells if c[:1] == "F")))
    check("冲突处理流程" in all_text and "违规分级与处置" in all_text, "冲突处理流程与违规分级齐备")

    say("\n[5] 交付物完整性")
    check(all_text.count("表 A-") >= 1 and all_text.count("表 B-") >= 1, "卡片与附录表格编号连续")
    check("虚构示例文档" in all_text, "含虚构声明")
    check(all_text.count("合作边界") >= 3, "「合作边界」在全文多处出现（含附录对照）")
    placeholder = [w for w in ("占位", "TODO", "lorem ipsum", "Lorem ipsum", "待补充", "XXX") if w in all_text]
    check(not placeholder, "无占位词", "命中: %s" % placeholder)
    tl = sum(len(p) for p in paras)
    say("       正文字符数（段落，不含表格）: %d" % tl)
    say("       表格数: %d / 段落数: %d" % (len(grids), len(paras)))

    say("\n" + "=" * 68)
    if failures:
        say("结论: FAIL，%d 项断言未通过: %s" % (len(failures), "; ".join(failures)))
        code = 1
    else:
        say("结论: PASS，全部断言通过（3 张卡 × 5 栏目 + 边界说明）")
        code = 0
    say("=" * 68)

    out = ROOT / args.out
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n已写入 %s" % out.relative_to(ROOT))
    return code


if __name__ == "__main__":
    sys.exit(main())