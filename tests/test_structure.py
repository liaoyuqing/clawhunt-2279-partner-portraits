# -*- coding: utf-8 -*-
"""结构测试：三张画像卡、每卡五栏目、边界说明齐备。"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "deliverables" / "partner-portraits-and-boundaries.docx"
PDF = ROOT / "deliverables" / "partner-portraits-and-boundaries.pdf"

FIELDS = ["与平台合作的动机", "能提供给会员的价值", "希望获得的回报", "合作形式", "可能的冲突与边界"]


@pytest.fixture(scope="module")
def doc():
    assert DOCX.exists(), "交付物 docx 不存在: %s" % DOCX
    return Document(str(DOCX))


@pytest.fixture(scope="module")
def grids(doc):
    return [[[c.text.strip() for c in row.cells] for row in t.rows] for t in doc.tables]


@pytest.fixture(scope="module")
def card_tables(grids):
    """五栏目画像表：首列是「栏目」，共 6 行（表头 + 5 栏目）。"""
    return [g for g in grids if [r[0] for r in g][:1] == ["栏目"] and len(g) == 6]


def test_deliverables_exist():
    assert DOCX.exists() and DOCX.stat().st_size > 20_000
    assert PDF.exists() and PDF.stat().st_size > 100_000


def test_three_cards(card_tables):
    assert len(card_tables) == 3, "画像卡数量应为 3，实际 %d" % len(card_tables)


@pytest.mark.parametrize("index,code", [(0, "A"), (1, "B"), (2, "C")])
def test_card_has_five_fields(card_tables, index, code):
    cols = [r[0] for r in card_tables[index]]
    assert cols == ["栏目"] + FIELDS, "卡片 %s 栏目不符: %s" % (code, cols)


@pytest.mark.parametrize("index,code", [(0, "A"), (1, "B"), (2, "C")])
def test_card_fields_not_empty(card_tables, index, code):
    for row in card_tables[index][1:]:
        assert len(row[1]) >= 20, "卡片 %s 栏目「%s」内容过短" % (code, row[0])


@pytest.mark.parametrize("index,code", [(0, "A"), (1, "B"), (2, "C")])
def test_card_boundary_has_negative_clause(card_tables, index, code):
    boundary = card_tables[index][-1]
    assert boundary[0] == "可能的冲突与边界"
    assert any(k in boundary[1] for k in ("不", "不得", "回避", "披露")), "卡片 %s 边界缺少约束性表述" % code
    assert len(boundary[1]) >= 60


def test_boundary_chapter_present(doc):
    paras = [p.text.strip() for p in doc.paragraphs]
    assert any("合作边界说明" in p for p in paras)


def test_six_principles(grids):
    principles = ["不背书", "不代决策", "数据最小化", "不涉资金", "冲突披露", "可退出"]
    hits = [g for g in grids if [r[0] for r in g][1:] == principles]
    assert len(hits) == 1


def test_behavior_matrix(grids):
    matrix = [g for g in grids if len(g) == 8 and len(g[0]) == 4 and g[0][0] == "行为"]
    assert len(matrix) == 1
    cells = [c for row in matrix[0][1:] for c in row[1:]]
    assert all(c[:1] in ("P", "F") for c in cells), cells


def test_no_placeholder_words(doc):
    text = "\n".join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text += "\n" + cell.text
    for word in ("占位", "TODO", "lorem ipsum", "Lorem ipsum", "待补充"):
        assert word not in text, "出现占位词: %s" % word


def test_selfcheck_scripts_pass():
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    for script in ("scripts/check_structure.py", "scripts/check_real_names.py"):
        proc = subprocess.run([sys.executable, script], cwd=str(ROOT), env=env,
                              capture_output=True, text=True, encoding="utf-8", errors="replace")
        assert proc.returncode == 0, "%s 自检失败:\n%s\n%s" % (script, proc.stdout, proc.stderr)