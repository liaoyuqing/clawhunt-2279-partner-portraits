# -*- coding: utf-8 -*-
"""AC3 测试：交付文本不得出现真实机构名；虚构机构名必须在位。"""
from __future__ import annotations

import re
from pathlib import Path

import pytest
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "deliverables" / "partner-portraits-and-boundaries.docx"
FIXTURE = ROOT / "tests" / "fixtures" / "real_name_blacklist.txt"


def load_blacklist():
    assert FIXTURE.exists()
    rows = []
    for raw in FIXTURE.read_text(encoding="utf-8").splitlines():
        s = raw.strip()
        if s and not s.startswith("#"):
            rows.append(s)
    assert len(rows) >= 40, "黑名单条目过少，检查力不足: %d" % len(rows)
    return rows


def docx_text(path=DOCX):
    doc = Document(str(path))
    chunks = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    for section in doc.sections:
        for part in (section.header, section.footer):
            chunks.extend(p.text for p in part.paragraphs)
    return "\n".join(chunks)


def test_blacklist_loaded():
    assert len(load_blacklist()) >= 40


def test_no_real_institution_names():
    text = docx_text()
    hits = sorted({n for n in load_blacklist() if n in text})
    assert hits == [], "文档中出现真实机构名: %s" % hits


@pytest.mark.parametrize("name", ["澜图产业投资", "岫谷智造产业园", "衡序律师事务所",
                                  "明算财税事务所", "力行人力服务社"])
def test_fictional_names_present(name):
    assert name in docx_text()


def test_declaration_present():
    text = docx_text()
    assert "虚构" in text
    assert "与任何真实机构、真实项目无关" in text


def test_no_contact_patterns():
    text = docx_text()
    assert not re.search(r"1[3-9]\d{9}", text), "出现手机号样式数字"
    assert not re.search(r"[\w.+-]+@(?!example\.com)[\w-]+\.[a-z]{2,}", text), "出现邮箱地址"


def test_readme_also_clean():
    readme = ROOT / "README.md"
    assert readme.exists(), "README.md 缺失"
    text = readme.read_text(encoding="utf-8")
    hits = sorted({n for n in load_blacklist() if n in text})
    assert hits == [], "README 中出现真实机构名: %s" % hits


def test_markdown_source_clean():
    md = ROOT / "docs" / "partner-portraits.md"
    assert md.exists(), "Markdown 源缺失"
    text = md.read_text(encoding="utf-8")
    hits = sorted({n for n in load_blacklist() if n in text})
    assert hits == [], "Markdown 源中出现真实机构名: %s" % hits


def test_pdf_clean():
    """PDF 由 docx 转换而来，抽文本再扫一遍，确认转换没有引入异常内容。"""
    pdf_path = ROOT / "deliverables" / "partner-portraits-and-boundaries.pdf"
    assert pdf_path.exists()
    try:
        from pypdf import PdfReader
    except ImportError:  # pragma: no cover
        return
    reader = PdfReader(str(pdf_path))
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    hits = sorted({n for n in load_blacklist() if n in text})
    assert hits == [], "PDF 中出现真实机构名: %s" % hits