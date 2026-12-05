# -*- coding: utf-8 -*-
"""根据 content/partner-portraits.json 生成 Word 文档（三张画像卡 + 合作边界说明）。"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "content" / "partner-portraits.json"
OUT = ROOT / "deliverables" / "partner-portraits-and-boundaries.docx"

FONT = "微软雅黑"
INK = RGBColor(0x1A, 0x1A, 0x1A)
BLUE = RGBColor(0x1F, 0x38, 0x64)
GREY = RGBColor(0x59, 0x59, 0x59)
ACCENT = "1F3864"
HEAD_FILL = "E8EDF5"
ALT_FILL = "F6F8FB"
BOX_FILL = "F2F5FA"


def cn(run, size=None, bold=None, color=None, italic=None):
    run.font.name = FONT
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color


def para(container, text="", size=10.5, bold=False, color=INK, align=None,
         space_before=0, space_after=6, indent_chars=0.0, line=1.5, italic=False,
         keep_with_next=False):
    p = container.add_paragraph()
    pf = p.paragraph_format
    if keep_with_next:
        pf.keep_with_next = True
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if indent_chars:
        pf.first_line_indent = Pt(size * indent_chars)
    if align is not None:
        p.alignment = align
    if text:
        run = p.add_run(text)
        cn(run, size=size, bold=bold, color=color, italic=italic)
    return p


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def cell_margins(cell, top=90, bottom=90, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement("w:" + tag)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tcPr.append(mar)


def table_borders(table, color="C9D3E4", size=6):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def fixed_layout(table, widths_cm):
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for row in table.rows:
        for idx, width in enumerate(widths_cm):
            row.cells[idx].width = Cm(width)
    for idx, width in enumerate(widths_cm):
        table.columns[idx].width = Cm(width)


def write_cell(cell, text, size=9.5, bold=False, color=INK, align=None, line=1.35):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    cn(run, size=size, bold=bold, color=color)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    trPr.append(header)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def add_field(p, instr, size=9, color=GREY):
    run = p.add_run()
    cn(run, size=size, color=color)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(qn("xml:space"), "preserve")
    instr_el.text = " %s " % instr
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr_el)
    run._r.append(end)


def bottom_rule(p, color=ACCENT, size=12):
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "6")
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    pPr.append(borders)


def heading(doc, text, level=1, new_page=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.keep_with_next = True
    if new_page:
        pf.page_break_before = True
    if level == 1:
        pf.space_before = Pt(20)
        pf.space_after = Pt(9)
        run = p.add_run(text)
        cn(run, size=16, bold=True, color=BLUE)
        bottom_rule(p, color="C9D3E4", size=8)
    else:
        pf.space_before = Pt(13)
        pf.space_after = Pt(6)
        run = p.add_run(text)
        cn(run, size=12.5, bold=True, color=BLUE)
    pf.line_spacing = 1.3
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run(text)
    cn(run, size=8.5, color=GREY)
    return p


def build(data):
    doc = Document()

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.4)
    sec.top_margin = Cm(2.4)
    sec.bottom_margin = Cm(2.2)
    sec.header_distance = Cm(1.3)
    sec.footer_distance = Cm(1.3)

    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hp.add_run("会员空间平台 · 合作伙伴画像卡与合作边界说明   S1-BRAND-004")
    cn(hrun, size=8, color=GREY)

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    frun = fp.add_run("第 ")
    cn(frun, size=9, color=GREY)
    add_field(fp, "PAGE")
    frun2 = fp.add_run(" 页 / 共 ")
    cn(frun2, size=9, color=GREY)
    add_field(fp, "NUMPAGES")
    frun3 = fp.add_run(" 页    ·    虚构示例文档，不涉及任何真实机构")
    cn(frun3, size=9, color=GREY)

    meta = data["meta"]

    # ---------------- 封面 ----------------
    for _ in range(3):
        para(doc, "", space_after=0)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run("会员空间平台")
    cn(run, size=13, bold=True, color=GREY)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("合作伙伴画像卡")
    cn(run, size=30, bold=True, color=BLUE)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run("与合作边界说明")
    cn(run, size=30, bold=True, color=BLUE)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(meta["subtitle"])
    cn(run, size=13, color=RGBColor(0x33, 0x33, 0x33))
    bottom_rule(p, color=ACCENT, size=14)

    para(doc, "", space_after=14)

    info = doc.add_table(rows=4, cols=2)
    table_borders(info, color="DCE3EF", size=4)
    fixed_layout(info, [3.6, 11.6])
    rows = [
        ("文档编号", meta["doc_id"]),
        ("版本 / 日期", "%s    %s" % (meta["version"], meta["date"])),
        ("编制", meta["owner"]),
        ("用途", meta["scope"]),
    ]
    for idx, (k, v) in enumerate(rows):
        write_cell(info.rows[idx].cells[0], k, size=9.5, bold=True, color=BLUE)
        shade(info.rows[idx].cells[0], HEAD_FILL)
        write_cell(info.rows[idx].cells[1], v, size=9.5)
        for c in info.rows[idx].cells:
            cell_margins(c)

    para(doc, "", space_after=18)

    box = doc.add_table(rows=1, cols=1)
    table_borders(box, color="C9D3E4", size=6)
    fixed_layout(box, [15.6])
    c = box.rows[0].cells[0]
    shade(c, BOX_FILL)
    cell_margins(c, top=140, bottom=140, left=180, right=180)
    c.text = ""
    p0 = c.paragraphs[0]
    p0.paragraph_format.space_after = Pt(4)
    r0 = p0.add_run("关于本文档的说明")
    cn(r0, size=9.5, bold=True, color=BLUE)
    p1 = c.add_paragraph()
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.45
    r1 = p1.add_run(data["declaration"])
    cn(r1, size=9, color=RGBColor(0x33, 0x33, 0x33))

    # ---------------- 阅读指引 ----------------
    heading(doc, "阅读指引", 1, new_page=True)
    para(doc, "本文档面向三类读者：负责伙伴准入与席位评审的运营人员、负责活动排期与权益打包的会员服务人员、以及需要向会员解释合作关系的对外沟通人员。全文按「先看卡片、再看边界、最后查对照表」的顺序组织。",
         indent_chars=0, space_after=8)
    guide = doc.add_table(rows=5, cols=2)
    table_borders(guide)
    fixed_layout(guide, [3.4, 11.8])
    heads = ["章节", "读什么、什么时候读"]
    for i, h in enumerate(heads):
        write_cell(guide.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(guide.rows[0].cells[i], ACCENT)
    guide_rows = [
        ("第 1 章 概述", "三类伙伴的角色定位、与平台的关系边界、以及本批画像的使用方式；新同事先读这一章。"),
        ("第 2—4 章 画像卡", "每类伙伴一张卡，固定五个栏目：合作动机、会员价值、期望回报、合作形式、冲突与边界；招商洽谈与活动提案时直接引用。"),
        ("第 5 章 合作边界", "通用原则、三方行为矩阵、冲突处理流程与违规分级；对外承诺前必须核对的唯一依据。"),
        ("附录 A—B", "虚构声明与名词表、验收标准逐条对照；交付验收与后续版本修订时使用。"),
    ]
    for idx, (k, v) in enumerate(guide_rows, start=1):
        write_cell(guide.rows[idx].cells[0], k, size=9.5, bold=True, color=BLUE)
        write_cell(guide.rows[idx].cells[1], v, size=9.5)
        if idx % 2 == 1:
            for c in guide.rows[idx].cells:
                shade(c, ALT_FILL)
        for c in guide.rows[idx].cells:
            cell_margins(c)
    for c in guide.rows[0].cells:
        cell_margins(c)
    repeat_header(guide.rows[0])
    caption(doc, "表 1 阅读路径")

    # ---------------- 第 1 章 ----------------
    heading(doc, "1  概述", 1)
    heading(doc, "1.1  从场地运营方到资源连接平台", 2)
    para(doc, "会员空间平台服务约 100 家会员企业，正在把收入结构从「租金 + 工位」转向「会员权益 + 资源对接」。这个转变带来一个直接问题：平台能自己交付的服务是有限的，场地、活动、政策信息可以自营，但投融资、政策申报、法律财税人力这些专业事项必须借助外部伙伴。伙伴不是供应商，也不是渠道，而是与平台共同服务同一批会员的第三类角色。",
         indent_chars=2, space_after=8)
    para(doc, "因此本批画像要解决的不是「找谁合作」，而是「合作时各自要什么、能给什么、在哪里会撞车」。三类伙伴的诉求差异很大：投资机构要项目源，园区要企业流动的线索与服务半径，专业服务商要付费转化与专业形象。把它们放进同一套会员权益体系，如果没有事先写清边界，最先出问题的往往不是能力，而是预期。",
         indent_chars=2, space_after=8)

    heading(doc, "1.2  三类伙伴速览", 2)
    para(doc, "下表把三张画像卡的骨架并排放在一起，便于比较三类伙伴在同一件事上的差异。详细内容见第 2 至第 4 章。",
         indent_chars=2, space_after=8)
    overview = doc.add_table(rows=4, cols=5)
    table_borders(overview)
    fixed_layout(overview, [2.3, 3.2, 3.5, 3.1, 3.5])
    heads = ["编号", "伙伴类型", "核心诉求", "主要给会员的价值", "最容易冲突的点"]
    for i, h in enumerate(heads):
        write_cell(overview.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
                   align=WD_ALIGN_PARAGRAPH.CENTER)
        shade(overview.rows[0].cells[i], ACCENT)
    rows = [
        ("A", "投资机构", "稳定项目源与退出通道", "闭门项目诊所、融资准备度评估", "投资承诺与数据越界"),
        ("B", "产业园区 / 政府服务窗口", "去化载体、扩大服务半径", "政策申报辅导、场地与选址资源", "政策承诺与线索竞价"),
        ("C", "专业服务商", "付费转化与专业形象", "免费初诊、模板库、专题工作坊", "服务质量背书与排他委托"),
    ]
    for idx, row in enumerate(rows, start=1):
        for j, val in enumerate(row):
            write_cell(overview.rows[idx].cells[j], val, size=9.5, bold=(j == 0),
                       color=BLUE if j == 0 else INK,
                       align=WD_ALIGN_PARAGRAPH.CENTER if j == 0 else None)
            if idx % 2 == 0:
                shade(overview.rows[idx].cells[j], ALT_FILL)
            cell_margins(overview.rows[idx].cells[j])
    for c in overview.rows[0].cells:
        cell_margins(c)
    repeat_header(overview.rows[0])
    caption(doc, "表 2 三类伙伴速览（虚构设定）")

    heading(doc, "1.3  使用方式与更新节奏", 2)
    para(doc, "画像卡在三个场景中使用：其一，伙伴准入评审，用五个栏目逐条对照候选伙伴的自述，缺项即视为信息不足；其二，权益打包，把三条「能提供给会员的价值」按季度排进会员权益清单，避免同一时期三类伙伴同时占用会员时间；其三，对外沟通，回答会员「你们和这家机构是什么关系」时，统一引用第 5 章的边界表述，不使用「推荐」「认证」一类措辞。",
         indent_chars=2, space_after=8)
    para(doc, "画像卡随合作复盘更新，默认每半年修订一次；单张卡片修订不影响其他卡片。任何对「冲突与边界」栏目的修改，必须同时更新第 5 章的行为矩阵，两者不允许出现不一致的表述。",
         indent_chars=2, space_after=6)

    # ---------------- 画像卡 ----------------
    for card in data["cards"]:
        heading(doc, "%s  画像卡 %s：%s" % ({"A": "2", "B": "3", "C": "4"}[card["code"]], card["code"], card["title"]), 1, new_page=True)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run("伙伴编号 %s ｜ %s" % (card["code"], card["type"]))
        cn(r, size=9.5, bold=True, color=GREY)

        para(doc, card["one_liner"], indent_chars=2, space_after=10)

        ft = doc.add_table(rows=len(card["facts"]), cols=2)
        table_borders(ft, color="DCE3EF", size=4)
        fixed_layout(ft, [4.2, 11.0])
        for idx, (k, v) in enumerate(card["facts"]):
            write_cell(ft.rows[idx].cells[0], k, size=9, bold=True, color=BLUE)
            shade(ft.rows[idx].cells[0], HEAD_FILL)
            write_cell(ft.rows[idx].cells[1], v, size=9, line=1.28)
            for c in ft.rows[idx].cells:
                cell_margins(c, top=70, bottom=70)
        caption(doc, "表 %s-%d %s 基本信息（虚构设定）" % (card["code"], 1, card["codename"]))

        pairs = list(card["fields"].items())
        t = doc.add_table(rows=len(pairs) + 1, cols=2)
        table_borders(t)
        fixed_layout(t, [3.5, 11.7])
        write_cell(t.rows[0].cells[0], "栏目", size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
                   align=WD_ALIGN_PARAGRAPH.CENTER)
        write_cell(t.rows[0].cells[1], "内容", size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        for c in t.rows[0].cells:
            shade(c, ACCENT)
            cell_margins(c)
        for idx, (k, v) in enumerate(pairs, start=1):
            write_cell(t.rows[idx].cells[0], k, size=9, bold=True, color=BLUE)
            shade(t.rows[idx].cells[0], HEAD_FILL)
            write_cell(t.rows[idx].cells[1], v, size=9, line=1.26)
            for c in t.rows[idx].cells:
                cell_margins(c, top=70, bottom=70)
            no_split(t.rows[idx])
        repeat_header(t.rows[0])
        caption(doc, "表 %s-%d %s 五栏目画像（本单验收要点）" % (card["code"], 2, card["codename"]))


    # ---------------- 第 5 章 ----------------
    heading(doc, "5  合作边界说明", 1, new_page=True)
    para(doc, "本章是三类伙伴共用的边界约定。画像卡中的「冲突与边界」栏目是本章在具体伙伴上的投影，两者冲突时以本章为准，并按 5.4 的流程发起修订。",
         indent_chars=2, space_after=8)

    heading(doc, "5.1  六条通用原则", 2)
    b = data["boundary"]["principles"]
    pt = doc.add_table(rows=len(b) + 1, cols=2)
    table_borders(pt)
    fixed_layout(pt, [3.0, 12.2])
    for i, h in enumerate(["原则", "具体约定"]):
        write_cell(pt.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(pt.rows[0].cells[i], ACCENT)
        cell_margins(pt.rows[0].cells[i])
    for idx, (k, v) in enumerate(b, start=1):
        write_cell(pt.rows[idx].cells[0], k, size=9.5, bold=True, color=BLUE)
        shade(pt.rows[idx].cells[0], HEAD_FILL)
        write_cell(pt.rows[idx].cells[1], v, size=9.5)
        for c in pt.rows[idx].cells:
            cell_margins(c)
        no_split(pt.rows[idx])
    repeat_header(pt.rows[0])
    caption(doc, "表 5-1 合作边界六条通用原则")

    heading(doc, "5.2  三方行为矩阵", 2)
    para(doc, "矩阵把「谁可以做什么」落到可检查的动作上。P 表示允许，F 表示禁止；留空的格子表示由双方在单场合约中另行约定。",
         indent_chars=2, space_after=8, keep_with_next=True)
    m = data["boundary"]["matrix"]
    mt = doc.add_table(rows=len(m["rows"]) + 1, cols=4)
    table_borders(mt)
    fixed_layout(mt, [7.0, 2.9, 2.9, 2.4])
    for i, h in enumerate(m["header"]):
        write_cell(mt.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
                   align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
        shade(mt.rows[0].cells[i], ACCENT)
        cell_margins(mt.rows[0].cells[i])
    for idx, row in enumerate(m["rows"], start=1):
        for j, val in enumerate(row):
            write_cell(mt.rows[idx].cells[j], val, size=9.5,
                       color=RGBColor(0x9C, 0x27, 0x27) if str(val).startswith("F") else INK,
                       align=WD_ALIGN_PARAGRAPH.CENTER if j else None)
            if idx % 2 == 0:
                shade(mt.rows[idx].cells[j], ALT_FILL)
            cell_margins(mt.rows[idx].cells[j])
        no_split(mt.rows[idx])
    repeat_header(mt.rows[0])
    caption(doc, "表 5-2 三方行为边界矩阵（P 允许 / F 禁止）")

    heading(doc, "5.3  冲突处理流程", 2)
    para(doc, "冲突不按「谁投诉谁有理」处理，而按固定流程处理，目的是把争议从人际层面拉回可留痕的机制层面。四步如下：",
         indent_chars=2, space_after=6)
    for idx, step in enumerate(data["boundary"]["escalation"], start=1):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent = Cm(1.1)
        pf.first_line_indent = Cm(-1.1)
        pf.space_after = Pt(5)
        pf.line_spacing = 1.45
        r = p.add_run("%d.  " % idx)
        cn(r, size=10, bold=True, color=BLUE)
        r2 = p.add_run(step)
        cn(r2, size=10)

    heading(doc, "5.4  违规分级与处置", 2)
    s = data["boundary"]["sanctions"]
    st = doc.add_table(rows=len(s) + 1, cols=3)
    table_borders(st)
    fixed_layout(st, [2.2, 7.2, 5.8])
    for i, h in enumerate(["级别", "处置措施", "对会员端的呈现"]):
        write_cell(st.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(st.rows[0].cells[i], ACCENT)
        cell_margins(st.rows[0].cells[i])
    for idx, row in enumerate(s, start=1):
        for j, val in enumerate(row):
            write_cell(st.rows[idx].cells[j], val, size=9.5, bold=(j == 0), color=BLUE if j == 0 else INK)
            if idx % 2 == 0:
                shade(st.rows[idx].cells[j], ALT_FILL)
            cell_margins(st.rows[idx].cells[j])
    repeat_header(st.rows[0])
    caption(doc, "表 5-3 违规分级与处置")

    heading(doc, "5.5  与相邻工单的对接点", 2)
    para(doc, "本文档不实现系统，但画像卡与边界约定需要被后续工单消费。为避免上下游各写一套字段，这里约定三类最小对接点，实现方先用接口桩或 mock 顶上，字段名与含义在此固定。",
         indent_chars=2, space_after=8)
    iface = doc.add_table(rows=4, cols=3)
    table_borders(iface)
    fixed_layout(iface, [3.4, 6.0, 5.8])
    for i, h in enumerate(["对接工单", "需要的数据", "最小字段（mock 契约）"]):
        write_cell(iface.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(iface.rows[0].cells[i], ACCENT)
        cell_margins(iface.rows[0].cells[i])
    iface_rows = [
        ("资源对接与商机流转", "伙伴可承接的服务项与可服务区域", "partner_code、service_code、region、seats"),
        ("会员中台与 CRM", "会员对某类伙伴的可见性授权", "org_id、partner_code、consent_scope、revoked_at"),
        ("驱动驾驶舱 / 招商工作台", "撮合次数、冲突登记与处置时长", "match_id、conflict_flag、handled_hours"),
    ]
    for idx, row in enumerate(iface_rows, start=1):
        for j, val in enumerate(row):
            write_cell(iface.rows[idx].cells[j], val, size=9, bold=(j == 0), color=BLUE if j == 0 else INK)
            if idx % 2 == 0:
                shade(iface.rows[idx].cells[j], ALT_FILL)
            cell_margins(iface.rows[idx].cells[j])
    repeat_header(iface.rows[0])
    caption(doc, "表 5-4 与相邻工单的最小对接字段")

    # ---------------- 附录 ----------------
    heading(doc, "附录 A  虚构声明与名词表", 1, new_page=True)
    para(doc, data["declaration"], size=9.5, indent_chars=0, space_after=10)
    gloss = doc.add_table(rows=6, cols=2)
    table_borders(gloss, color="DCE3EF", size=4)
    fixed_layout(gloss, [4.0, 11.2])
    for i, h in enumerate(["名词", "含义"]):
        write_cell(gloss.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(gloss.rows[0].cells[i], ACCENT)
        cell_margins(gloss.rows[0].cells[i])
    terms = [
        ("会员空间平台", "本文档中的平台主体，为会员企业提供场地、活动与资源对接服务的运营方。"),
        ("画像卡", "按固定五个栏目描述一类合作伙伴的卡片，用于准入评审与权益打包。"),
        ("联盟席位", "每类伙伴在平台内的常设位置，首批每类 1 至 2 家，超出进入候补。"),
        ("撮合", "平台把会员需求与伙伴能力做信息匹配并组织首次接触的动作，不含担保与定价。"),
        ("边界约定", "对背书、代决策、数据、资金、冲突披露与退出六类行为的共同约束。"),
    ]
    for idx, (k, v) in enumerate(terms, start=1):
        write_cell(gloss.rows[idx].cells[0], k, size=9.5, bold=True, color=BLUE)
        write_cell(gloss.rows[idx].cells[1], v, size=9.5)
        if idx % 2 == 0:
            for c in gloss.rows[idx].cells:
                shade(c, ALT_FILL)
        for c in gloss.rows[idx].cells:
            cell_margins(c)
    repeat_header(gloss.rows[0])
    caption(doc, "表 A-1 名词表")

    heading(doc, "附录 B  验收标准逐条对照", 1, new_page=True)
    para(doc, "本表把订单的三条验收标准映射到文档内的具体位置与自检脚本，便于验收方抽查。",
         indent_chars=2, space_after=8)
    ac = doc.add_table(rows=4, cols=3)
    table_borders(ac)
    fixed_layout(ac, [4.8, 5.2, 5.2])
    for i, h in enumerate(["验收标准", "本文档中的位置", "自检方式"]):
        write_cell(ac.rows[0].cells[i], h, size=9.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(ac.rows[0].cells[i], ACCENT)
        cell_margins(ac.rows[0].cells[i])
    for idx, row in enumerate(data["ac_map"], start=1):
        for j, val in enumerate(row):
            write_cell(ac.rows[idx].cells[j], val, size=8.5 if j == 2 else 9, bold=(j == 0),
                       color=BLUE if j == 0 else INK)
            if idx % 2 == 0:
                shade(ac.rows[idx].cells[j], ALT_FILL)
            cell_margins(ac.rows[idx].cells[j])
    repeat_header(ac.rows[0])
    caption(doc, "表 B-1 验收标准对照")

    para(doc, "", space_after=6)
    end = doc.add_paragraph()
    end.alignment = WD_ALIGN_PARAGRAPH.CENTER
    end.paragraph_format.space_before = Pt(18)
    r = end.add_run("— 文档结束 —")
    cn(r, size=9, color=GREY)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    return OUT


def strip_unused_fonts(path):
    """python-docx 默认模板里「HTML Preformatted」等未使用样式声明了 Courier，
    会让部分渲染器报缺字体。这里把样式声明中的 Courier 换成已安装的 Consolas；
    这些样式正文里并未使用，替换只为消除误导性的缺字体告警。"""
    import shutil
    import tempfile
    import zipfile

    tmp_fd, tmp_name = tempfile.mkstemp(suffix=".docx")
    os.close(tmp_fd)
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp_name, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in ("word/styles.xml", "word/stylesWithEffects.xml"):
                data = data.replace(b"Courier", b"Consolas")
            zout.writestr(item, data)
    shutil.move(tmp_name, path)


def main():
    data = json.loads(SRC.read_text(encoding="utf-8"))
    out = build(data)
    strip_unused_fonts(out)
    print("built:", out)
    print("bytes:", out.stat().st_size)


if __name__ == "__main__":
    sys.exit(main())