# -*- coding: utf-8 -*-
"""把 content/partner-portraits.json 导出为 Markdown 源（docs/partner-portraits.md）。

Word 与 Markdown 共用同一份内容源，避免两处各写一套文案后互相漂移。
用法: python scripts/export_markdown.py
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "content" / "partner-portraits.json"
OUT = ROOT / "docs" / "partner-portraits.md"

NUM = {"A": "2", "B": "3", "C": "4"}


def build(data):
    meta = data["meta"]
    L = []
    add = L.append

    add("# %s" % meta["title"])
    add("")
    add("> %s ｜ 文档编号 %s ｜ %s ｜ %s" % (meta["subtitle"], meta["doc_id"], meta["version"], meta["date"]))
    add(">")
    add("> 编制：%s" % meta["owner"])
    add("")
    add("**用途**：%s" % meta["scope"])
    add("")
    add("---")
    add("")
    add("## 关于本文档的说明")
    add("")
    add(data["declaration"])
    add("")
    add("---")
    add("")
    add("## 1　概述")
    add("")
    add("### 1.1　从场地运营方到资源连接平台")
    add("")
    add("会员空间平台服务约 100 家会员企业，正在把收入结构从「租金 + 工位」转向「会员权益 + 资源对接」。"
        "平台能自己交付的服务是有限的：场地、活动、政策信息可以自营，投融资、政策申报、法律财税人力这些专业事项"
        "必须借助外部伙伴。伙伴不是供应商，也不是渠道，而是与平台共同服务同一批会员的第三类角色。")
    add("")
    add("因此本批画像要解决的不是「找谁合作」，而是「合作时各自要什么、能给什么、在哪里会撞车」。"
        "三类伙伴的诉求差异很大，把它们放进同一套会员权益体系时，如果没有事先写清边界，"
        "最先出问题的往往不是能力，而是预期。")
    add("")
    add("### 1.2　三类伙伴速览")
    add("")
    add("| 编号 | 伙伴类型 | 核心诉求 | 主要给会员的价值 | 最容易冲突的点 |")
    add("| --- | --- | --- | --- | --- |")
    add("| A | 投资机构 | 稳定项目源与退出通道 | 闭门项目诊所、融资准备度评估 | 投资承诺与数据越界 |")
    add("| B | 产业园区 / 政府服务窗口 | 去化载体、扩大服务半径 | 政策申报辅导、场地与选址资源 | 政策承诺与线索竞价 |")
    add("| C | 专业服务商 | 付费转化与专业形象 | 免费初诊、模板库、专题工作坊 | 服务质量背书与排他委托 |")
    add("")
    add("*表 2 三类伙伴速览（虚构设定）*")
    add("")
    add("### 1.3　使用方式与更新节奏")
    add("")
    add("画像卡在三个场景中使用：伙伴准入评审时按五个栏目逐条对照候选伙伴的自述，缺项即视为信息不足；"
        "权益打包时把三条「能提供给会员的价值」按季度排进会员权益清单；对外沟通时统一引用第 5 章的边界表述，"
        "不使用「推荐」「认证」一类措辞。")
    add("")
    add("画像卡随合作复盘更新，默认每半年修订一次；单张卡片修订不影响其他卡片。"
        "任何对「冲突与边界」栏目的修改，必须同时更新第 5 章的行为矩阵。")
    add("")

    for card in data["cards"]:
        add("---")
        add("")
        add("## %s　画像卡 %s：%s" % (NUM[card["code"]], card["code"], card["title"]))
        add("")
        add("**伙伴编号 %s ｜ %s**" % (card["code"], card["type"]))
        add("")
        add(card["one_liner"])
        add("")
        add("| 项目 | 说明 |")
        add("| --- | --- |")
        for k, v in card["facts"]:
            add("| %s | %s |" % (k, v))
        add("")
        add("*表 %s-1 %s 基本信息（虚构设定）*" % (card["code"], card["title"]))
        add("")
        add("| 栏目 | 内容 |")
        add("| --- | --- |")
        for k, v in card["fields"].items():
            add("| **%s** | %s |" % (k, v))
        add("")
        add("*表 %s-2 %s 五栏目画像（本单验收要点）*" % (card["code"], card["title"]))
        add("")
        add("| 子类 | 典型诉求 | 交付节奏 | 计费口径 |")
        add("| --- | --- | --- | --- |") if card["code"] == "C" else None
        if card["code"] == "C":
            for row in data["specialist_matrix"]["rows"]:
                add("| %s | %s | %s | %s |" % tuple(row))
            add("")
            add("*%s*" % data["specialist_matrix"]["caption"])
            add("")

    add("---")
    add("")
    add("## 5　合作边界说明")
    add("")
    add("本章是三类伙伴共用的边界约定。画像卡中的「冲突与边界」栏目是本章在具体伙伴上的投影，"
        "两者冲突时以本章为准，并按 5.3 的流程发起修订。")
    add("")
    add("### 5.1　六条通用原则")
    add("")
    add("| 原则 | 具体约定 |")
    add("| --- | --- |")
    for k, v in data["boundary"]["principles"]:
        add("| **%s** | %s |" % (k, v))
    add("")
    add("*表 5-1 合作边界六条通用原则*")
    add("")
    add("### 5.2　三方行为矩阵")
    add("")
    add("矩阵把「谁可以做什么」落到可检查的动作上。P 表示允许，F 表示禁止。")
    add("")
    m = data["boundary"]["matrix"]
    add("| " + " | ".join(m["header"]) + " |")
    add("| --- | --- | --- | --- |")
    for row in m["rows"]:
        add("| " + " | ".join(row) + " |")
    add("")
    add("*%s*" % m["caption"])
    add("")
    add("### 5.3　冲突处理流程")
    add("")
    for idx, step in enumerate(data["boundary"]["escalation"], start=1):
        add("%d. %s" % (idx, step))
    add("")
    add("### 5.4　违规分级与处置")
    add("")
    add("| 级别 | 处置措施 | 对会员端的呈现 |")
    add("| --- | --- | --- |")
    for row in data["boundary"]["sanctions"]:
        add("| %s | %s | %s |" % tuple(row))
    add("")
    add("*表 5-3 违规分级与处置*")
    add("")
    add("### 5.5　与相邻工单的对接点")
    add("")
    add("本文档不实现系统，但画像卡与边界约定需要被后续工单消费。字段名与含义在此固定，实现方先用接口桩或 mock 顶上。")
    add("")
    add("| 对接工单 | 需要的数据 | 最小字段（mock 契约） |")
    add("| --- | --- | --- |")
    add("| 资源对接与商机流转 | 伙伴可承接的服务项与可服务区域 | partner_code、service_code、region、seats |")
    add("| 会员中台与 CRM | 会员对某类伙伴的可见性授权 | org_id、partner_code、consent_scope、revoked_at |")
    add("| 驾驶舱 / 招商工作台 | 撮合次数、冲突登记与处置时长 | match_id、conflict_flag、handled_hours |")
    add("")
    add("*表 5-4 与相邻工单的最小对接字段*")
    add("")
    add("---")
    add("")
    add("## 附录 A　虚构声明与名词表")
    add("")
    add(data["declaration"])
    add("")
    add("| 名词 | 含义 |")
    add("| --- | --- |")
    for term, desc in [
        ("会员空间平台", "本文档中的平台主体，为会员企业提供场地、活动与资源对接服务的运营方。"),
        ("画像卡", "按固定五个栏目描述一类合作伙伴的卡片，用于准入评审与权益打包。"),
        ("联盟席位", "每类伙伴在平台内的常设位置，首批每类 1 至 2 家，超出进入候补。"),
        ("撮合", "平台把会员需求与伙伴能力做信息匹配并组织首次接触的动作，不含担保与定价。"),
        ("边界约定", "对背书、代决策、数据、资金、冲突披露与退出六类行为的共同约束。"),
    ]:
        add("| %s | %s |" % (term, desc))
    add("")
    add("*表 A-1 名词表*")
    add("")
    add("## 附录 B　验收标准逐条对照")
    add("")
    add("| 验收标准 | 本文档中的位置 | 自检方式 |")
    add("| --- | --- | --- |")
    for ac, where, how in data["ac_map"]:
        add("| %s | %s | %s |" % (ac, where, how))
    add("")
    add("*表 B-1 验收标准对照*")
    add("")
    add("---")
    add("")
    add("本 Markdown 与 deliverables/partner-portraits-and-boundaries.docx 由同一份 content/partner-portraits.json 生成，"
        "两份内容一致；如需修改文案请改 JSON 后重新生成，不要直接改这里。")
    add("")
    return "\n".join(L)


def main():
    data = json.loads(SRC.read_text(encoding="utf-8"))
    text = build(data)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(text + "\n", encoding="utf-8")
    print("exported:", OUT, len(text), "chars")
    return 0


if __name__ == "__main__":
    sys.exit(main())
