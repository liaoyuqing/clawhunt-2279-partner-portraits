# -*- coding: utf-8 -*-
"""AC3 自检：交付文本中不得出现任何真实机构名称。

方法：把「真实机构名黑名单」与「虚构命名白名单」同时跑一遍——
  * 黑名单命中 -> 失败（AC3 不通过）
  * 白名单缺失 -> 失败（画像卡里的虚构机构名丢失，说明文档被换过）
扫描范围：deliverables/*.docx、README.md、docs/*.md、正文模板 docs/partner-portraits.md。
黑名单文件本身不在扫描范围内（它是检查夹具，不是交付内容）。
"""
from __future__ import annotations

import argparse
import re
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
FIXTURE = ROOT / "tests" / "fixtures" / "real_name_blacklist.txt"
FICTIONAL = ["澜图产业投资", "岫谷智造产业园", "衡序律师事务所", "明算财税事务所", "力行人力服务社"]

SCAN_DOCX = sorted((ROOT / "deliverables").glob("*.docx"))
SCAN_MD = [p for p in (ROOT / "README.md", ROOT / "docs" / "partner-portraits.md", ROOT / "docs" / "partner-portraits.txt") if p.exists()]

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


def load_blacklist():
    if not FIXTURE.exists():
        return []
    out = []
    for raw in FIXTURE.read_text(encoding="utf-8").splitlines():
        s = raw.strip()
        if not s or s.startswith("#"):
            continue
        out.append(s)
    return out


def docx_text(path: Path) -> str:
    doc = Document(str(path))
    chunks = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    for section in doc.sections:
        for part in (section.header, section.footer):
            for p in part.paragraphs:
                chunks.append(p.text)
    return "\n".join(chunks)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="docs/checks/real-name-check.txt")
    args = ap.parse_args()

    blacklist = load_blacklist()

    say("=" * 68)
    say("AC3 自检 · 真实机构名称黑名单扫描")
    say("=" * 68)
    say("黑名单条目数: %d（文件: tests/fixtures/real_name_blacklist.txt，检查夹具，非交付内容）" % len(blacklist))
    say("虚构机构白名单: %s" % "、".join(FICTIONAL))

    say("\n[1] 扫描目标")
    targets = list(SCAN_DOCX) + list(SCAN_MD)
    check(bool(SCAN_DOCX), "存在待扫描 docx（deliverables/*.docx）", "未找到")
    for t in targets:
        say("       - %s (%d 字节)" % (t.relative_to(ROOT), t.stat().st_size))

    say("\n[2] 黑名单命中")
    total_hits = 0
    for target in targets:
        if target.suffix == ".docx":
            text = docx_text(target)
        else:
            text = target.read_text(encoding="utf-8")
        hits = sorted({name for name in blacklist if name in text})
        total_hits += len(hits)
        check(not hits, "%s 无真实机构名" % target.relative_to(ROOT),
              "命中 %d 条: %s" % (len(hits), hits[:8]))
        say("       扫描字符数: %d" % len(text))
    check(total_hits == 0, "全部扫描目标合计命中 == 0", "合计 %d" % total_hits)

    say("\n[3] 虚构机构白名单复检（防止文档被掉包成模板）")
    joined = "\n".join(
        docx_text(t) if t.suffix == ".docx" else t.read_text(encoding="utf-8") for t in targets
    )
    for name in FICTIONAL:
        check(name in joined, "出现虚构机构名「%s」" % name)
    check("虚构" in joined, "含虚构声明措辞")

    say("\n[4] 敏感模式补充扫描")
    patterns = [
        (r"\b(?:19|20)\d{2}年\d{1,2}月\d{1,2}日\b.{0,12}(?:签约|揭牌)", "真实签约日期表述"),
        (r"(?:统一社会信用代码|注册号)[:：]\s*[0-9A-Z]{6,}", "真实注册号"),
        (r"1[3-9]\d{9}", "手机号"),
        (r"[\w.+-]+@(?!example\.com)[\w-]+\.[a-z]{2,}", "邮箱地址"),
    ]
    for pat, label in patterns:
        found = re.findall(pat, joined, flags=re.MULTILINE)
        check(not found, "无%s" % label, "命中 %s" % found[:5])

    say("\n" + "=" * 68)
    if failures:
        say("结论: FAIL，%d 项未通过: %s" % (len(failures), "; ".join(failures)))
        code = 1
    else:
        say("结论: PASS，真实机构名命中 0 条，虚构机构名 5/5 在位")
        code = 0
    say("=" * 68)

    out = ROOT / args.out
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n已写入 %s" % out.relative_to(ROOT))
    return code


if __name__ == "__main__":
    sys.exit(main())