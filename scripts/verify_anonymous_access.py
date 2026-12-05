# -*- coding: utf-8 -*-
"""匿名可读性实测：模拟未登录访问者拉取仓库压缩包与 README。

不发送任何凭据（不带 Authorization、不带 token cookie），只做两次 GET：
  1. codeload.github.com 的 tar.gz 分支归档
  2. raw.githubusercontent.com 的 README.md
两条都必须 200，且 README 内容与仓库内一致，否则视为匿名不可读。

用法: python scripts/verify_anonymous_access.py
输出: docs/checks/anonymous-access.txt
"""
from __future__ import annotations

import os
import sys
import tarfile
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OWNER = "liaoyuqing"
REPO = "clawhunt-2279-partner-portraits"
BRANCH = "main"
TAR_URL = "https://codeload.github.com/%s/%s/tar.gz/refs/heads/%s" % (OWNER, REPO, BRANCH)
RAW_URL = "https://raw.githubusercontent.com/%s/%s/%s/README.md" % (OWNER, REPO, BRANCH)
OUT = ROOT / "docs" / "checks" / "anonymous-access.txt"

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

lines = []


def say(text=""):
    lines.append(text)
    print(text)


def get(url, timeout=60):
    """匿名 GET：显式不携带任何认证头。"""
    req = urllib.request.Request(url, method="GET")
    req.add_header("User-Agent", "curl/8.4.0")  # 与实测所用 curl 一致，避免 CDN 对默认 UA 的差异
    t0 = time.time()
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        body = resp.read()
        return resp.status, body, time.time() - t0


def get_via_curl(url, timeout=60):
    """回退通道：本机到 raw.githubusercontent.com 的 TLS 连接偶发被重置，
    而 curl 走同一路径通常能成功。两条通道都是不带凭据的匿名请求。"""
    import subprocess
    import tempfile

    for extra in ([], ["--http1.1"], ["--tlsv1.2", "--http1.1"]):
        fd, tmp = tempfile.mkstemp(suffix=".bin")
        os.close(fd)
        try:
            proc = subprocess.run(
                ["curl.exe", "-sS", "--max-time", str(timeout), "-o", tmp,
                 "-w", "%{http_code}"] + extra + [url],
                capture_output=True, text=True, encoding="utf-8", errors="replace")
            code = (proc.stdout or "").strip()
            body = Path(tmp).read_bytes()
            if code == "200" and body:
                return 200, body, 0.0
        finally:
            Path(tmp).unlink(missing_ok=True)
        time.sleep(2)
    return 0, b"", 0.0


def fetch(url, timeout=60, retries=4, rounds=3):
    """先直连，失败则重试，最后回退到 curl；返回 (status, body, 通道说明)。"""
    last = None
    for attempt in range(1, retries + 1):
        try:
            status, body, cost = get(url, timeout=timeout)
            if status == 200:
                return status, body, "urllib 第 %d 次" % attempt
        except Exception as exc:  # 连接被重置等
            last = exc
            time.sleep(1.5 * attempt)
    for rnd in range(1, rounds + 1):
        status, body, _ = get_via_curl(url, timeout=timeout)
        if status == 200:
            return status, body, "curl 回退第 %d 轮（urllib 连续 %d 次失败: %r）" % (rnd, retries, last)
        time.sleep(2)
    return 0, b"", "curl 回退 %d 轮均失败" % rounds


def main():
    say("=" * 68)
    say("匿名可读性实测（请求不带任何凭据）")
    say("=" * 68)
    say("时间: " + time.strftime("%Y-%m-%d %H:%M:%S %z"))
    say("仓库: https://github.com/%s/%s" % (OWNER, REPO))
    say("")

    failures = []

    say("[1] codeload tar.gz 分支归档")
    say("  请求: " + TAR_URL)
    status, body, channel = fetch(TAR_URL, timeout=120)
    say("  结果: HTTP %s，%d 字节（通道: %s）" % (status, len(body), channel))
    ok1 = status == 200 and len(body) > 100_000
    say("  判定: " + ("PASS 匿名可下载" if ok1 else "FAIL"))
    if not ok1:
        failures.append("codeload")
    say("")

    say("[2] raw.githubusercontent.com README.md")
    say("  请求: " + RAW_URL)
    status2, body2, channel2 = fetch(RAW_URL, timeout=60)
    say("  结果: HTTP %s，%d 字节（通道: %s）" % (status2, len(body2), channel2))
    ok2 = status2 == 200 and len(body2) > 1000
    say("  判定: " + ("PASS 匿名可读" if ok2 else "FAIL"))
    if not ok2:
        failures.append("raw")
    say("")

    say("[3] 压缩包内容抽样")
    ok3 = False
    if ok1:
        tmp = ROOT / "docs" / "checks" / "_anon_sample.tar.gz"
        tmp.write_bytes(body)
        with tarfile.open(tmp, "r:gz") as tf:
            names = tf.getnames()
        tmp.unlink(missing_ok=True)
        say("  文件条目数: %d" % len(names))
        say("  抽样前 10 条:")
        for n in names[:10]:
            say("    " + n)
        has_docx = any(n.endswith("partner-portraits-and-boundaries.docx") for n in names)
        has_pdf = any(n.endswith("partner-portraits-and-boundaries.pdf") for n in names)
        has_readme = any(n.endswith("/README.md") for n in names)
        has_tests = any("/tests/test_structure.py" in n for n in names)
        ok3 = has_docx and has_pdf and has_readme and has_tests
        say("  含 docx: %s / 含 pdf: %s / 含 README: %s / 含 tests: %s"
            % (has_docx, has_pdf, has_readme, has_tests))
        say("  判定: " + ("PASS 交付物在归档内" if ok3 else "FAIL"))
        if not ok3:
            failures.append("tarball-contents")
    say("")

    say("[4] README 内容与本地一致")
    ok4 = False
    if ok2:
        remote = body2.decode("utf-8", "replace")
        local = (ROOT / "README.md").read_text(encoding="utf-8")
        first = remote.splitlines()[0] if remote.splitlines() else ""
        say("  README 首行: " + first)
        say("  远端字符数: %d / 本地字符数: %d" % (len(remote), len(local)))
        ok4 = first.startswith("# clawhunt-2279") and remote.strip() == local.strip()
        say("  判定: " + ("PASS 内容一致" if ok4 else "FAIL"))
        if not ok4:
            failures.append("readme-content")
    say("")

    say("=" * 68)
    if not failures:
        say("结论: PASS，codeload 与 raw 均匿名 200，归档含全部交付物，README 与本地一致")
        code = 0
    else:
        say("结论: FAIL，失败项: %s" % ", ".join(failures))
        code = 1
    say("=" * 68)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n已写入 %s" % OUT.relative_to(ROOT))
    return code


if __name__ == "__main__":
    sys.exit(main())