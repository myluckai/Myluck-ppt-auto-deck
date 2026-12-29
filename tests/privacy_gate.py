#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""公开仓库隐私与密钥门禁。

扫描全部会进入仓库的文件：文件名、文本、Office 内部 XML、图片与音视频的原始字节，以及提交署名。
通用规则（本机路径、密钥、手机号、邮箱）写在本文件；维护者自己的私有词不能写进公开仓库，
请放在仓库根目录的 .private_denylist.txt（每行一个，已被 .gitignore 排除），或用环境变量
MYLUCK_PRIVATE_DENYLIST 指定路径。

单独运行：python tests/privacy_gate.py
"""
from __future__ import annotations

import io
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOCAL_LIST = ".private_denylist.txt"
SKIP_DIRS = {".git", "reports", "__pycache__", ".venv", "venv", "output", "out", "tmp"}
OOXML = {".docx", ".xlsx", ".pptx"}
BINARY = {".png", ".jpg", ".jpeg", ".gif", ".mp4", ".m4a", ".ico", ".pdf", ".ttf"}

# 用拼接写法，避免本文件命中自己的规则
J = "".join
GENERIC = [
    ("本机用户目录", J([r"[A-Za-z]:[\\/]+", "Us", r"ers[\\/]"])),
    ("本机用户目录", J([r"(?<![\w.~])/", r"(?:Us", r"ers|ho", r"me)/[A-Za-z0-9._-]+/"])),
    ("密钥特征", J(["s", "k-"])),
    ("密钥特征", J(["g", r"h[opsur]_"])),
    ("密钥特征", J(["github", "_pat_"])),
    ("密钥特征", J(["AK", "IA[0-9A-Z]"])),
    ("密钥特征", J(["AI", "za[0-9A-Za-z_-]{10}"])),
    ("密钥特征", J(["xo", "x[abpr]-"])),
    ("密钥特征", J(["Bea", r"rer\s"])),
    ("密钥特征", J(["-----BEGIN ", "[A-Z ]*PRIVATE KEY"])),
    ("手机号", r"(?<!\d)(?<!\d[.,])1[3-9]\d{9}(?!\d)"),
    ("身份证号", r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:[0-2]\d|3[01])\d{3}[\dXx](?![\dA-Za-z])"),
]
EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")
EMAIL_OK = re.compile(r"@(?:example\.(?:com|org|net)|users\.noreply\.github\.com|anthropic\.com)$", re.I)
RULES = [(label, re.compile(p, re.I)) for label, p in GENERIC]


def load_private_terms(root: Path = ROOT):
    path = Path(os.environ.get("MYLUCK_PRIVATE_DENYLIST") or root / LOCAL_LIST)
    if not path.is_file():
        return []
    lines = path.read_text(encoding="utf-8").splitlines()
    return [x.strip().lower() for x in lines if x.strip() and not x.startswith("#")]


def git(root: Path, *args):
    try:
        r = subprocess.run(["git", "-C", str(root), "-c", "core.quotepath=off", *args], capture_output=True)
    except OSError:
        return None
    return r.stdout.decode("utf-8", "replace") if r.returncode == 0 else None


def candidate_files(root: Path):
    own = (root / ".git").exists()
    listed = git(root, "ls-files", "-co", "--exclude-standard") if own else None
    if listed is not None:
        return [root / x for x in dict.fromkeys(listed.splitlines()) if (root / x).is_file()]
    return [p for p in root.rglob("*")
            if p.is_file() and p.name != LOCAL_LIST and not (set(p.relative_to(root).parts[:-1]) & SKIP_DIRS)]


def check_text(where, text, private, strict=True):
    hits = []
    low = text.lower()
    hits += [(where, "私有词", "***") for t in private if t in low]
    for label, rx in RULES:
        if not strict and label != "本机用户目录":
            continue  # 压缩后的二进制里短前缀会随机出现，只查路径与私有词
        m = rx.search(text)
        if m:
            hits.append((where, label, m.group()[:12]))
    if strict:
        hits += [(where, "邮箱", m.group()) for m in EMAIL.finditer(text) if not EMAIL_OK.search(m.group())]
    return hits


def scan_bytes(where, name, data, private, depth=0):
    suffix = Path(name).suffix.lower()
    if zipfile.is_zipfile(io.BytesIO(data)) and depth < 3:
        hits = []
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for info in z.infolist():
                hits += check_text(f"{where}!{info.filename}", info.filename, private)
                hits += scan_bytes(f"{where}!{info.filename}", info.filename, z.read(info), private, depth + 1)
        return hits
    if suffix in OOXML:
        return [(where, "损坏的 Office 文件", name)]
    if suffix in BINARY:
        return check_text(where, data.decode("utf-8", "ignore"), private, strict=False) + \
            check_text(where, data.decode("utf-16-le", "ignore"), private, strict=False)
    return check_text(where, data.decode("utf-8-sig", "replace"), private)


def scan(root: Path = ROOT, private=None):
    """返回 (命中列表, 扫描文件数, 私有词数)。"""
    root = Path(root)
    private = load_private_terms(root) if private is None else [t.lower() for t in private]
    hits, files = [], candidate_files(root)
    for p in files:
        rel = p.relative_to(root).as_posix()
        hits += check_text(f"文件名 {rel}", rel, private)
        hits += scan_bytes(rel, p.name, p.read_bytes(), private)
    if (root / ".git").exists():
        tracked = (git(root, "ls-files") or "").splitlines()
        hits += [(x, "不应入库的本机文件", x) for x in tracked if x == LOCAL_LIST or x.startswith("reports/")]
        log = git(root, "log", "--all", "--format=%an%n%ae%n%cn%n%ce%n%B")
        if log:
            hits += check_text("Git 提交记录", log, private)
    return hits, len(files), len(private)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    hits, n, terms = scan()
    print(f"隐私与密钥门禁：扫描 {n} 个文件，" + (f"启用 {terms} 个本机私有词" if terms else "未提供本机私有词表，只跑通用规则"))
    for where, label, sample in hits:
        print(f"  命中｜{label}｜{where}｜{sample}")
    print("结果：" + ("未通过" if hits else "0 命中，通过"))
    return 1 if hits else 0


if __name__ == "__main__":
    sys.exit(main())
