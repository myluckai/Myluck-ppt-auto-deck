# -*- coding: utf-8 -*-
"""每个 Myluck Skill 仓库共用的检查：文档规范、安装脚本演练与实装、隐私门禁。"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import privacy_gate  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
ENV = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONDONTWRITEBYTECODE": "1"}


def run(cmd, **kw):
    kw.setdefault("env", ENV)
    return subprocess.run([str(c) for c in cmd], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", stdin=subprocess.DEVNULL, timeout=600, **kw)


def find_bash():
    """Windows 上 PATH 里的 bash 可能是 WSL，这里优先找 Git 自带的。"""
    if os.name != "nt":
        return shutil.which("bash")
    git = shutil.which("git")
    if git:
        for up in list(Path(git).resolve().parents)[:4]:
            for rel in ("bin/bash.exe", "usr/bin/bash.exe"):
                if (up / rel).is_file():
                    return str(up / rel)
    return None


class RepoChecks:
    """与 unittest.TestCase 一起继承；子类需给出 SKILL 与 SCRIPT。"""

    SKILL = ""
    SCRIPT = ""

    def ok(self, result, code=0):
        self.assertEqual(result.returncode, code, f"\n{result.stdout}\n{result.stderr}")
        return result.stdout

    # ---- 文档
    def test_doc_skill_frontmatter(self):
        text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        m = re.match(r"^---\n(.*?)\n---\n", text, re.S)
        self.assertIsNotNone(m, "SKILL.md 缺少 YAML frontmatter")
        head = m.group(1)
        self.assertRegex(head, rf"(?m)^name: {re.escape(self.SKILL)}$")
        self.assertTrue(self.SKILL.startswith("Myluck-"))
        desc = re.search(r'(?m)^description: "(.+)"$', head)
        self.assertIsNotNone(desc, "description 应为单行双引号字符串")
        self.assertLessEqual(len(desc.group(1)), 1024)
        self.assertIn("不适用", desc.group(1))
        self.assertRegex(desc.group(1), r"Use when")
        for section in ("## 适用场景", "## 环境准备", "## 命令速查", "## 工作流程", "## 已知限制"):
            self.assertIn(section, text)

    def test_doc_prompt_for_beginners(self):
        text = (ROOT / "PROMPT_新手直接复制版.md").read_text(encoding="utf-8")
        for mark in ("第 1 步", "第 2 步", "第 3 步", "豆包", "DeepSeek", "Kimi"):
            self.assertIn(mark, text)
        blocks = re.findall(r"````text\n(.*?)\n````", text, re.S)
        self.assertTrue(blocks and max(map(len, blocks)) > 400, "缺少可直接复制的完整提示词")

    def test_doc_links_exist(self):
        for doc in ("README.md", "SKILL.md", "PROMPT_新手直接复制版.md"):
            text = (ROOT / doc).read_text(encoding="utf-8")
            links = re.findall(r"\]\(([^)#\s]+)\)", text) + re.findall(r'src="([^"]+)"', text)
            for link in links:
                if not re.match(r"[a-z]+:", link):
                    self.assertTrue((ROOT / link).exists(), f"{doc} 引用了不存在的文件：{link}")
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        self.assertGreaterEqual(len(set(re.findall(r"github\.com/myluckai/(Myluck-[a-z-]+)", readme))), 4)

    def test_doc_cli_options_are_real(self):
        """SKILL.md 与 README.md 里写到的每个长参数，都必须真的存在于脚本或安装脚本。"""
        source = "".join((ROOT / f).read_text(encoding="utf-8-sig")
                         for f in (self.SCRIPT, "install.sh", "install.ps1"))
        for doc in ("SKILL.md", "README.md"):
            for opt in set(re.findall(r"(?<![\w-])--[a-z][a-z-]+", (ROOT / doc).read_text(encoding="utf-8"))):
                if opt not in ("--version", "--help"):
                    self.assertIn(opt, source, f"{doc} 写了不存在的参数 {opt}")

    # ---- 安装脚本：只在临时用户目录里实装，绝不碰真实全局 skills
    def _install_cycle(self, dry, real, home):
        out = self.ok(dry())
        self.assertIn("演练", out)
        self.assertFalse((home / ".claude").exists(), "演练模式不应写入文件")
        self.ok(real())
        dest = home / ".claude" / "skills" / self.SKILL
        self.assertTrue((dest / "SKILL.md").is_file())
        self.ok(run([sys.executable, dest / self.SCRIPT, "-h"]))
        self.assertFalse((dest / "tests").exists())
        self.ok(real())
        self.assertEqual(len(list((home / ".claude" / "skills-backup").iterdir())), 1, "重复安装应先备份旧版")
        self.assertEqual([p.name for p in (home / ".claude" / "skills").iterdir()], [self.SKILL])

    def test_install_ps1(self):
        shells = [s for s in ("powershell", "pwsh") if shutil.which(s)]
        if not shells:
            self.skipTest("本机没有 PowerShell")
        for shell in shells:
            with self.subTest(shell=shell), tempfile.TemporaryDirectory() as td:
                env = {**ENV, "USERPROFILE": td}
                base = [shell, "-NoProfile"] + (["-ExecutionPolicy", "Bypass"] if os.name == "nt" else [])
                base += ["-File", ROOT / "install.ps1"]
                self.assertIn("演练", self.ok(run(base + ["--dry-run"], env=env)))
                self.assertIn(".cursor", self.ok(run(base + ["-Target", "all", "-DryRun"], env=env)))
                self._install_cycle(lambda: run(base + ["-DryRun"], env=env), lambda: run(base, env=env), Path(td))

    def test_install_sh(self):
        bash = find_bash()
        if not bash:
            self.skipTest("本机没有 bash")
        script = (ROOT / "install.sh").as_posix()
        self.ok(run([bash, "-n", script]))
        with tempfile.TemporaryDirectory() as td:
            env = {**ENV, "HOME": Path(td).as_posix()}
            self.assertIn(".cursor", self.ok(run([bash, script, "--target", "all", "--dry-run"], env=env)))
            self.ok(run([bash, script, "--nope"], env=env), 2)
            self._install_cycle(lambda: run([bash, script, "--dry-run"], env=env),
                                lambda: run([bash, script], env=env), Path(td))

    # ---- 隐私门禁
    def test_privacy_gate_clean(self):
        hits, n, terms = privacy_gate.scan(ROOT)
        print(f"\n  隐私门禁：{n} 个文件，{terms} 个本机私有词，命中 {len(hits)}")
        self.assertGreater(n, 8)
        self.assertEqual(hits, [])

    def test_privacy_gate_catches_leaks(self):
        """反向验证：故意埋入违规内容，门禁必须逐个报出来。"""
        j = "".join
        planted = {
            "a.md": j(["C:", "\\Us", "ers\\someone\\x"]),
            "b.json": j(['{"p": "C:', "\\\\Us", 'ers\\\\someone"}']),
            "c.py": j(["key = '", "s", "k-abc123'"]),
            "d.txt": j(["tok g", "ho_abcdef"]),
            "e.txt": j(["AK", "IAABCDEFGH"]),
            "f.txt": j(["Bea", "rer abc"]),
            "g.txt": j(["联系 138", "00138000"]),
            "h.txt": j(["mail someone", "@", "gmail.com"]),
            "i.txt": "这里有一个 SecretClient 名字",
        }
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            for name, text in planted.items():
                (root / name).write_text(text, encoding="utf-8")
            with zipfile.ZipFile(root / "z.docx", "w") as z:
                z.writestr("word/document.xml", "<t>secretclient</t>")
            hits, _, _ = privacy_gate.scan(root, private=["secretclient"])
            found = {h[0].split("!")[0] for h in hits}
            self.assertEqual(found, set(planted) | {"z.docx"})
