#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""端到端测试：python tests/test_ppt_auto_deck.py"""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common_checks import ROOT, RepoChecks, run  # noqa: E402

sys.path.insert(0, str(ROOT / "scripts"))
import ppt_auto_deck as pad  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE_TYPE  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

CLI = ROOT / "scripts" / "ppt_auto_deck.py"


class PptTest(RepoChecks, unittest.TestCase):
    SKILL = "Myluck-ppt-auto-deck"
    SCRIPT = "scripts/ppt_auto_deck.py"

    @classmethod
    def setUpClass(cls):
        cls._td = tempfile.TemporaryDirectory()
        cls.tmp = Path(cls._td.name)
        cls.md = cls.tmp / "outline.md"
        r = run([sys.executable, CLI, "make-sample", "--output", cls.md])
        assert r.returncode == 0, r.stderr

    @classmethod
    def tearDownClass(cls):
        cls._td.cleanup()

    def build(self, text, name, theme="editorial", code=0):
        src, out = self.tmp / f"{name}.md", self.tmp / f"{name}.pptx"
        src.write_text(text, encoding="utf-8")
        log = self.ok(run([sys.executable, CLI, "build", "--input", src, "--output", out, "--theme", theme]), code)
        return out, log

    def kinds(self, path):
        issues, *_ = pad.audit_deck(path)
        return {(i["level"], i["kind"]) for i in issues}

    # ---- 端到端：三套主题
    def test_themes_end_to_end(self):
        colors = set()
        for theme in pad.THEMES:
            with self.subTest(theme=theme):
                out, rep = self.tmp / f"{theme}.pptx", self.tmp / f"{theme}.md"
                self.ok(run([sys.executable, CLI, "build", "--input", self.md, "--output", out, "--theme", theme]))
                log = self.ok(run([sys.executable, CLI, "audit", "--input", out, "--report", rep]))
                self.assertIn("0 个 Error，0 个 Warning", log)
                self.assertIn("**通过**", rep.read_text(encoding="utf-8"))
                prs = Presentation(str(out))
                self.assertEqual(len(prs.slides), 8)
                self.assertAlmostEqual(prs.slide_width / prs.slide_height, 16 / 9, places=3)
                self.assertEqual(prs.slides[5].shapes.title.text_frame.text, "场景优先级与投入")
                self.assertTrue(any(s.has_table for s in prs.slides[5].shapes), "表格必须是原生表格")
                for i, s in enumerate(prs.slides, 1):
                    self.assertTrue(s.shapes.title.text_frame.text.strip(), f"第 {i} 页缺标题")
                    self.assertFalse(any(x.shape_type == MSO_SHAPE_TYPE.PICTURE for x in s.shapes), "不得用图片冒充版面")
                    self.assertGreaterEqual(sum(x.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE for x in s.shapes) + i // 6, 1, "应有卡片或色块")
                self.assertIn("替代岗位", prs.slides[2].notes_slide.notes_text_frame.text)
                theme_part = next(r.target_part for r in prs.slide_master.part.rels.values() if r.reltype.endswith("/theme"))
                colors.add(pad.THEMES[theme]["bg"])
                self.assertIn(pad.THEMES[theme]["accent"].encode(), theme_part.blob)
                xml = prs.slides[2]._element.xml
                self.assertIn('<a:ea typeface="微软雅黑"/>', xml)
                self.assertIn('schemeClr val="accent1"', xml, "颜色应绑定主题色，方便整套更换")
        self.assertEqual(len(colors), 3)

    # ---- 反例：巡检必须真的能抓到问题
    def broken(self):
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        blank = prs.slide_layouts[6]

        def box(s, x, y, w, h, text, pt=18):
            tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
            tb.text_frame.word_wrap = True
            r = tb.text_frame.paragraphs[0].add_run()
            r.text, r.font.size = text, Pt(pt)
            return tb
        s = prs.slides.add_slide(blank)
        box(s, 1, 1, 3, 0.5, "这段话明显比文本框要长得多，会从下边溢出来，" * 3)
        s = prs.slides.add_slide(blank)
        box(s, 11, 3, 5, 1, "这一行文字跑到了页面外面去了看不到")
        s = prs.slides.add_slide(blank)
        box(s, 1, 1, 5, 1, "第一段文字内容在这里")
        box(s, 1.5, 1.1, 5, 1, "第二段文字压在上面")
        s = prs.slides.add_slide(blank)
        box(s, 1, 1, 5, 1, "看不清的小字", 8)
        prs.slides.add_slide(blank)
        s = prs.slides.add_slide(blank)
        box(s, 1, 1, 8, 1, "TODO 待补充销售数据")
        s = prs.slides.add_slide(blank)
        box(s, 0.5, 0.5, 12, 6.5, "密密麻麻的文字" * 80, 12)
        s = prs.slides.add_slide(blank)
        g = s.shapes.add_group_shape()
        for y in (2.0, 2.1):
            tb = g.shapes.add_textbox(Inches(2), Inches(y), Inches(4), Inches(0.6))
            tb.text_frame.text = "组合里的文字"
        out = self.tmp / "broken.pptx"
        prs.save(str(out))
        return out

    def test_audit_catches_every_defect(self):
        out = self.broken()
        issues, *_ = pad.audit_deck(out)
        got = {(i["slide"], i["kind"]) for i in issues if i["level"] == "Error"}
        want = {(1, "文字溢出文本框"), (2, "文字超出幻灯片"), (3, "文字互相重叠"), (4, "字号过小"), (5, "空白页"),
                (6, "占位内容残留"), (7, "文字过密"), (8, "文字互相重叠")}
        self.assertEqual(want - got, set())
        self.assertEqual({k for k in got if k[0] in (3, 4, 5, 6)} - want, set(), "不应误报")
        log = self.ok(run([sys.executable, CLI, "audit", "--input", out, "--report", self.tmp / "broken.md"]), 1)
        self.assertIn("Error", log)
        self.assertIn("未通过", (self.tmp / "broken.md").read_text(encoding="utf-8"))

    def test_clean_neighbours_not_flagged(self):
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = "正常页面"
        card = s.shapes.add_shape(1, Inches(1), Inches(2), Inches(5), Inches(2))
        tb = s.shapes.add_textbox(Inches(1.2), Inches(2.2), Inches(4), Inches(0.6))
        tb.text_frame.text = "卡片上的文字不算重叠"
        out = self.tmp / "clean.pptx"
        prs.save(str(out))
        self.assertEqual(card.has_text_frame, True)
        self.assertEqual({k for lv, k in self.kinds(out) if lv == "Error"}, set())

    # ---- 解析与自动推断
    def test_infer_layouts_without_tags(self):
        text = ("# 季度汇报\n> 副标题\n---\n# 目录\n- 甲\n- 乙\n---\n# 数据\n- 35% | 增长\n- 12 家 | 客户\n---\n# 流程\n1. 调研\n2. 设计\n3. 上线\n"
                "---\n# 对比\n## A\n- 一\n## B\n- 二\n---\n# 明细\n| 名称 | 数量 |\n|---|---|\n| 甲 | 3 |\n---\n# 要点\n- 质量：稳定\n- 成本：下降\n---\n# 总结\n- 继续推进\n")
        _, slides = pad.parse_outline(text)
        self.assertEqual([s.layout for s in slides],
                         ["cover", "agenda", "kpi", "steps", "compare", "table", "cards", "summary"])
        out, _ = self.build(text, "infer")
        self.assertEqual({k for lv, k in self.kinds(out) if lv == "Error"}, set())

    def test_stress_long_content_splits_pages(self):
        long = "这是一条比较长的说明文字，用来检验自动缩放和自动续页是否可靠，包含 English words 和 2027 数字"
        rows = "\n".join(f"| 项目 {i} | {long[:22]} | {i * 100:,} |" for i in range(1, 26))
        text = "\n---\n".join([
            "[cover]\n# " + "这是一个特别特别长的年度战略规划与落地执行方案汇报标题" + "\n> " + long,
            "[agenda]\n# 目录\n" + "\n".join(f"- 第 {i} 部分内容 | {long[:20]}" for i in range(1, 14)),
            "[section]\n# 第一部分\n> " + long,
            "[kpi]\n# 指标\n" + "\n".join(f"- {i * 1234567:,} 元 | 指标名称 {i} | {long[:30]}" for i in range(1, 8)),
            "[steps]\n# 步骤\n" + "\n".join(f"{i}. 步骤名称 {i}：{long[:36]}" for i in range(1, 9)),
            "[cards]\n# 卡片\n" + "\n".join(f"- 主题 {i}：{long}{long}" for i in range(1, 10)),
            "[compare]\n# 对比\n" + "\n".join(f"## 方案 {g}\n" + "\n".join(f"- {long[:24]}" for _ in range(6)) for g in "ABC"),
            "[table]\n# 表格\n| 名称 | 说明 | 金额 |\n|---|---|---|\n" + rows,
            "[summary]\n# 总结\n" + "\n".join(f"- 结论 {i} | {long[:40]}" for i in range(1, 8)),
        ])
        for theme in pad.THEMES:
            out, log = self.build(text, f"stress_{theme}", theme)
            self.assertIn("0 个 Error", log)
            n = len(Presentation(str(out)).slides)
            self.assertGreater(n, 12, "内容过多时应自动续页")
        prs = Presentation(str(out))
        cells = [r.cells[0].text for s in prs.slides for sh in s.shapes if sh.has_table for r in list(sh.table.rows)[1:]]
        self.assertEqual(cells, [f"项目 {i}" for i in range(1, 26)], "续页不能丢行")
        body = "".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
        for i in range(1, 10):
            self.assertIn(f"主题 {i}", body)

    def test_impossible_text_is_reported_not_hidden(self):
        _, log = self.build("# 封面\n---\n[cards]\n# 太长\n- " + "超长内容" * 400, "huge", code=1)
        self.assertIn("过长", log)
        self.assertIn("Error", log)

    def test_bad_input(self):
        for text, msg in (("", "空的"), ("[nope]\n# x", "不存在"), ("[table]\n# x\n- a", "表格")):
            src = self.tmp / "bad.md"
            src.write_text(text, encoding="utf-8")
            r = run([sys.executable, CLI, "build", "--input", src, "--output", self.tmp / "bad.pptx"])
            self.ok(r, 2)
            self.assertIn(msg, r.stderr)
        fake = self.tmp / "fake.pptx"
        fake.write_text("x")
        r = run([sys.executable, CLI, "audit", "--input", fake])
        self.ok(r, 2)
        self.assertNotIn("Traceback", r.stderr)

    def test_committed_examples(self):
        ex = ROOT / "examples"
        self.assertEqual((ex / "sample_outline.md").read_text(encoding="utf-8"), pad.SAMPLE)
        for name in ("sample_deck.pptx", "sample_deck_ink.pptx", "sample_deck_warm.pptx"):
            log = self.ok(run([sys.executable, CLI, "audit", "--input", ex / name]))
            self.assertIn("8 页｜0 个 Error，0 个 Warning", log)
        self.assertIn("**通过**", (ex / "sample_audit_report.md").read_text(encoding="utf-8"))


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    unittest.main(verbosity=2)
