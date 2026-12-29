#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPT 一键大纲成稿与版式巡检：build / audit / make-sample。

只依赖 python-pptx，离线运行。生成的文字、形状、表格全部是 PowerPoint 原生对象，可直接编辑。
用法见 SKILL.md，或运行：python ppt_auto_deck.py -h
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from collections import Counter
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.dml import MSO_THEME_COLOR as TC
    from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import qn
    from pptx.util import Emu, Inches, Pt
except ImportError:  # pragma: no cover
    sys.stderr.write("缺少依赖 python-pptx，请先运行：python -m pip install python-pptx\n")
    sys.exit(2)

VERSION = "1.0.0"
W, H = 13.333, 7.5      # 16:9，单位英寸
MX = 0.8                # 左右安全边距
CW = W - 2 * MX         # 内容区宽度
TOP, BOTTOM = 2.05, 6.72  # 内容区上下边界
FONT = "微软雅黑"
LINE = 1.33             # 微软雅黑单倍行高约为字号的 1.32 倍

# 颜色全部写进 PPT 主题色：在 PowerPoint“设计 → 变体 → 颜色”里可整套更换
THEMES = {
    "editorial": {"label": "编辑杂志风：米白纸面 + 朱红点睛", "text": "1D1D1F", "bg": "FAF8F3", "muted": "625D55", "card": "FFFFFF",
                  "accent": "BF3B26", "deep": "22304A", "line": "DDD6C9", "soft": "F1EBE0", "on_deep": "FFFFFF", "glow": "E8B4A6"},
    "ink": {"label": "深色科技风：墨蓝底 + 青绿点睛", "text": "F1F5F8", "bg": "0F1822", "muted": "A9B7C4", "card": "1A2735",
            "accent": "2FA891", "deep": "15394A", "line": "31465A", "soft": "213244", "on_deep": "FFFFFF", "glow": "7FE0CD"},
    "warm": {"label": "暖调亲和风：奶油底 + 暖橙点睛", "text": "3B2A20", "bg": "FFF9F1", "muted": "7A6455", "card": "FFFFFF",
             "accent": "C75B21", "deep": "5A3726", "line": "EBDCCB", "soft": "FBEBD9", "on_deep": "FFFFFF", "glow": "F6C79C"},
}
SLOT = {"text": TC.TEXT_1, "bg": TC.BACKGROUND_1, "muted": TC.TEXT_2, "card": TC.BACKGROUND_2, "accent": TC.ACCENT_1,
        "deep": TC.ACCENT_2, "line": TC.ACCENT_3, "soft": TC.ACCENT_4, "on_deep": TC.ACCENT_5, "glow": TC.ACCENT_6}
LAYOUTS = ("cover", "agenda", "section", "kpi", "compare", "steps", "table", "cards", "summary")


def fail(msg, code=2):
    sys.stderr.write("错误：" + msg + "\n")
    sys.exit(code)


# ---------------------------------------------------------------- 文本测量（生成与巡检共用）

def char_w(ch):
    o = ord(ch)
    if o >= 0x2E80 or ch in "“”‘’…—·":
        return 1.0
    if ch == " ":
        return 0.3
    if ch.isdigit():
        return 0.58
    if ch.isupper() or ch in "%@&MW":
        return 0.72
    if ch in "ijl.,:;|'!()[]":
        return 0.32
    return 0.56


def text_w(text, pt, bold=False):
    return sum(char_w(c) for c in text) * pt / 72 * (1.06 if bold else 1.0)


def wrap_lines(text, pt, width, bold=False):
    """按“中文逐字、英文按词”折行，返回行数。"""
    lines = 0
    for part in re.split(r"[\n\v]", text) or [""]:
        lines += 1
        cur = 0.0
        for tok in re.findall(r"[A-Za-z0-9_./:%+\-#@&]+|.", part):
            w = text_w(tok, pt, bold)
            if cur + w > width + 1e-6 and cur > 0:
                lines += 1
                cur = 0.0
                if tok == " ":
                    continue
            while w > width > 0:  # 超长英文/网址强制折断
                lines += 1
                w -= width
            cur += w
    return lines


def text_h(text, pt, width, bold=False, spacing=1.0):
    return wrap_lines(text, pt, width, bold) * pt * LINE * spacing / 72


def fit_pt(texts, width, height, hi, lo, bold=False, spacing=1.0):
    """让一组同级文字用同一个字号且都放得下；放不下返回 None。"""
    pt = hi
    while pt >= lo:
        if all(text_h(t, pt, width, bold, spacing) <= height + 1e-6 for t in texts):
            return pt
        pt -= 0.5 if pt <= 16 else 1
    return None


def fit_line(texts, width, hi, lo, bold=True):
    """必须单行显示的文字（如大数字）能用的最大字号；放不下返回 None。"""
    pt = hi
    while pt >= lo:
        if all(text_w(t, pt, bold) <= width for t in texts):
            return pt
        pt -= 1
    return None


def smart_break(title, pt, width):
    """标题要折成两行时，优先在空格或标点后断开，不把词从中间劈开。"""
    if wrap_lines(title, pt, width, True) != 2:
        return title
    best = None
    for m in re.finditer(r"\s+|(?<=[：:，,、—｜|])", title):
        a, b = title[:m.start()].rstrip(), title[m.end():].lstrip()
        if a and b and max(text_w(a, pt, True), text_w(b, pt, True)) <= width:
            score = abs(text_w(a, pt, True) - text_w(b, pt, True))
            if best is None or score < best[0]:
                best = (score, f"{a}\v{b}")
    return best[1] if best else title


# ---------------------------------------------------------------- 大纲解析

class Slide:
    def __init__(self, no):
        self.no, self.layout, self.title, self.lead = no, None, "", []
        self.items, self.groups, self.table, self.notes = [], [], [], []
        self.ordered = False


def strip_md(t):
    t = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", t)
    t = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", t)
    return re.sub(r"`([^`]*)`", r"\1", t).strip()


def plain(t):
    return t.replace("**", "")


def parse_outline(text):
    text = text.replace("\r\n", "\n").lstrip("\ufeff").strip()
    meta = {}
    m = re.match(r"^---\n((?:[A-Za-z_\u4e00-\u9fff]+\s*[:：].*\n)+)---\n", text)
    if m:
        for line in m.group(1).splitlines():
            k, v = re.split(r"[:：]", line, maxsplit=1)
            meta[k.strip().lower()] = v.strip()
        text = text[m.end():]
    slides, fence = [], False
    chunks, cur = [], []
    for line in text.split("\n"):
        if line.strip().startswith("```"):
            fence = not fence
            continue
        if not fence and re.match(r"^\s*(-{3,}|\*{3,})\s*$", line):
            chunks.append(cur)
            cur = []
        else:
            cur.append(line)
    chunks.append(cur)
    for chunk in chunks:
        if not any(x.strip() for x in chunk):
            continue
        s = Slide(len(slides) + 1)
        for line in chunk:
            t = line.strip()
            if not t:
                continue
            m = re.match(r"^(#*\s*)\[([a-zA-Z]+)\]\s*(.*)$", t)
            if m and s.layout is None and not s.title:
                tag = m.group(2).lower()
                if tag not in LAYOUTS:
                    fail(f"第 {s.no} 页的版式标签 [{tag}] 不存在，可选：{'、'.join(LAYOUTS)}")
                s.layout = tag
                t = (m.group(1) + m.group(3)).strip()
                if not t.strip("# "):
                    continue
            m = re.match(r"^(备注|讲稿|notes?)\s*[:：]\s*(.*)$", t, re.I)
            if m:
                s.notes.append(strip_md(m.group(2)))
                continue
            if t.startswith("<!--"):
                continue
            m = re.match(r"^(#+)\s+(.*)$", t)
            if m:
                h = strip_md(plain(m.group(2)))
                if not s.title:
                    s.title = h
                else:
                    s.groups.append((h, []))
                continue
            if t.startswith(">"):
                s.lead.append(strip_md(t.lstrip("> ")))
                continue
            if t.startswith("|") and t.endswith("|"):
                cells = [strip_md(plain(c)) for c in t.strip("|").split("|")]
                if not all(re.match(r"^\s*:?-{2,}:?\s*$", c) for c in cells):
                    s.table.append(cells)
                continue
            m = re.match(r"^(?:[-*+•]|(\d+)[.、)])\s+(.*)$", t)
            body = strip_md(m.group(2) if m else t)
            if m and m.group(1):
                s.ordered = True
            (s.groups[-1][1] if s.groups else s.items).append(body)
        if not s.title and s.items:
            s.title = plain(s.items.pop(0))
        slides.append(s)
    if not slides:
        fail("大纲是空的：请至少写一页，用 --- 分页。")
    for i, s in enumerate(slides):
        s.layout = s.layout or infer_layout(s, i, len(slides))
    return meta, slides


def infer_layout(s, i, n):
    fields = [x.split("|") for x in s.items]
    if i == 0 and len(s.items) <= 3 and not s.table and not s.groups:
        return "cover"
    if s.table:
        return "table"
    if len(s.groups) in (2, 3) and all(g[1] for g in s.groups):
        return "compare"
    if s.items and all(len(f) >= 2 and re.search(r"\d", f[0]) and len(f[0].strip()) <= 10 for f in fields):
        return "kpi"
    if re.search(r"(目录|议程|agenda|contents)", s.title, re.I):
        return "agenda"
    if i == n - 1 and re.search(r"(总结|小结|下一步|结语|行动|谢谢|summary)", s.title, re.I):
        return "summary"
    if s.ordered and 3 <= len(s.items) <= 8:
        return "steps"
    if not s.items and not s.groups:
        return "section"
    return "cards"


def split_item(t):
    """“标题 | 说明”或“标题：说明”拆成两段。"""
    if "|" in t:
        a, b = t.split("|", 1)
        return plain(a).strip(), plain(b).replace("|", "，").strip()
    m = re.match(r"^\*\*(.+?)\*\*\s*[:：]?\s*(.*)$", t)
    if m:
        return m.group(1).rstrip("：:"), plain(m.group(2)).strip()
    m = re.match(r"^([^：:，。]{2,16})[：:]\s*(.+)$", plain(t))
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return "", plain(t)


# ---------------------------------------------------------------- 绘制工具

class Deck:
    def __init__(self, theme, footer):
        self.t = THEMES[theme]
        self.footer = footer
        self.prs = Presentation()
        self.warn = []
        self._setup_master()

    def _setup_master(self):
        prs = self.prs
        ratio = Inches(W) / prs.slide_width
        prs.slide_width, prs.slide_height = Inches(W), Inches(H)
        master = prs.slide_master
        for part in [master, *prs.slide_layouts]:  # 默认模板是 4:3，母版与版式同步拉宽到 16:9
            for sh in part.shapes:
                if sh.is_placeholder and sh._element.spPr.find(qn("a:xfrm")) is None:
                    continue
                sh.left, sh.width = int(sh.left * ratio), int(sh.width * ratio)
        theme_part = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
        root = parse_xml(theme_part.blob)
        scheme = root.find(".//" + qn("a:clrScheme"))
        scheme.set("name", "Myluck")
        t = self.t
        slots = {"dk1": "text", "lt1": "bg", "dk2": "muted", "lt2": "card", "accent1": "accent", "accent2": "deep", "accent3": "line",
                 "accent4": "soft", "accent5": "on_deep", "accent6": "glow", "hlink": "accent", "folHlink": "muted"}
        for tag, key in slots.items():
            el = scheme.find(qn("a:" + tag))
            for c in list(el):
                el.remove(c)
            el.append(parse_xml(f'<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="{t[key]}"/>'))
        for fnt in root.iter(qn("a:majorFont"), qn("a:minorFont")):
            fnt.find(qn("a:latin")).set("typeface", FONT)
            fnt.find(qn("a:ea")).set("typeface", FONT)
            for x in fnt.findall(qn("a:font")):
                if x.get("script") == "Hans":
                    x.set("typeface", FONT)
        from lxml import etree
        theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        # 去掉默认模板自带的旧缩略图
        rels = prs.part.package._rels
        for rid, r in list(rels.items()):
            if r.reltype.endswith("/thumbnail"):
                rels.pop(rid)

    def page(self, title, box, pt, color="text", anchor=MSO_ANCHOR.TOP, name="页面标题", align=PP_ALIGN.LEFT):
        layout = next(x for x in self.prs.slide_layouts if x.name == "Title Only")
        s = self.prs.slides.add_slide(layout)
        for sh in list(s.placeholders):
            if sh.placeholder_format.idx != 0:
                sh._element.getparent().remove(sh._element)
        tt = s.shapes.title
        tt.name = name
        tt.left, tt.top, tt.width, tt.height = (Inches(v) for v in box)
        self._fill_text(tt.text_frame, [[(title, True)]], pt, color, align, anchor)
        return s

    def color(self, fmt, key):
        fmt.theme_color = SLOT[key]

    def rect(self, s, x, y, w, h, fill="card", line=None, shape=MSO_SHAPE.RECTANGLE, name="装饰", radius=None):
        sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        sh.name = name
        if fill is None:
            sh.fill.background()
        else:
            sh.fill.solid()
            self.color(sh.fill.fore_color, fill)
        if line:
            self.color(sh.line.color, line)
            sh.line.width = Pt(1)
        else:
            sh.line.fill.background()
        if radius is not None:
            sh.adjustments[0] = min(0.5, radius / min(w, h))
        st = sh._element.find(qn("p:style"))  # 去掉默认阴影与主题效果
        if st is not None:
            sh._element.remove(st)
        return sh

    def card(self, s, x, y, w, h, fill="card", line="line", name="卡片底"):
        return self.rect(s, x, y, w, h, fill, line, MSO_SHAPE.ROUNDED_RECTANGLE, name, radius=0.09)

    def _fill_text(self, tf, paras, pt, color, align, anchor, spacing=None, after=0):
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        body = tf._txBody.find(qn("a:bodyPr"))
        for c in list(body):
            body.remove(c)
        for i, runs in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = spacing or 1.0
            p.space_before = Pt(0)
            p.space_after = Pt(after)
            pieces = []
            for text, bold in runs:
                for k, seg in enumerate(text.split("\v")):
                    pieces.append((seg, bold, k > 0))
            for text, bold, brk in pieces:
                if brk:
                    p.add_line_break()
                r = p.add_run()
                r.text = text
                f = r.font
                f.size, f.bold, f.name = Pt(pt), bold, FONT
                self.color(f.color, color)
                rpr = r._r.get_or_add_rPr()
                rpr.set("lang", "zh-CN")
                ea = rpr.makeelement(qn("a:ea"), {"typeface": FONT})
                lat = rpr.find(qn("a:latin"))
                lat.addnext(ea)

    def text(self, s, x, y, w, h, text, pt, color="text", bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, name="文本",
             spacing=None, after=0):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = name
        paras = text if isinstance(text, list) else [text]
        rich = []
        for t in paras:
            runs = [(seg, bold or i % 2 == 1) for i, seg in enumerate(t.split("**")) if seg]
            rich.append(runs or [("", bold)])
        self._fill_text(tb.text_frame, rich, pt, color, align, anchor, spacing, after)
        return tb

    def content_page(self, slide, suffix=""):
        """内容页通用页眉：标题 + 导语 + 页脚。返回内容区起点 y。"""
        title = slide.title + suffix
        pt = fit_pt([title], CW, 0.62, 30, 22, True)
        th = 0.62
        if pt is None:
            pt, th = fit_pt([title], CW, 1.0, 24, 18, True) or 18, 1.0
        s = self.page(title, (MX, 0.62, CW, th), pt)
        self.rect(s, MX, 0.42, 0.55, 0.07, "accent", name="装饰-题标")
        y = 0.62 + th + 0.12
        lead = " ".join(slide.lead)
        if lead:
            lpt = fit_pt([lead], CW, 0.62, 16, 13) or 13
            lh = text_h(lead, lpt, CW)
            self.text(s, MX, y, CW, lh + 0.04, lead, lpt, "muted", name="导语")
            y += lh + 0.04
        self.notes(s, slide)
        return s, max(TOP if lead else TOP - 0.3, y + 0.28)

    def notes(self, s, slide):
        if slide.notes:
            s.notes_slide.notes_text_frame.text = "\n".join(slide.notes)

    def footers(self):
        slides = list(self.prs.slides)
        for i, s in enumerate(slides, 1):
            tone = getattr(self, "_tone", {}).get(i, "muted")
            if tone is None:
                continue
            f = self.footer
            while f and text_w(f, 11) > CW - 2:
                f = f[:-2].rstrip("…") + "…"
            self.text(s, MX, 6.96, CW - 1.6, 0.24, f, 11, tone, name="页脚")
            self.text(s, W - MX - 1.2, 6.96, 1.2, 0.24, f"{i:02d} / {len(slides):02d}", 11, tone, align=PP_ALIGN.RIGHT, name="页码")

    def tone(self, color):
        self.__dict__.setdefault("_tone", {})[len(self.prs.slides)] = color


def chunk(items, size):
    return [items[i:i + size] for i in range(0, len(items), size)] or [[]]


def balanced(items, size):
    """均匀分页，避免最后一页只剩一条。"""
    n = len(items)
    pages = max(1, -(-n // size))
    base, extra = divmod(n, pages)
    out, i = [], 0
    for p in range(pages):
        k = base + (1 if p < extra else 0)
        out.append(items[i:i + k])
        i += k
    return out


def grid(n, cols, top, bottom, gap=0.28, rows=None):
    rows = rows or -(-n // cols)
    w = (CW - gap * (cols - 1)) / cols
    h = (bottom - top - gap * (rows - 1)) / rows
    return [(MX + (i % cols) * (w + gap), top + (i // cols) * (h + gap), w, h) for i in range(n)]


def suffix(i, n):
    return f"（{i + 1}/{n}）" if n > 1 else ""


# ---------------------------------------------------------------- 版式

def r_cover(d, sl):
    pt = fit_pt([sl.title], 7.0, 2.5, 46, 26, True) or 26
    s = d.page(smart_break(sl.title, pt, 7.0), (MX, 1.75, 7.0, 2.55), pt, anchor=MSO_ANCHOR.BOTTOM, name="封面标题")
    # 右侧几何构成：全部是可编辑的原生形状
    d.rect(s, 8.75, 0, W - 8.75, H, "deep", name="装饰-色块")
    d.rect(s, 8.75, 4.35, 2.3, H - 4.35, "accent", name="装饰-色块")
    d.rect(s, 11.05, 0, W - 11.05, 2.2, "soft", name="装饰-色块")
    d.rect(s, 9.55, 2.2, 3.0, 3.0, "glow", shape=MSO_SHAPE.OVAL, name="装饰-圆")
    d.rect(s, 11.05, 4.35, 1.5, 1.5, "bg", shape=MSO_SHAPE.OVAL, name="装饰-圆")
    d.rect(s, MX, 0.8, 0.9, 0.1, "accent", name="装饰-题标")
    lead = " ".join(sl.lead)
    if lead:
        lpt = fit_pt([lead], 6.9, 1.0, 20, 14) or 14
        d.text(s, MX, 4.55, 6.9, 1.02, lead, lpt, "muted", name="副标题")
    info = [plain(x).replace("|", "·") for x in sl.items]
    if info:
        ipt = fit_pt(["　".join(info)], 6.9, 0.62, 14, 12) or 12
        d.text(s, MX, 6.05, 6.9, 0.64, "　".join(info), ipt, "text", name="封面信息")
    d.notes(s, sl)
    d.tone(None)


def r_section(d, sl):
    pt = fit_pt([sl.title], 9.6, 2.0, 44, 26, True) or 26
    s = d.page(sl.title, (MX + 0.6, 2.35, 9.6, 2.05), pt, "on_deep", MSO_ANCHOR.BOTTOM, name="章节标题")
    bg = d.rect(s, 0, 0, W, H, "deep", name="装饰-背景")
    s.shapes._spTree.remove(bg._element)
    s.shapes._spTree.insert(2, bg._element)
    d.rect(s, MX, 2.35, 0.1, 2.9, "accent", name="装饰-竖线")
    lead = " ".join(sl.lead)
    if lead:
        lpt = fit_pt([lead], 9.6, 0.8, 18, 13) or 13
        d.text(s, MX + 0.6, 4.55, 9.6, 0.82, lead, lpt, "on_deep", name="章节导语")
    d.notes(s, sl)
    d.tone("on_deep")


def r_agenda(d, sl):
    items = [split_item(x) for x in sl.items] or [("", "")]
    pages = balanced(items, 8)
    for pi, part in enumerate(pages):
        title = sl.title + suffix(pi, len(pages))
        tpt = fit_pt([title], 3.3, 1.5, 36, 20, True) or 20
        th = text_h(title, tpt, 3.3, True) + 0.05
        s = d.page(title, (MX, 0.98, 3.3, th), tpt, name="目录标题")
        panel = d.rect(s, 0, 0, 4.5, H, "soft", name="装饰-侧栏")
        s.shapes._spTree.remove(panel._element)
        s.shapes._spTree.insert(2, panel._element)
        d.rect(s, MX, 0.72, 0.55, 0.07, "accent", name="装饰-题标")
        lead = " ".join(sl.lead)
        if lead:
            lpt = fit_pt([lead], 3.2, 3.2, 16, 13) or 13
            d.text(s, MX, 0.98 + th + 0.2, 3.2, 3.3, lead, lpt, "muted", name="导语", spacing=1.1)
        n = len(part)
        x0, w0, top = 5.2, W - 5.2 - MX, 0.85
        rh = min(1.12, (BOTTOM - top) / n)
        off = top + (BOTTOM - top - rh * n) / 2
        heads = [a or b for a, b in part]
        subs = [b if a else "" for a, b in part]
        hp = fit_pt(heads, w0 - 1.1, 0.36, 20, 14, True) or 14
        for i in range(n):
            y = off + i * rh
            if i:
                d.rect(s, x0, y - 0.005, w0, 0.012, "line", name="装饰-分隔线")
            two = bool(subs[i]) and rh >= 0.72
            d.text(s, x0, y, 0.85, rh, f"{pi * len(pages[0]) + i + 1:02d}", 24 if rh > 0.7 else 18, "accent", True, anchor=MSO_ANCHOR.MIDDLE, name=f"序号 {i + 1}")
            if two:
                d.text(s, x0 + 1.0, y + rh / 2 - 0.36, w0 - 1.0, 0.38, heads[i], hp, bold=True, name=f"目录 {i + 1}")
                sp = fit_pt([subs[i]], w0 - 1.0, 0.27, 13, 12) or 12
                d.text(s, x0 + 1.0, y + rh / 2 + 0.06, w0 - 1.0, 0.27, subs[i], sp, "muted", name=f"目录说明 {i + 1}")
            else:
                d.text(s, x0 + 1.0, y, w0 - 1.0, rh, heads[i], hp, bold=True, anchor=MSO_ANCHOR.MIDDLE, name=f"目录 {i + 1}")
        d.notes(s, sl)


def r_kpi(d, sl):
    items = [[plain(p).strip() for p in x.split("|")] + ["", ""] for x in sl.items]
    if not items:
        return r_cards(d, sl)
    pages = balanced(items, 6)
    for pi, part in enumerate(pages):
        s, y0 = d.content_page(sl, suffix(pi, len(pages)))
        n = len(part)
        cols = n if n <= 4 else 3
        rects = grid(n, cols, y0, BOTTOM if n > 4 else min(BOTTOM, y0 + 3.7))
        w, h = rects[0][2], rects[0][3]
        iw = w - 0.6
        vp = fit_line([p[0] for p in part], iw, 60 if n <= 4 else 36, 16)
        if vp is None:
            d.warn.append(f"第 {sl.no} 页指标数字过长，请换成“万/亿”等单位")
            vp = 16
        lp = fit_pt([p[1] for p in part], iw, 0.37, 19, 13, True) or 13
        vh = vp * LINE / 72 + 0.02
        nh = h - 0.6 - vh - 0.5
        np_ = fit_pt([p[2] for p in part], iw, nh, 16, 12, spacing=1.12)
        if np_ is None:
            d.warn.append(f"第 {sl.no} 页指标说明过长，请精简")
            np_ = 12
        if n <= 4:  # 卡片高度贴合内容，余量均衡留白
            nh = min(nh, max(text_h(p[2], np_, iw, spacing=1.12) for p in part) + 0.1)
            fit = max(2.9, 0.3 + vh + 0.5 + nh + 0.35)
            rects = [(x, y + max(0, (BOTTOM - y0 - fit) * 0.25), w, fit) for x, y, w, _ in rects]
        for i, ((x, y, w, h), p) in enumerate(zip(rects, part)):
            hot = i == 0 and pi == 0
            d.card(s, x, y, w, h, "deep" if hot else "card", None if hot else "line")
            if not hot:
                d.rect(s, x + 0.3, y, 0.5, 0.06, "accent", name="装饰-题标")
            d.text(s, x + 0.3, y + 0.3, iw, vh, p[0], vp, "on_deep" if hot else "accent", True, name=f"指标 {i + 1}")
            d.text(s, x + 0.3, y + 0.34 + vh, iw, 0.38, p[1], lp, "on_deep" if hot else "text", True, name=f"指标名 {i + 1}")
            if p[2]:
                d.text(s, x + 0.3, y + 0.3 + vh + 0.5, iw, nh, p[2], np_, "on_deep" if hot else "muted", name=f"指标说明 {i + 1}", spacing=1.12)


def list_height(items, pt, width, after):
    return sum(text_h(plain(t), pt, width - 0.26, spacing=1.08) + after / 72 for t in items)


def bullets(d, s, x, y, w, items, pt, after, color, dot, name):
    """真实可编辑的列表：圆点单独成形，文字逐条成框，行高由测量得到。"""
    for i, t in enumerate(items):
        h = text_h(plain(t), pt, w - 0.26, spacing=1.08)
        d.rect(s, x, y + pt * LINE / 144 - 0.04, 0.08, 0.08, dot, shape=MSO_SHAPE.OVAL, name="装饰-圆点")
        d.text(s, x + 0.26, y, w - 0.26, h + 0.03, t, pt, color, name=f"{name} {i + 1}", spacing=1.08)
        y += h + after / 72


def r_compare(d, sl):
    groups = sl.groups or [("", sl.items)]
    if len(groups) < 2:
        return r_cards(d, sl)
    pages = [groups] if len(groups) <= 3 else balanced(groups, 3)
    for pi, part in enumerate(pages):
        s, y0 = d.content_page(sl, suffix(pi, len(pages)))
        rects = grid(len(part), len(part), y0, BOTTOM, 0.32)
        w, h = rects[0][2], rects[0][3]
        iw = w - 0.7
        hp = fit_pt([g[0] for g in part], iw, 0.42, 20, 14, True) or 14
        pt, after = next(((p, a) for p, a in ((20, 18), (19, 16), (18, 14), (17, 12), (16, 10), (15, 9), (14, 8), (13, 7), (12, 6))
                          if all(list_height(g[1], p, iw, a) <= h - 1.25 for g in part)), (None, 6))
        if pt is None:
            d.warn.append(f"第 {sl.no} 页对比内容过多，请精简或拆页")
            pt = 12
        fit = max(list_height(g[1], pt, iw, after) for g in part) + 1.35
        if fit < h:
            h = max(fit, 3.0)
            rects = [(x, y, w, h) for x, y, w, _ in rects]
        for i, ((x, y, w, h), (head, items)) in enumerate(zip(rects, part)):
            hot = i == len(part) - 1
            d.card(s, x, y, w, h, "deep" if hot else "card", None if hot else "line")
            fg = "on_deep" if hot else "text"
            d.text(s, x + 0.35, y + 0.32, iw, 0.44, head, hp, fg, True, name=f"对比标题 {i + 1}")
            d.rect(s, x + 0.35, y + 0.88, iw, 0.015, "glow" if hot else "line", name="装饰-分隔线")
            bullets(d, s, x + 0.35, y + 1.1, iw, items, pt, after, fg, "glow" if hot else "accent", f"对比 {i + 1} 要点")


def r_steps(d, sl):
    items = [split_item(x) for x in (sl.items or [f"{g[0]}：{'；'.join(g[1])}" for g in sl.groups])]
    if not items:
        return r_section(d, sl)
    pages, no = balanced(items, 5), 0
    for pi, part in enumerate(pages):
        s, y0 = d.content_page(sl, suffix(pi, len(pages)))
        n = len(part)
        rects = grid(n, n, y0 + 0.95, min(BOTTOM, y0 + 4.5), 0.24)
        w, h = rects[0][2], rects[0][3]
        iw = w - 0.44
        heads = [a or b for a, b in part]
        subs = [b if a else "" for a, b in part]
        hp = fit_pt(heads, iw, 0.75, 20, 13, True) or 13
        hh = max(text_h(t, hp, iw, True) for t in heads)
        sp = fit_pt(subs, iw, h - 0.75 - hh, 17, 12, spacing=1.18)
        if sp is None:
            d.warn.append(f"第 {sl.no} 页步骤说明过长，请精简")
            sp = 12
        h = min(h, max(2.4, 0.8 + hh + max(text_h(t, sp, iw, spacing=1.18) for t in subs)))
        lift = max(0, (BOTTOM - y0 - 0.95 - h) * 0.3)
        y0 += lift
        rects = [(x, y + lift, w, h) for x, y, w, _ in rects]
        d.rect(s, rects[0][0] + 0.3, y0 + 0.29, rects[-1][0] - rects[0][0], 0.03, "line", name="装饰-连线")
        for i, (x, y, w, h) in enumerate(rects):
            no += 1
            d.rect(s, x, y0, 0.6, 0.6, "accent" if i == 0 and pi == 0 else "deep", shape=MSO_SHAPE.OVAL, name="装饰-圆")
            d.text(s, x, y0 + 0.13, 0.6, 0.34, str(no), 18, "on_deep", True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, f"步骤序号 {no}")
            d.card(s, x, y, w, h)
            d.text(s, x + 0.22, y + 0.28, iw, hh + 0.03, heads[i], hp, bold=True, name=f"步骤 {no}")
            if subs[i]:
                d.text(s, x + 0.22, y + 0.42 + hh, iw, h - 0.62 - hh, subs[i], sp, "muted", name=f"步骤说明 {no}", spacing=1.18)


def r_table(d, sl):
    if len(sl.table) < 2:
        fail(f"第 {sl.no} 页是表格版式，但没有找到至少两行的 Markdown 表格。")
    head, rows = sl.table[0], sl.table[1:]
    n = max(len(r) for r in sl.table)
    head = head + [""] * (n - len(head))
    rows = [r + [""] * (n - len(r)) for r in rows]
    want = [max(4.0, min(20.0, max(sum(char_w(c) for c in r[k]) for r in [head] + rows))) for k in range(n)]
    widths = [CW * x / sum(want) for x in want]
    y0 = TOP + (0.1 if sl.lead else 0)

    def heights(pt, part):
        return [max(0.46, max(text_h(c, pt, widths[k] - 0.3) for k, c in enumerate(r)) + 0.2) for r in part]

    plan = None
    for pt in (16, 15, 14, 13, 12):
        if sum(heights(pt, [head] + rows)) <= BOTTOM - y0 - 0.1:
            plan = (pt, [rows])
            break
    if plan is None:  # 一页放不下就自动续页，每页重复表头
        pt, pages, cur = 13, [], []
        for r in rows:
            if cur and sum(heights(pt, [head] + cur + [r])) > BOTTOM - y0 - 0.1:
                pages.append(cur)
                cur = []
            cur.append(r)
        plan = (pt, pages + [cur])
    pt, pages = plan
    num = [all(re.match(r"^[¥$+\-]?[\d,.]+\s*[%万亿元人天次小时]*$", r[k]) for r in rows if r[k]) for k in range(n)]
    short = [max(sum(char_w(c) for c in r[k]) for r in [head] + rows) <= 6 for k in range(n)]
    for pi, part in enumerate(pages):
        s, y = d.content_page(sl, suffix(pi, len(pages)))
        hs = heights(pt, [head] + part)
        room = BOTTOM - y - 0.1 - sum(hs)
        if room > 0:  # 行数少时把行距撑开一些，避免页面头重脚轻
            hs = [h + min(0.3, room / len(hs)) for h in hs]
        gf = s.shapes.add_table(len(part) + 1, n, Inches(MX), Inches(y), Inches(CW), Inches(sum(hs)))
        gf.name = "数据表"
        tb = gf.table
        pr = tb._tbl.tblPr
        for a in ("bandRow", "firstRow"):
            pr.set(a, "1" if a == "firstRow" else "0")
        sid = pr.find(qn("a:tableStyleId"))
        if sid is not None:
            sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # 无样式，由单元格自带格式控制
        for k in range(n):
            tb.columns[k].width = Inches(widths[k])
        for i, r in enumerate([head] + part):
            tb.rows[i].height = Inches(hs[i])
            for k, val in enumerate(r):
                c = tb.cell(i, k)
                c.margin_left = c.margin_right = Inches(0.15)
                c.margin_top = c.margin_bottom = Inches(0.06)
                c.fill.solid()
                d.color(c.fill.fore_color, "deep" if i == 0 else ("card" if i % 2 else "soft"))
                tf = c.text_frame
                al = PP_ALIGN.LEFT if k == 0 or not (num[k] or short[k]) else (PP_ALIGN.RIGHT if num[k] else PP_ALIGN.CENTER)
                p = tf.paragraphs[0]
                p.alignment = al
                run = p.add_run()
                run.text = val
                f = run.font
                f.size, f.name = Pt(pt), FONT
                f.bold = i == 0 or k == 0
                d.color(f.color, "on_deep" if i == 0 else "text")
                rpr = run._r.get_or_add_rPr()
                rpr.find(qn("a:latin")).addnext(rpr.makeelement(qn("a:ea"), {"typeface": FONT}))
                c.vertical_anchor = MSO_ANCHOR.MIDDLE


def r_cards(d, sl):
    items = [split_item(x) for x in sl.items]
    for head, sub in sl.groups:
        items.append((head, "；".join(plain(x) for x in sub)))
    if not items:
        return r_section(d, sl)
    y_probe = TOP + 0.1

    def plan(size):
        for part in balanced(items, size):
            n = len(part)
            cols = {1: 1, 2: 2, 3: 3, 4: 2}.get(n, 3)
            _, _, w, h = grid(n, cols, y_probe, BOTTOM)[0]
            hh = 0.5 if any(a for a, _ in part) else 0
            if fit_pt([b for _, b in part], w - 0.7, h - 0.62 - hh, 18, 13, spacing=1.12) is None:
                return False
        return True

    size = next((k for k in (6, 4, 3, 2, 1) if plan(k)), None)
    if size is None:
        d.warn.append(f"第 {sl.no} 页有单条内容过长，请拆成多条")
        size = 1
    pages, no = balanced(items, size), 0
    for pi, part in enumerate(pages):
        s, y0 = d.content_page(sl, suffix(pi, len(pages)))
        n = len(part)
        cols = {1: 1, 2: 2, 3: 3, 4: 2}.get(n, 3)
        rects = grid(n, cols, y0, BOTTOM if n > 3 else min(BOTTOM, y0 + 3.9))
        w, h = rects[0][2], rects[0][3]
        titled = any(a for a, _ in part)
        hp = fit_pt([a for a, _ in part], w - 1.25, 0.4, 20, 14, True) or 14
        hh = 0.5 if titled else 0
        bp = fit_pt([b for _, b in part], w - 0.7, h - 0.62 - hh, 17, 12, spacing=1.12) or 12
        for i, ((x, y, w, h), (a, b)) in enumerate(zip(rects, part)):
            no += 1
            d.card(s, x, y, w, h)
            d.rect(s, x, y + 0.34, 0.07, 0.4, "accent", name="装饰-竖线")
            if titled:
                d.text(s, x + 0.35, y + 0.32, w - 1.25, 0.42, a or b, hp, bold=True, name=f"卡片标题 {no}")
                d.text(s, x + w - 0.85, y + 0.34, 0.55, 0.36, f"{no:02d}", 16, "glow", True, PP_ALIGN.RIGHT, name=f"卡片序号 {no}")
            if b and (a or not titled):
                d.text(s, x + 0.35, y + 0.34 + hh, w - 0.7, h - 0.56 - hh, b, bp, "muted" if titled else "text", name=f"卡片正文 {no}", spacing=1.12)


def r_summary(d, sl):
    items = [split_item(x) for x in sl.items]
    pages, no = balanced(items, 5), 0
    for pi, part in enumerate(pages):
        title = sl.title + suffix(pi, len(pages))
        pt = fit_pt([title], 4.0, 2.3, 36, 22, True) or 22
        th = text_h(title, pt, 4.0, True) + 0.05
        s = d.page(title, (MX, 1.3, 4.0, th), pt, "on_deep", name="总结标题")
        bg = d.rect(s, 0, 0, W, H, "deep", name="装饰-背景")
        s.shapes._spTree.remove(bg._element)
        s.shapes._spTree.insert(2, bg._element)
        d.rect(s, MX, 0.95, 0.9, 0.1, "accent", name="装饰-题标")
        lead = " ".join(sl.lead)
        if lead:
            lpt = fit_pt([lead], 4.0, 2.3, 17, 13, spacing=1.12) or 13
            d.text(s, MX, 1.3 + th + 0.25, 4.0, 2.35, lead, lpt, "on_deep", name="总结导语", spacing=1.12)
        if part:
            x0, w0, top, n = 5.6, W - 5.6 - MX, 0.95, len(part)
            gap = 0.2
            h = min(1.35, (BOTTOM - top - gap * (n - 1)) / n)
            y = top + (BOTTOM - top - h * n - gap * (n - 1)) / 2
            iw = w0 - 1.35
            heads = [a or b for a, b in part]
            subs = [b if a else "" for a, b in part]
            two = any(subs)
            hp = fit_pt(heads, iw, 0.36 if two else h - 0.2, 18, 13, True) or 13
            sp = fit_pt(subs, iw, h - 0.68, 14, 12) if two else 12
            if sp is None:
                d.warn.append(f"第 {sl.no} 页总结说明过长，请精简")
                sp = 12
            for i in range(n):
                no += 1
                d.card(s, x0, y, w0, h, "card", None)
                d.text(s, x0 + 0.3, y, 0.7, h, f"{no:02d}", 22, "accent", True, anchor=MSO_ANCHOR.MIDDLE, name=f"总结序号 {no}")
                if subs[i]:
                    sh = text_h(subs[i], sp, iw)
                    y1 = y + (h - 0.4 - sh - 0.04) / 2
                    d.text(s, x0 + 1.05, y1, iw, 0.38, heads[i], hp, bold=True, name=f"总结 {no}")
                    d.text(s, x0 + 1.05, y1 + 0.42, iw, sh + 0.03, subs[i], sp, "muted", name=f"总结说明 {no}")
                else:
                    d.text(s, x0 + 1.05, y, iw, h, heads[i], hp, bold=True, anchor=MSO_ANCHOR.MIDDLE, name=f"总结 {no}")
                y += h + gap
        d.notes(s, sl)
        d.tone("on_deep")


RENDER = {"cover": r_cover, "agenda": r_agenda, "section": r_section, "kpi": r_kpi, "compare": r_compare, "steps": r_steps,
          "table": r_table, "cards": r_cards, "summary": r_summary}


# ---------------------------------------------------------------- 巡检

RESIDUE = re.compile(
    r"\bTODO\b|\bTBD\b|\bFIXME\b|lorem\s+ipsum|占位(?:符|文字|文本)|待(?:补充|填写|完善)|此处(?:填写|插入|添加)|X{3,}|某某(?:公司|部门)"
    r"|(?:单击|点击)此处|Click to (?:add|edit)|\{\{.*?\}\}|\[(?:插入|填写)[^\]]*\]", re.I)
MIN_PT = 11
EMU = 914400


class Box:
    """一段文字的估算占位。单位英寸。"""

    def __init__(self, name, frame, text_rect, text, kind):
        self.name, self.frame, self.rect, self.text, self.kind = name, frame, text_rect, text, kind


def lst_size(el, lvl):
    if el is None:
        return None
    node = el.find(qn(f"a:lvl{lvl + 1}pPr"))
    rpr = node.find(qn("a:defRPr")) if node is not None else None
    return int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else None


def inherited_size(shape, slide, lvl):
    """按 PowerPoint 继承链求字号：形状 → 版式占位符 → 母版占位符 → 母版文本样式 → 18。"""
    body = shape._element.find(qn("p:txBody"))
    size = lst_size(body.find(qn("a:lstStyle")) if body is not None else None, lvl)
    if size:
        return size
    layout, master = slide.slide_layout, slide.slide_layout.slide_master
    if shape.is_placeholder:
        ph = shape.placeholder_format
        for holder in (layout, master):
            for p in holder.placeholders:
                f = p.placeholder_format
                same = f.idx == ph.idx if holder is layout else f.type == ph.type
                if same:
                    b = p._element.find(qn("p:txBody"))
                    size = lst_size(b.find(qn("a:lstStyle")) if b is not None else None, lvl)
                    if size:
                        return size
        styles = master._element.find(qn("p:txStyles"))
        if styles is not None:
            is_title = "TITLE" in str(ph.type)
            size = lst_size(styles.find(qn("p:titleStyle" if is_title else "p:bodyStyle")), lvl)
            if size:
                return size
    return 18.0


YAHEI = ("微软雅黑", "microsoft yahei", "msyh")


def theme_ea_font(slide):
    """主题正文的中文字体名，用来决定行高系数。"""
    master = slide.slide_layout.slide_master
    part = next((r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme")), None)
    if part is None:
        return ""
    minor = parse_xml(part.blob).find(".//" + qn("a:minorFont"))
    if minor is None:
        return ""
    ea = minor.find(qn("a:ea"))
    if ea is not None and ea.get("typeface"):
        return ea.get("typeface")
    return next((f.get("typeface", "") for f in minor.findall(qn("a:font")) if f.get("script") == "Hans"), "")


def line_factor(p, default_font):
    """微软雅黑单倍行高约 1.33 倍字号，宋体、等线、Arial 等约 1.2 倍。"""
    name = ""
    for r in p._p.iter(qn("a:rPr")):
        ea = r.find(qn("a:ea"))
        lat = r.find(qn("a:latin"))
        name = (ea if ea is not None else lat).get("typeface", "") if (ea is not None or lat is not None) else ""
        if name:
            break
    if not name or name.startswith("+"):
        name = default_font
    return LINE if name.lower() in YAHEI else 1.2


def measure_frame(tf, shape, slide, width, scale=1.0, wrap=True, font=""):
    """返回 (高, 宽, 最小字号, 文本)。"""
    total = widest = 0.0
    smallest, texts = None, []
    for p in tf.paragraphs:
        runs = [(r.text, r.font.size.pt if r.font.size else None, bool(r.font.bold)) for r in p.runs]
        base = (inherited_size(shape, slide, p.level) if shape is not None else 18.0)
        text = "".join(t for t, _, _ in runs)
        sizes = [(s or base) * scale for t, s, _ in runs if t.strip()]
        pt = max(sizes) if sizes else base * scale
        if sizes:
            smallest = min(smallest or 999, min(sizes))
        bold = any(b for t, _, b in runs if t.strip())
        brk = "\n" * len(p._p.findall(qn("a:br")))
        lines = wrap_lines(text, pt, width, bold) if wrap else 1
        lines += len(brk)
        ls = p.line_spacing
        lh = ls.pt / 72 if hasattr(ls, "pt") else pt * line_factor(p, font) * (ls or 1.0) / 72
        before, after = (x.pt / 72 if x is not None and hasattr(x, "pt") else 0 for x in (p.space_before, p.space_after))
        total += lines * lh + before + after
        w = text_w(text, pt, bold)
        widest = max(widest, min(w, width) if wrap else w)
        texts.append(text)
    return total, widest, smallest, "\n".join(texts).strip()


def iter_shapes(shapes, tf=(1.0, 1.0, 0.0, 0.0)):
    """展开组合，返回 (shape, x, y, w, h) 的幻灯片绝对坐标（英寸）。"""
    sx, sy, ox, oy = tf
    for sh in shapes:
        if sh.left is None or sh.width is None:
            continue
        x, y, w, h = ox + sh.left * sx, oy + sh.top * sy, sh.width * sx, sh.height * sy
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            xf = sh._element.grpSpPr.find(qn("a:xfrm"))
            co, ce = xf.find(qn("a:chOff")), xf.find(qn("a:chExt"))
            kx = w / int(ce.get("cx")) if int(ce.get("cx")) else 1.0
            ky = h / int(ce.get("cy")) if int(ce.get("cy")) else 1.0
            yield from iter_shapes(sh.shapes, (kx, ky, x - int(co.get("x")) * kx, y - int(co.get("y")) * ky))
        else:
            yield sh, x / EMU, y / EMU, w / EMU, h / EMU


def audit_deck(path):
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        fail(f"无法打开 {Path(path).name}：文件可能损坏、被加密或不是真正的 pptx（{type(exc).__name__}）")
    sw, sh_ = prs.slide_width / EMU, prs.slide_height / EMU
    issues, stats = [], []

    def add(level, no, kind, where, detail, advice):
        issues.append({"level": level, "slide": no, "kind": kind, "where": where, "detail": detail, "advice": advice})

    fonts = Counter()
    if not len(prs.slides):
        add("Error", 0, "空文件", "-", "没有任何幻灯片", "检查生成步骤")
    for no, slide in enumerate(prs.slides, 1):
        boxes, chars, visual, sizes = [], 0, 0, []
        ea_font = theme_ea_font(slide)
        for sh, x, y, w, h in iter_shapes(slide.shapes):
            if sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA) or getattr(sh, "has_chart", False):
                visual += 1
            if getattr(sh, "has_table", False) and sh.has_table:
                visual += 1
                need, texts, tb = 0.0, [], sh.table
                for row in tb.rows:
                    rh = row.height / EMU
                    for k, cell in enumerate(row.cells):
                        if cell.is_spanned:
                            continue
                        cw = sum(tb.columns[j].width for j in range(k, min(len(tb.columns), k + (cell.span_width if cell.is_merge_origin else 1)))) / EMU
                        cw -= (cell.margin_left + cell.margin_right) / EMU
                        ch, _, mn, t = measure_frame(cell.text_frame, None, slide, cw, font=ea_font)
                        if t:
                            texts.append(t)
                            sizes.append((mn, f"{sh.name}：{t[:12]}"))
                            if not (cell.is_merge_origin and cell.span_height > 1):
                                rh = max(rh, ch + (cell.margin_top + cell.margin_bottom) / EMU)
                    need += rh
                boxes.append(Box(sh.name, (x, y, w, h), (x, y, w, need), "\n".join(texts), "table"))
                if need > h * 1.05 + 0.05 and y + need <= sh_:
                    add("Warning", no, "表格会被撑高", sh.name, f"表格设定高 {h:.2f} 英寸，文字约需 {need:.2f} 英寸", "增大行高或精简文字")
                continue
            if not sh.has_text_frame:
                continue
            tf = sh.text_frame
            if not tf.text.strip():
                if sh.is_placeholder:
                    add("Warning", no, "空占位符", sh.name, "占位符没有内容，编辑时会显示提示文字", "填写内容或删除该占位符")
                continue
            body = tf._txBody.find(qn("a:bodyPr"))
            norm = body.find(qn("a:normAutofit"))
            scale = int(norm.get("fontScale", "100000")) / 100000 if norm is not None else 1.0
            grow = body.find(qn("a:spAutoFit")) is not None
            wrap = body.get("wrap", "square") != "none"
            vert = body.get("vert", "horz") not in ("horz", None)
            ml, mr, mt, mb = (v / EMU for v in (tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom))
            fw, fh = (h, w) if vert else (w, h)
            th, tw, mn, text = measure_frame(tf, sh, slide, max(0.05, fw - ml - mr), scale, wrap, ea_font)
            if mn:
                sizes.append((mn, f"{sh.name}：{text[:12]}"))
            for p in tf.paragraphs:
                for r in p.runs:
                    if r.font.name:
                        fonts[r.font.name] += 1
            avail = fh - mt - mb
            # 标了“随文字调整形状”的框，PowerPoint 保存时本应已撑开；仍明显不够高说明并没有撑开
            if th > avail * (1.2 if grow else 1.04) + 0.03:
                add("Error", no, "文字溢出文本框", sh.name, f"文字约需高 {th:.2f} 英寸，文本框只有 {max(avail, 0):.2f} 英寸：「{text[:18]}」", "精简文字、加高文本框或减小字号")
            if not wrap and tw > fw - ml - mr + 0.05:
                add("Warning", no, "单行文字超宽", sh.name, f"文字约宽 {tw:.2f} 英寸，框宽 {fw:.2f} 英寸", "打开自动换行或加宽")
            anchor = body.get("anchor", "t")
            if vert or getattr(sh, "rotation", 0):
                rect = (x, y, w, h)
            else:
                top = {"ctr": y + mt + (avail - th) / 2, "b": y + h - mb - th}.get(anchor, y + mt)
                al = next((p.alignment for p in tf.paragraphs if p.alignment is not None), None)
                left = {PP_ALIGN.CENTER: x + ml + (fw - ml - mr - tw) / 2, PP_ALIGN.RIGHT: x + w - mr - tw}.get(al, x + ml)
                rect = (left, top, tw, th)
            boxes.append(Box(sh.name, (x, y, w, h), rect, text, "text"))
        for b in boxes:
            x, y, w, h = b.rect
            if x < -0.02 or y < -0.02 or x + w > sw + 0.02 or y + h > sh_ + 0.02:
                add("Error", no, "文字超出幻灯片", b.name, f"文字范围 x {x:.2f}–{x + w:.2f}，y {y:.2f}–{y + h:.2f}（页面 {sw:.2f}×{sh_:.2f}）：「{b.text[:18]}」", "移回页面内或精简文字")
            else:
                fx, fy, fw, fh = b.frame
                if fx < -0.02 or fy < -0.02 or fx + fw > sw + 0.02 or fy + fh > sh_ + 0.02:
                    add("Warning", no, "文本框越出页面", b.name, "文字目前仍在页面内，但边框已越界", "调整文本框位置或尺寸")
                elif b.kind == "text" and min(x, y, sw - x - w, sh_ - y - h) < 0.15:
                    add("Warning", no, "贴边", b.name, "文字距页面边缘不足 0.15 英寸，投影或打印可能被裁", "向内移动")
        for i, a in enumerate(boxes):
            for b in boxes[i + 1:]:
                ax, ay, aw, ah = a.rect
                bx, by, bw, bh = b.rect
                ox, oy = min(ax + aw, bx + bw) - max(ax, bx), min(ay + ah, by + bh) - max(ay, by)
                if ox > 0.06 and oy > 0.06 and ox * oy > 0.03 * min(aw * ah, bw * bh):
                    add("Error", no, "文字互相重叠", f"{a.name} × {b.name}", f"重叠约 {ox:.2f}×{oy:.2f} 英寸：「{a.text[:10]}」与「{b.text[:10]}」", "拉开两个文本框的距离")
        for mn, where in sizes:
            if mn < MIN_PT - 0.01:
                add("Error", no, "字号过小", where, f"{mn:.1f} 磅，低于可读下限 {MIN_PT} 磅", f"调到 {MIN_PT} 磅以上")
        joined = "\n".join(b.text for b in boxes)
        chars = len(re.sub(r"\s", "", joined))
        if not chars and not visual:
            add("Error", no, "空白页", "-", "没有文字、图片、图表或表格", "补充内容或删除该页")
        if chars > 480:
            add("Error", no, "文字过密", "-", f"单页 {chars} 字", "拆成两页，或把细节移到讲稿备注")
        elif chars > 320:
            add("Warning", no, "文字偏多", "-", f"单页 {chars} 字", "考虑精简")
        for m in RESIDUE.finditer(joined):
            add("Error", no, "占位内容残留", "-", f"发现「{m.group()}」", "替换为正式内容")
        t = slide.shapes.title
        if t is None or not t.text_frame.text.strip():
            add("Warning", no, "缺少标题", "-", "没有标题占位符，大纲视图与读屏软件无法识别", "使用带标题的版式")
        stats.append((no, (t.text_frame.text.strip() if t is not None else "") or "（无标题）", len(boxes), chars, min((m for m, _ in sizes), default=0)))
    if len(fonts) > 3:
        add("Warning", 0, "字体过多", "-", "、".join(f"{k}×{v}" for k, v in fonts.most_common(6)), "统一为 1～2 种字体")
    return issues, stats, (sw, sh_), fonts


def write_audit(path, src, issues, stats, size, fonts):
    err = sum(i["level"] == "Error" for i in issues)
    warn = len(issues) - err
    L = ["# PPT 版式体检报告", "", f"- 文件：`{src}`", f"- 结论：**{'通过' if not err else '未通过'}**，{err} 个 Error，{warn} 个 Warning",
         f"- 页面：{len(stats)} 页，{size[0]:.2f} × {size[1]:.2f} 英寸（{'16:9' if abs(size[0] / size[1] - 16 / 9) < 0.01 else '非 16:9'}）",
         f"- 字体：{'、'.join(k for k, _ in fonts.most_common(5)) or '继承主题'}", "", "## 问题清单", ""]
    if issues:
        L += ["| 级别 | 页 | 问题 | 位置 | 说明 | 建议 |", "|---|---:|---|---|---|---|"]
        for i in sorted(issues, key=lambda i: (i["level"] != "Error", i["slide"])):
            L.append("| " + " | ".join(str(i[k]).replace("|", "\\|").replace("\n", " ") for k in ("level", "slide", "kind", "where", "detail", "advice")) + " |")
    else:
        L.append("未发现问题。")
    L += ["", "## 逐页概况", "", "| 页 | 标题 | 文字块 | 字数 | 最小字号 |", "|---:|---|---:|---:|---:|"]
    L += [f"| {n} | {t.replace('|', ' ')} | {b} | {c} | {m:g} |" for n, t, b, c, m in stats]
    L += ["", "## 检查范围", "", "- 检查文字溢出、越界、互相重叠、字号下限（11 磅）、单页字数、空白页、占位内容残留。",
          "- 文字尺寸按字符宽度估算，与真实渲染有少量误差；图片里的字、动画和配色美感需要人工看一遍。"]
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- 命令

def cmd_build(args):
    src, dst = Path(args.input), Path(args.output)
    if not src.is_file():
        fail(f"找不到大纲文件：{src}")
    if dst.suffix.lower() != ".pptx":
        fail("输出文件名必须以 .pptx 结尾。")
    raw = src.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("gb18030", "replace")
    meta, slides = parse_outline(text)
    title = meta.get("title") or meta.get("标题") or slides[0].title or src.stem
    d = Deck(args.theme, meta.get("footer") or meta.get("页脚") or title)
    for sl in slides:
        RENDER[sl.layout](d, sl)
    d.footers()
    cp = d.prs.core_properties
    cp.title, cp.author, cp.last_modified_by = title, meta.get("author") or meta.get("作者") or "", ""
    cp.subject = cp.keywords = cp.comments = cp.category = ""
    cp.created = cp.modified = dt.datetime.now().replace(microsecond=0) if not args.fixed_date else dt.datetime(2026, 12, 20, 9, 0)
    cp.revision = 1
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        d.prs.save(str(dst))
    except PermissionError:
        fail(f"无法写入 {dst.name}，请先关闭正在打开它的 PowerPoint/WPS。")
    issues, stats, _, _ = audit_deck(dst)
    err = [i for i in issues if i["level"] == "Error"]
    print(f"成稿完成：{dst}")
    print(f"  大纲 {len(slides)} 页 → 成品 {len(stats)} 页｜主题 {args.theme}（{THEMES[args.theme]['label']}）")
    print("  版式：" + "、".join(s.layout for s in slides))
    print(f"  自检：{len(err)} 个 Error，{len(issues) - len(err)} 个 Warning")
    for w in d.warn:
        print("  提醒：" + w)
    for i in err:
        print(f"  Error 第 {i['slide']} 页 {i['kind']}：{i['detail']}")
    return 1 if err else 0


def cmd_audit(args):
    src = Path(args.input)
    if not src.is_file():
        fail(f"找不到输入文件：{src}")
    if src.suffix.lower() != ".pptx":
        fail("只支持 .pptx；旧版 .ppt 请先另存为 .pptx。")
    issues, stats, size, fonts = audit_deck(src)
    err = sum(i["level"] == "Error" for i in issues)
    if args.report:
        write_audit(args.report, src.name, issues, stats, size, fonts)
    print(f"体检完成：{src.name}｜{len(stats)} 页｜{err} 个 Error，{len(issues) - err} 个 Warning")
    for i in issues:
        print(f"  {i['level']} 第 {i['slide']} 页 {i['kind']}（{i['where']}）：{i['detail']}")
    if args.report:
        print(f"  报告：{args.report}")
    return 1 if err else 0


SAMPLE = """---
title: 2027 个人与团队 AI 提效年度规划
author: 示例作者
---

[cover]
# 2027 个人与团队 AI 提效年度规划
> 把重复劳动交给工具，把判断力留给自己
- 星河示例公司 数字化小组
- 2026 年 12 月

备注：开场一句话说明目的，今天只谈三件事：现状、做法、节奏。本文数据均为虚构示例。

---

[agenda]
# 目录
> 先看现状和目标，再看怎么做、分几步走、花多少钱。
- 年度目标 | 四个可以量化的结果
- 工作方式变化 | 从人找工具，到工具跟着流程走
- 落地路径 | 五步推进，每步都有验收
- 场景与投入 | 先做高频、低风险的场景
- 能力建设 | 让每个人都用得起来
- 总结与下一步 | 本周就能开始的三件事

---

[kpi]
# 年度目标：四个数字说清楚
> 以 2026 年第四季度的试点数据为基线，按季度复盘。
- 30% | 文档处理耗时下降 | 单份平均耗时从 42 分钟降到 29 分钟以内
- 12 个 | 可复用的工作流 | 每条流程都有负责人、说明书和验收清单
- 85% | 团队周活跃使用率 | 以真实完成的工作计，不看登录次数
- 0 起 | 敏感信息外泄 | 上线前全部通过脱敏与权限检查

备注：强调目标是节省时间，不是替代岗位。

---

[compare]
# 工作方式的四个变化
> 工具本身不难，难的是把它放进每天的流程里。
## 过去：人找工具
- 临时想起来才用，结果时好时坏
- 提示词散落在聊天记录里
- 质量全靠个人经验把关
- 做完就结束，没有沉淀
## 现在：流程带工具
- 固定场景配固定工作流
- 提示词和模板集中维护
- 机器先质检，人再做判断
- 每次复盘都更新说明书

---

[steps]
# 落地路径：五步推进
> 每一步都有明确产出，没有通过验收就不进入下一步。
1. 盘点场景：列出每周重复三次以上的工作，按耗时排序
2. 选定试点：优先挑高频、低风险、好验收的三个场景
3. 搭建流程：写清输入、步骤、质检标准和负责人
4. 小组试跑：先在一个小组跑四周，记录节省的时间
5. 推广固化：复盘后写成说明书，再推广到其他小组

---

[table]
# 场景优先级与投入
> 按“频次高、风险低、容易验收”排序，预算为示例数字。
| 场景 | 每周频次 | 预计节省 | 风险等级 | 启动时间 | 预算 |
|---|---|---|---|---|---|
| 周报与会议纪要 | 25 | 30% | 低 | 1 月 | 3,000 |
| 数据清洗与汇总 | 18 | 45% | 低 | 2 月 | 5,000 |
| 方案与汇报初稿 | 12 | 35% | 中 | 3 月 | 8,000 |
| 短视频粗剪 | 8 | 50% | 中 | 4 月 | 6,000 |
| 合同要点核对 | 5 | 20% | 高 | 暂缓 | 0 |

---

[cards]
# 能力建设：让每个人都用得起来
> 培训只是开始，关键是有人答疑、有模板可抄、有标准可对照。
- 入门课：一小时学会提问、给材料、说清楚要什么结果
- 模板库：把好用的提示词和文档模板集中存放，随时可取
- 答疑日：每周固定一小时，现场解决真实工作里的问题
- 质检单：发出去之前逐项核对事实、数字、格式和隐私
- 分享会：每月评选两个最省时间的做法，录成短视频
- 红线表：合同、薪酬、客户资料一律不上传外部平台

---

[summary]
# 总结与下一步
> 不求一步到位，先让三个场景真正跑起来，用省下来的时间说话。
- 本周：盘点场景 | 每人提交三件最想省掉的重复工作
- 下周：确定试点 | 选出三个场景，明确负责人和验收标准
- 四周后：首次复盘 | 对比试点前后的耗时，决定推广还是调整

备注：最后留五分钟提问，现场确认三位试点负责人。
"""


def cmd_make_sample(args):
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(SAMPLE, encoding="utf-8", newline="\n") if sys.version_info >= (3, 10) else out.write_bytes(SAMPLE.encode("utf-8"))
    print(f"已生成示例大纲：{out}（8 页，内容均为虚构）")
    return 0


def build_parser():
    ap = argparse.ArgumentParser(prog="ppt_auto_deck.py", description="Markdown 大纲 → 16:9 原生可编辑 PPT，并做版式巡检（离线）")
    ap.add_argument("--version", action="version", version=VERSION)
    sub = ap.add_subparsers(dest="cmd", required=True, metavar="{build,audit,make-sample}")
    b = sub.add_parser("build", help="大纲生成 PPT，并自动体检")
    b.add_argument("--input", required=True, help="Markdown 大纲")
    b.add_argument("--output", required=True, help="输出 .pptx")
    b.add_argument("--theme", choices=sorted(THEMES), default="editorial", help="主题，默认 editorial")
    b.add_argument("--fixed-date", action="store_true", help="写入固定的文件日期，便于复现同一份文件")
    b.set_defaults(func=cmd_build)
    a = sub.add_parser("audit", help="体检任意 .pptx；有 Error 时退出码为 1")
    a.add_argument("--input", required=True)
    a.add_argument("--report", help="输出 Markdown 体检报告")
    a.set_defaults(func=cmd_audit)
    s = sub.add_parser("make-sample", help="生成 8 页示例大纲")
    s.add_argument("--output", required=True)
    s.set_defaults(func=cmd_make_sample)
    return ap


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    args = build_parser().parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
