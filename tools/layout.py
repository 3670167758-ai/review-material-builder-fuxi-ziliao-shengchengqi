# -*- coding: utf-8 -*-
"""通用 Word 排版内核：A4 样式、段落/标题/表格、内联加粗/下标、角色着色。
从已验证的复习资料排版方案提炼；不含任何具体学科内容。"""
import re, sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


NAVY = RGBColor(0x16, 0x3F, 0x66)
ACC  = RGBColor(0x15, 0x60, 0xB8)
GREY = RGBColor(0x59, 0x59, 0x59)
INK  = RGBColor(0x1A, 0x1A, 0x1A)
DARK = RGBColor(0x1E, 0x3A, 0x5F)

# ---- semantic palette (2026-11-30)：颜色只表示角色，不做装饰 ----
RED    = RGBColor(0xC0, 0x00, 0x00)   # 考点 / 必背 / 高频
GREEN  = RGBColor(0x1E, 0x7B, 0x34)   # 答案 / 要点
ORANGE = RGBColor(0xB4, 0x53, 0x09)   # 易错 / 辨析 / 易混
PURPLE = RGBColor(0x6A, 0x1B, 0x9A)   # 公式 / 常数 / 数据
TINT = {"red": "FBE3E3", "green": "E6F2E8", "orange": "FCEBDC", "purple": "EEE5F6"}

# 标签 -> (字色, 底纹键)；按顺序匹配，长标签在前
LABELS = [
    ("【答案】", GREEN, "green"), ("【解析】", GREY, None),
    ("【公式】", PURPLE, "purple"), ("公式：", PURPLE, "purple"), ("公式:", PURPLE, "purple"),
    ("结果：", GREEN, "green"), ("结果:", GREEN, "green"),
    ("要点", GREEN, None), ("结论", GREEN, "green"),
    ("【易错】", ORANGE, "orange"), ("【辨析】", ORANGE, "orange"), ("【注意】", ORANGE, "orange"),
    ("易错", ORANGE, "orange"), ("辨析", ORANGE, "orange"), ("注意：", ORANGE, "orange"),
    ("【必背】", RED, "red"), ("必背", RED, "red"), ("高频", RED, "red"), ("考点", RED, "red"),
    ("已知：", GREY, None), ("已知:", GREY, None), ("求：", GREY, None),
    ("答：", GREEN, "green"), ("答:", GREEN, "green"),
]


def role_of(text):
    """按行首标签判定配色角色；无标签返回 None（正文黑色）。"""
    t = (text or "").lstrip()
    for _ in range(4):          # 跳过 **、- 等行首 Markdown 标记
        for mark in ("**", "* ", "- ", "> "):
            if t.startswith(mark):
                t = t[len(mark):].lstrip()
                break
        else:
            break
    for lab, col, tint in LABELS:
        if t.startswith(lab):
            return lab, col, tint
    return None

BODY_EA, HEAD_EA, NOTE_EA = "宋体", "黑体", "楷体"
LATIN = "Times New Roman"

CIRC = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


# ---------------- low level xml helpers ----------------
def _rfonts(run, ea, latin):
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    rf.set(qn("w:ascii"), latin)
    rf.set(qn("w:hAnsi"), latin)
    rf.set(qn("w:eastAsia"), ea)
    rf.set(qn("w:cs"), latin)


def set_font(run, ea=BODY_EA, latin=LATIN, size=10.5, bold=False,
             color=None, italic=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = latin
    if color is not None:
        run.font.color.rgb = color
    _rfonts(run, ea, latin)


def shade(el, hexcolor):
    pr = el.get_or_add_pPr() if el.tag.endswith("}p") else el
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    pr.append(sh)


def p_border(p, edge="bottom", color="1560B8", sz=12, space=4, val="single"):
    pPr = p._element.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    e = OxmlElement("w:" + edge)
    e.set(qn("w:val"), val)
    e.set(qn("w:sz"), str(sz))
    e.set(qn("w:space"), str(space))
    e.set(qn("w:color"), color)
    pBdr.append(e)


def spacing(p, align=None, left=None, first=None, hanging=None,
            before=0, after=3, line=1.5, keep=False, break_before=False,
            keep_lines=False):
    pf = p.paragraph_format
    if break_before:
        pf.page_break_before = True
    if align is not None:
        pf.alignment = align
    if left is not None:
        pf.left_indent = Cm(left)
    if hanging is not None:
        pf.first_line_indent = Cm(-hanging)
    elif first is not None:
        pf.first_line_indent = Cm(first)
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.keep_with_next = keep
    pf.keep_together = keep_lines
    pf.widow_control = True


def run_shade(run, hexcolor):
    """给单个 run 加底纹（用于【答案】等标签，不铺整段）。"""
    rPr = run._element.get_or_add_rPr()
    for old in rPr.findall(qn("w:shd")):
        rPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    rPr.append(shd)


# ---------------- document wrapper ----------------
class Book:
    def __init__(self):
        self.d = Document()
        self._page()
        self._styles()
        self._header_footer()
        self.first_h1 = True
        self.skip_break = False
        self.stats = {"h1": 0, "h2": 0, "h3": 0, "table": 0, "par": 0}

    def _page(self):
        s = self.d.sections[0]
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.top_margin, s.bottom_margin = Cm(2.4), Cm(2.2)
        s.left_margin, s.right_margin = Cm(2.2), Cm(2.2)
        s.header_distance, s.footer_distance = Cm(1.3), Cm(1.3)
        s.different_first_page_header_footer = True

    def _styles(self):
        st = self.d.styles
        n = st["Normal"]
        n.font.name = LATIN
        n.font.size = Pt(10.5)
        n.font.color.rgb = INK
        _style_ea(n, BODY_EA)
        n.paragraph_format.line_spacing = 1.5
        n.paragraph_format.space_after = Pt(3)

        for name, size, color, before, after, line in (
                ("Heading 1", 17.5, NAVY, 16, 10, 1.35),
                ("Heading 2", 13.5, NAVY, 14, 7, 1.35),
                ("Heading 3", 11.5, DARK, 10, 5, 1.3)):
            h = st[name]
            h.font.name = LATIN
            h.font.size = Pt(size)
            h.font.bold = True
            h.font.italic = False
            h.font.color.rgb = color
            _style_ea(h, HEAD_EA)
            pf = h.paragraph_format
            pf.space_before = Pt(before)
            pf.space_after = Pt(after)
            pf.line_spacing = line
            pf.keep_with_next = True

    def _header_footer(self):
        s = self.d.sections[0]
        hp = s.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = hp.add_run(getattr(self,'header_text',''))
        set_font(r, size=8.5, color=GREY)
        p_border(hp, "bottom", "AFC4DC", 6, 2)
        fp = s.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = fp.add_run("— ")
        set_font(r0, size=9, color=GREY)
        self._page_field(fp)
        r1 = fp.add_run(" —")
        set_font(r1, size=9, color=GREY)

    def _page_field(self, p):
        b = p.add_run(); e1 = OxmlElement("w:fldChar")
        e1.set(qn("w:fldCharType"), "begin"); b._element.append(e1)
        it = p.add_run(); ins = OxmlElement("w:instrText")
        ins.set(qn("xml:space"), "preserve"); ins.text = "PAGE"; it._element.append(ins)
        sp = p.add_run(); e2 = OxmlElement("w:fldChar")
        e2.set(qn("w:fldCharType"), "separate"); sp._element.append(e2)
        num = p.add_run("1"); set_font(num, size=9, color=GREY)
        en = p.add_run(); e3 = OxmlElement("w:fldChar")
        e3.set(qn("w:fldCharType"), "end"); en._element.append(e3)

    # ---------- inline ----------
    def inline(self, p, text, size=10.5, ea=BODY_EA, color=None, bold=False,
               bold_ea=HEAD_EA, bold_color=None):
        runs = []
        for i, seg in enumerate(re.split(r"\*\*", text)):
            if not seg:
                continue
            r = p.add_run(seg)
            if i % 2 == 1:
                set_font(r, ea=bold_ea, size=size, bold=True,
                         color=bold_color if bold_color is not None else NAVY)
            else:
                set_font(r, ea=ea, size=size, bold=bold, color=color)
            runs.append(r)
        return runs

    # ---------- blocks ----------
    def h1(self, text, nbrk=False):
        p = self.d.add_paragraph(style="Heading 1")
        if self.first_h1:
            spacing(p, before=0, after=12, line=1.3, keep=True, break_before=True)
            self.first_h1 = False
        elif self.skip_break or nbrk:
            self.skip_break = False
            spacing(p, before=6, after=12, line=1.3, keep=True)
        else:
            spacing(p, before=0, after=12, line=1.3, keep=True, break_before=True)
        self.inline(p, text, size=17.5, ea=HEAD_EA, bold=True, bold_color=NAVY)
        p_border(p, "bottom", "1560B8", 10, 5)
        self.stats["h1"] += 1
        return p

    def h2(self, text):
        p = self.d.add_paragraph(style="Heading 2")
        spacing(p, before=13, after=7, line=1.3, keep=True, keep_lines=True)
        self.inline(p, text, size=13.5, ea=HEAD_EA, bold=True, bold_color=NAVY)
        self.stats["h2"] += 1
        return p

    def h3(self, text):
        p = self.d.add_paragraph(style="Heading 3")
        spacing(p, before=9, after=4, line=1.28, keep=True, keep_lines=True)
        self.inline(p, text, size=11.5, ea=HEAD_EA, bold=True, bold_color=DARK)
        self.stats["h3"] += 1
        return p

    def para(self, text, first=0.74, left=0.0, line=1.5, after=3, before=0,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, color=None):
        p = self.d.add_paragraph()
        spacing(p, align=align, left=left, first=first, line=line,
                after=after, before=before)
        role = role_of(text) if color is None else None
        runs = self.inline(p, text, color=(role[1] if role else color))
        if role and role[2]:
            room = 0
            for r in runs:
                room += len(r.text or "")
                if room >= len(role[0]):
                    run_shade(r, TINT[role[2]])
                    break
        self.stats["par"] += 1
        return p

    def bullet(self, text, left=0.95, after=2):
        p = self.d.add_paragraph()
        spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=left, hanging=0.42,
                line=1.4, after=after)
        r = p.add_run("· ")
        set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=ACC)
        role = role_of(text)
        runs = self.inline(p, text, color=(role[1] if role else None))
        if role and role[2]:
            room = 0
            for rr in runs:
                room += len(rr.text or "")
                if room >= len(role[0]):
                    run_shade(rr, TINT[role[2]])
                    break
        self.stats["par"] += 1
        return p

    def note(self, text):
        p = self.d.add_paragraph()
        spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=0.38, line=1.35,
                before=2, after=8)
        shade(p._element, "F3F7FC")
        p_border(p, "left", "1560B8", 18, 6)
        self.inline(p, text, size=9.5, ea=NOTE_EA, color=GREY)
        self.stats["par"] += 1
        return p

    def labeled(self, label, text="", left=0.55, after=3, line=1.45):
        p = self.d.add_paragraph()
        spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=left, line=line, after=after)
        r = p.add_run(label)
        set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=NAVY)
        if text:
            self.inline(p, text)
        self.stats["par"] += 1
        return p

    def ansline(self, idx, text, left=1.15):
        p = self.d.add_paragraph()
        spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=left, hanging=0.62,
                line=1.4, after=2)
        r = p.add_run("（%d）" % idx)
        set_font(r, ea=HEAD_EA, size=9.5, bold=True, color=GREEN)
        self.inline(p, text, color=GREEN)
        self.stats["par"] += 1
        return p

    def table(self, rows, widths=None, head=True, size=9.0):
        rows = [r for r in rows if r]
        if not rows:
            return None
        ncol = max(len(r) for r in rows)
        rows = [r + [""] * (ncol - len(r)) for r in rows]
        t = self.d.add_table(rows=len(rows), cols=ncol)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = True
        total = 16.6
        if widths is None:
            if ncol == 2:
                widths = [total * 0.27, total * 0.73]
            elif ncol == 3:
                widths = [total * 0.20, total * 0.58, total * 0.22]
            elif ncol == 4:
                widths = [total * 0.16, total * 0.46, total * 0.19, total * 0.19]
            else:
                widths = [total / ncol] * ncol
        tblPr = t._element.tblPr
        mar = OxmlElement("w:tblCellMar")
        for side, val in (("top", 40), ("left", 80), ("bottom", 40), ("right", 80)):
            e = OxmlElement("w:" + side)
            e.set(qn("w:w"), str(val))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        tblPr.append(mar)
        for ri, row in enumerate(rows):
            tr = t.rows[ri]
            if head and ri == 0:
                trPr = tr._tr.get_or_add_trPr()
                th = OxmlElement("w:tblHeader")
                th.set(qn("w:val"), "true")
                trPr.append(th)
            for ci, cell in enumerate(row):
                c = t.cell(ri, ci)
                c.width = Cm(widths[ci])
                p = c.paragraphs[0]
                ishead = head and ri == 0
                spacing(p, align=WD_ALIGN_PARAGRAPH.CENTER if ishead
                        else WD_ALIGN_PARAGRAPH.LEFT,
                        line=1.2, after=0, before=0)
                if ishead:
                    shade(c._tc, "DCE6F1")
                    r = p.add_run(cell.strip())
                    set_font(r, ea=HEAD_EA, size=size, bold=True, color=NAVY)
                else:
                    self.inline(p, cell.strip(), size=size)
        # keep the table from splitting awkwardly: nudge following paragraph spacing
        p = self.d.add_paragraph()
        spacing(p, line=0.6, after=0, before=0)
        for r in p.runs:
            r.font.size = Pt(2)
        self.stats["table"] += 1
        return t

    def part_banner(self, title, sub=""):
        p = self.d.add_paragraph()
        spacing(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=4, line=1.4)
        r = p.add_run(title)
        set_font(r, ea=HEAD_EA, size=16, bold=True, color=NAVY)
        p_border(p, "bottom", "1560B8", 8, 8)
        if sub:
            p2 = self.d.add_paragraph()
            spacing(p2, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=14, line=1.4)
            r2 = p2.add_run(sub)
            set_font(r2, ea=NOTE_EA, size=10, color=GREY)
        self.skip_break = True

    def page_break(self):
        p = self.d.add_paragraph()
        spacing(p, after=0, before=0, line=1.0)
        p.add_run().add_break(WD_BREAK.PAGE)


def _style_ea(style, ea):
    rPr = style.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    rf.set(qn("w:eastAsia"), ea)
    rf.set(qn("w:ascii"), LATIN)
    rf.set(qn("w:hAnsi"), LATIN)


# ---------------- md / bank readers ----------------
def read(path):
    with open(path, encoding="utf-8") as f:
        return [ln.rstrip("\r\n").rstrip() for ln in f]


def clean_cell(s):
    return s.strip().strip("|").strip()


def md_rows(lines):
    out = []
    for ln in lines:
        s = ln.strip()
        if not s.startswith("|"):
            continue
        cells = [clean_cell(x) for x in s.strip("|").split("|")]
        if cells and all(re.fullmatch(r":?-{2,}:?", c or "-") for c in cells):
            continue
        out.append(cells)
    return out


def parse_generic(bk, lines):
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("|"):
            j = i
            while j < len(lines) and lines[j].strip().startswith("|"):
                j += 1
            rows = md_rows(lines[i:j])
            if rows:
                bk.table(rows)
            i = j
            continue
        if s.startswith("#"):
            lvl = len(s) - len(s.lstrip("#"))
            text = s[lvl:].strip()
            if lvl == 1:
                bk.h1(text)
            elif lvl == 2:
                bk.h2(text)
            else:
                bk.h3(text)
        elif s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
        elif s.startswith("> "):
            bk.note(s[2:].strip())
        elif s.startswith("**") and re.match(r"^\*\*\d+[\.、]", s) and s.count("**") >= 2:
            # bold numbered sub-heading like **1. 采油采气的两类举升方式**
            m = re.match(r"^\*\*(.+?)\*\*\s*[:：]?\s*(.*)$", s)
            if m:
                bk.h3(m.group(1).strip())
                if m.group(2).strip():
                    bk.para(m.group(2).strip())
            else:
                bk.para(s)
        else:
            bk.para(s)
        i += 1


# ---------------- bank sections ----------------
CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


def is_qhead(s):
    return bool(re.match(r"^\*\*\d+[\.、]", s))


def collect_answer(lines, i):
    out = []
    j = i
    while j < len(lines):
        s = lines[j].strip()
        if not s:
            k = j + 1
            while k < len(lines) and not lines[k].strip():
                k += 1
            if k >= len(lines):
                j = k
                break
            ns = lines[k].strip()
            if is_qhead(ns) or ns.startswith("#"):
                j = k
                break
            j += 1
            continue
        if is_qhead(s) or s.startswith("#"):
            break
        out.append(s)
        j += 1
    return out, j


def render_answer_block(bk, block):
    n = 0
    circ_hit = any(b.strip()[:1] in CIRCLED for b in block if b.strip())
    for s in block:
        s = s.strip()
        if not s:
            continue
        if s[0] in CIRCLED:
            n += 1
            bk.ansline(n, s[1:].strip())
        elif s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
        else:
            if circ_hit and n:
                n += 1
                bk.ansline(n, s)
            else:
                bk.para(s, left=1.05, first=0.0, line=1.45, after=2)
    return n


def part_terms(bk, lines, title):
    bk.h1(title)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("> "):
            bk.note(s[2:].strip())
            i += 1
            continue
        m = re.match(r"^\*\*(\d+)\.\s*(.+?)\*\*\s*[：:]?\s*(.*)$", s)
        if m:
            num, term, defi = m.group(1), m.group(2).strip(), m.group(3).strip()
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=0.85, hanging=0.62,
                    line=1.45, after=5)
            r = p.add_run(num + ". ")
            set_font(r, ea=HEAD_EA, size=10, bold=True, color=ACC)
            r = p.add_run(term)
            set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=NAVY)
            r = p.add_run("：")
            set_font(r, ea=HEAD_EA, size=10.5, bold=False, color=NAVY)
            bk.inline(p, defi)
            bk.stats["par"] += 1
        else:
            bk.para(s)
        i += 1


def part_fill(bk, lines, title):
    bk.h1(title)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("> "):
            bk.note(s[2:].strip())
            i += 1
            continue
        m = re.match(r"^\*\*(\d+)[\.、]?\*\*\s*(.*)$", s)
        if m:
            num, stem = m.group(1), m.group(2).strip()
            blanks = []

            def rep(mm):
                t = mm.group(1).strip()
                blanks.append(t)
                return "＿＿＿＿"

            stem2 = re.sub(r"（([^（）]*)）", rep, stem)
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=0.85, hanging=0.62,
                    line=1.45, after=1, before=2)
            r = p.add_run(num + ". ")
            set_font(r, ea=HEAD_EA, size=10, bold=True, color=ACC)
            bk.inline(p, stem2)
            good = [x for x in blanks if x]
            if good:
                p2 = bk.d.add_paragraph()
                spacing(p2, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=1.15,
                        line=1.3, after=7)
                r = p2.add_run("【答案】")
                set_font(r, ea=HEAD_EA, size=9, bold=True, color=ACC)
                r = p2.add_run("　".join(good) if len(good) <= 1 else "；".join(good))
                set_font(r, ea=NOTE_EA, size=9.5, color=GREY)
            else:
                p.paragraph_format.space_after = Pt(7)
                p.paragraph_format.left_indent = Cm(0.9)
                p.paragraph_format.first_line_indent = Cm(-0.62)
                for r in p.runs:
                    set_font(r, ea=NOTE_EA, size=9.5, color=GREY, bold=False)
        else:
            bk.para(s)
        i += 1


def part_choice(bk, lines, title):
    ans = {}
    for idx, ln in enumerate(lines):
        s = ln.strip()
        if not s.startswith("|"):
            continue
        cells = [clean_cell(c) for c in s.strip("|").split("|")]
        if cells and cells[0] in ("题号", "题 号"):
            vals = None
            for k in range(idx + 1, min(idx + 4, len(lines))):
                cand = lines[k].strip()
                if not cand.startswith("|"):
                    continue
                cc = [clean_cell(c) for c in cand.strip("|").split("|")]
                if cc and cc[0] in ("答案", "答 案"):
                    vals = cc
                    break
            if vals is None:
                continue
            for a, b in zip(cells[1:], vals[1:]):
                if re.fullmatch(r"\d+", a.strip()):
                    ans[int(a.strip())] = b.strip()
    bk.h1(title)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("|"):
            j = i
            while j < len(lines) and lines[j].strip().startswith("|"):
                j += 1
            rows = md_rows(lines[i:j])
            ncol = max((len(r) for r in rows), default=0)
            w = [1.45] + [(16.6 - 1.45) / max(ncol - 1, 1)] * max(ncol - 1, 0) if ncol > 1 else None
            bk.table(rows, widths=w)
            i = j
            continue
        m = re.match(r"^\*\*(\d+)[\.、]\*\*\s*(.*)$", s)
        if m:
            num, stem = int(m.group(1)), m.group(2).strip()
            j = i + 1
            opts = []
            while j < len(lines) and lines[j].strip():
                ln = lines[j].strip()
                mm = re.match(r"^([A-E])[\.．、]\s*(.*)$", ln)
                if mm:
                    opts.append(ln)
                elif opts:
                    opts[-1] = opts[-1] + ln
                elif not opts and not ln.startswith("**"):
                    stem = stem + ln
                j += 1
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=2, line=1.42,
                    keep=True, keep_lines=True)
            r = p.add_run("%d. " % num)
            set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=ACC)
            bk.inline(p, stem)
            if opts:
                p2 = bk.d.add_paragraph()
                spacing(p2, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=0.6, line=1.4,
                        after=1, keep=True, keep_lines=True)
                bk.inline(p2, "　".join(opts), size=10)
            p3 = bk.d.add_paragraph()
            spacing(p3, align=WD_ALIGN_PARAGRAPH.LEFT, left=0.6, line=1.3, after=7,
                    keep_lines=True)
            r = p3.add_run("【答案】" + ans.get(num, ""))
            set_font(r, ea=HEAD_EA, size=9.5, bold=True, color=ACC)
            i = j
            continue
        if s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
            i += 1
            continue
        m2 = re.match(r"^\*\*(.+?)\*\*\s*$", s)
        if m2:
            bk.h3(m2.group(1).strip())
            i += 1
            continue
        bk.para(s)
        i += 1


def part_qa(bk, lines, title=None):
    if title:
        bk.h1(title)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("> "):
            bk.note(s[2:].strip())
            i += 1
            continue
        m = re.match(r"^\*\*(\d+)[\.、]\s*(.+?)\*\*\s*(（[^）]*）)?\s*$", s)
        if m:
            num, q, tag = m.group(1), m.group(2).strip(), (m.group(3) or "").strip()
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=7, after=2, line=1.45,
                    keep=True, keep_lines=True)
            r = p.add_run(num + ". ")
            set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=ACC)
            r = p.add_run(q)
            set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=NAVY)
            if tag:
                r = p.add_run("　" + tag)
                set_font(r, ea=NOTE_EA, size=9, color=GREY)
            block, j = collect_answer(lines, i + 1)
            render_answer_block(bk, block)
            i = j
            continue
        if s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
        else:
            bk.para(s)
        i += 1


def part_case(bk, lines, title, sub=""):
    bk.h1(title)
    if sub:
        bk.note(sub)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("> "):
            bk.note(s[2:].strip())
            i += 1
            continue
        if s.startswith("|"):
            j = i
            while j < len(lines) and lines[j].strip().startswith("|"):
                j += 1
            rows = md_rows(lines[i:j])
            if rows:
                bk.table(rows)
            i = j
            continue
        if s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
            i += 1
            continue
        if s[0] in CIRCLED:
            # keep the original circled marker so numbering stays ①②③④⑤ and never resets
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=1.15, hanging=0.62,
                    line=1.4, after=2)
            r = p.add_run(s[0])
            set_font(r, ea=HEAD_EA, size=9.5, bold=True, color=GREEN)
            bk.inline(p, s[1:].strip(), color=GREEN)
            bk.stats["par"] += 1
            i += 1
            continue
        mq = re.match(r"^\*\*(\d+)[\.、]\*\*\s*(.*)$", s)
        if mq:
            qhead(bk, mq.group(1), mq.group(2).strip())
            i += 1
            continue
        m = re.match(r"^\*\*([^*]+?)\*\*\s*[：:]?\s*(.*)$", s)
        if m:
            lab, rest = m.group(1).strip(), m.group(2).strip()
            bk.labeled(lab + "：", rest)
        else:
            bk.para(s)
        i += 1


# ---------------- cover & toc ----------------
# ---------------- 2026-11-30 新增题型：论述 / 计算 / 综合 ----------------
def qhead(bk, num, q, tag=""):
    p = bk.d.add_paragraph()
    spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=7, after=2, line=1.45,
            keep=True, keep_lines=True)
    r = p.add_run(num + ". ")
    set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=ACC)
    r = p.add_run(q)
    set_font(r, ea=HEAD_EA, size=10.5, bold=True, color=NAVY)
    if tag:
        r = p.add_run("　" + tag)
        set_font(r, ea=NOTE_EA, size=9, color=ORANGE)
    bk.stats["par"] += 1
    return p


def part_discuss(bk, lines, title):
    """论述题：先列要点再展开，答案按「观点—论据—结论」组织。"""
    part_qa(bk, lines, title)


def part_calc(bk, lines, title):
    """计算题：已知 → 公式（紫）→ 代入 → 结果（绿）。"""
    bk.h1(title)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip()); i += 1; continue
        if s.startswith("# "):
            i += 1; continue
        if s.startswith("> "):
            bk.note(s[2:].strip()); i += 1; continue
        m = re.match(r"^\*\*(\d+)[\.、]\s*(.+?)\*\*\s*(（[^）]*）)?\s*$", s)
        if m:
            qhead(bk, m.group(1), m.group(2).strip(), (m.group(3) or "").strip())
            block, j = collect_answer(lines, i + 1)
            for ln in block:
                t = ln.strip()
                if not t:
                    continue
                if t.startswith("- ") or t.startswith("* "):
                    bk.bullet(t[2:].strip())
                else:
                    bk.para(t, left=1.05, first=0.0, line=1.45, after=2)
            i = j
            continue
        bk.para(s)
        i += 1


def part_synth(bk, lines, title, sub=""):
    """综合题：跨章材料或案例，先给通用答题模板，再给参考作答。"""
    part_case(bk, lines, title, sub)


def part_extra(bk, lines, title, sub=""):
    """判断题 / 画图题：题干加粗编号，答案行给 √× 与理由，其余按要点渲染。"""
    bk.h1(title)
    if sub:
        bk.note(sub)
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if not s:
            i += 1
            continue
        if s.startswith("## "):
            bk.h2(s[3:].strip())
            i += 1
            continue
        if s.startswith("# "):
            i += 1
            continue
        if s.startswith("> "):
            bk.note(s[2:].strip())
            i += 1
            continue
        m = re.match(r"^\*\*(\d+)[\.、]\s*(.+?)\*\*\s*$", s)
        if m:
            qhead(bk, m.group(1), m.group(2).strip())
            i += 1
            continue
        if s.startswith("【答案】"):
            body = s[len("【答案】"):].strip()
            p = bk.d.add_paragraph()
            spacing(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, left=1.0,
                    before=0, after=3, line=1.4, keep=True)
            r = p.add_run("【答案】")
            set_font(r, ea=HEAD_EA, size=9, bold=True, color=GREEN)
            mv = re.match(r"^(√|×)\s*(.*)$", body)
            if mv:
                r = p.add_run(mv.group(1))
                set_font(r, ea=HEAD_EA, size=10, bold=True, color=GREEN)
                rest = mv.group(2).strip()
                if rest:
                    r = p.add_run("　" + rest)
                    set_font(r, ea=NOTE_EA, size=9.5, color=INK)
            else:
                r = p.add_run(body)
                set_font(r, ea=NOTE_EA, size=9.5, color=INK)
            i += 1
            continue
        if s.startswith("- ") or s.startswith("* "):
            bk.bullet(s[2:].strip())
        else:
            bk.para(s)
        i += 1


def add_toc_field(p):
    r = p.add_run()
    f = OxmlElement("w:fldChar")
    f.set(qn("w:fldCharType"), "begin")
    f.set(qn("w:dirty"), "true")
    r._element.append(f)
    r = p.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = 'TOC \\o "1-2" \\h \\z \\u'
    r._element.append(it)
    r = p.add_run()
    f = OxmlElement("w:fldChar")
    f.set(qn("w:fldCharType"), "separate")
    r._element.append(f)
    r = p.add_run("（在此处右键 →“更新域”→ 选择“更新整个目录”，即可生成带页码的目录）")
    set_font(r, size=9, color=GREY)
    r = p.add_run()
    f = OxmlElement("w:fldChar")
    f.set(qn("w:fldCharType"), "end")
    r._element.append(f)


