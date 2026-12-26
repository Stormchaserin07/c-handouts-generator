# -*- coding: utf-8 -*-
"""Reusable python-docx helpers for C course handouts.

Designed for A4 Chinese lecture notes with:
- cover page, headers/footers with PAGE/NUMPAGES fields
- styled H1/H2/H3, body, bullets, numbered items
- code blocks, callout boxes, tables, images, note lines
- inline ``code`` and **bold** parsing (code may be nested in bold)

Only python-docx is required. Keep this file next to build_handout.py.
"""
from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------- palette ----------
NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
TEAL = RGBColor(0x0F, 0x7B, 0x6C)
ORANGE = RGBColor(0xC5, 0x5A, 0x11)
RED = RGBColor(0xB0, 0x00, 0x20)
GRAY = RGBColor(0x59, 0x59, 0x59)
MIDGRAY = RGBColor(0x7F, 0x7F, 0x7F)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x1A, 0x1A, 0x1A)

NAVY_HEX = "1F3864"
BODY_FONT = "宋体"
HEAD_FONT = "微软雅黑"
CODE_FONT = "Consolas"
INLINE_CODE_FONT = "Lucida Console"

# code-like text that should use a plain zero instead of a slashed zero
_NULL_TOKENS = ("'\\0'", '"\\0"')


def _safe_text(text):
    """Render an accidental NUL as the two characters \\0 (C source text)."""
    return str(text).replace("\x00", "\\0")


def set_run_font(run, name=BODY_FONT, size=None, bold=None, color=None, italic=None):
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), HEAD_FONT if name in (HEAD_FONT, CODE_FONT) else BODY_FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if italic is not None:
        run.font.italic = italic


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, bottom=90, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for tag, value in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = tcMar.find(qn("w:" + tag))
        if node is None:
            node = OxmlElement("w:" + tag)
            tcMar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_cell_borders(cell, color="D9D9D9", sz=4, left=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge in ("top", "left", "bottom", "right"):
        tag = "w:" + edge
        node = tcBorders.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            tcBorders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(left if (edge == "left" and left) else sz))
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def set_table_borders(table, color="B4C6E7", sz=4):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:" + edge
        node = borders.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            borders.append(node)
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(sz))
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), color)


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    cantSplit.set(qn("w:val"), "true")
    trPr.append(cantSplit)


def set_col_width(cell, width_cm):
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(int(Cm(width_cm).emu / 635)))
    tcW.set(qn("w:type"), "dxa")


def add_bottom_border(paragraph, color="B4C6E7", sz=6, space=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)


def add_top_border(paragraph, color="D9D9D9", sz=4, space=2):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(sz))
    top.set(qn("w:space"), str(space))
    top.set(qn("w:color"), color)
    pBdr.append(top)


def _add_field(paragraph, instr, placeholder="1", size=9, color=GRAY):
    # Separate runs are the most compatible layout for Word/WPS/LibreOffice.
    def styled_run():
        r = paragraph.add_run()
        set_run_font(r, HEAD_FONT, size, color=color)
        return r

    r = styled_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r._r.append(fld_begin)

    r = styled_run()
    fld_instr = OxmlElement("w:instrText")
    fld_instr.set(qn("xml:space"), "preserve")
    fld_instr.text = instr
    r._r.append(fld_instr)

    r = styled_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r._r.append(fld_sep)

    r = styled_run()
    r.text = placeholder

    r = styled_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r._r.append(fld_end)


class Handout:
    """A4 Chinese handout builder. Use one instance per document."""

    def __init__(self, path):
        self.path = Path(path)
        self.doc = Document()
        self._setup_page()
        self._setup_styles()
        self._setup_header_footer()
        self._set_update_fields()
        self.code_no = 0
        self.fig_no = 0

    def _set_update_fields(self):
        """Ask Word to refresh PAGE/NUMPAGES on open."""
        settings = self.doc.settings.element
        node = settings.find(qn("w:updateFields"))
        if node is None:
            node = OxmlElement("w:updateFields")
            settings.append(node)
        node.set(qn("w:val"), "true")

    def _setup_page(self):
        section = self.doc.sections[0]
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(1.9)
        section.left_margin = Cm(2.1)
        section.right_margin = Cm(2.0)
        section.header_distance = Cm(0.9)
        section.footer_distance = Cm(0.8)
        section.different_first_page_header_footer = True

    def _setup_styles(self):
        styles = self.doc.styles
        normal = styles["Normal"]
        normal.font.name = BODY_FONT
        normal.font.size = Pt(10.5)
        normal.font.color.rgb = BLACK
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
        normal.paragraph_format.line_spacing = 1.35
        normal.paragraph_format.space_after = Pt(4)
        normal.paragraph_format.space_before = Pt(0)

        for name, size, color, before, after in (
            ("Heading 1", 18, NAVY, 14, 8),
            ("Heading 2", 13.5, BLUE, 12, 5),
            ("Heading 3", 11.5, TEAL, 9, 3),
        ):
            st = styles[name]
            st.font.name = HEAD_FONT
            st.font.size = Pt(size)
            st.font.bold = True
            st.font.color.rgb = color
            st.element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_FONT)
            st.paragraph_format.space_before = Pt(before)
            st.paragraph_format.space_after = Pt(after)
            st.paragraph_format.keep_with_next = True
            st.paragraph_format.line_spacing = 1.1

    def _setup_header_footer(self):
        section = self.doc.sections[0]
        header = section.header
        header.is_linked_to_previous = False
        p = header.paragraphs[0]
        p.text = ""
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(16.7), WD_TAB_ALIGNMENT.RIGHT)
        r = p.add_run("C 语言课程讲义")
        set_run_font(r, HEAD_FONT, 9, bold=True, color=NAVY)
        r = p.add_run("\tC 程序设计及实验基础")
        set_run_font(r, HEAD_FONT, 9, color=GRAY)
        add_bottom_border(p, "B4C6E7", 4, 2)

        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        p.text = ""
        p.paragraph_format.tab_stops.clear_all()
        p.paragraph_format.tab_stops.add_tab_stop(Cm(8.4), WD_TAB_ALIGNMENT.CENTER)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(16.7), WD_TAB_ALIGNMENT.RIGHT)
        r = p.add_run("课前预习 · 课中对照 · 课后自测")
        set_run_font(r, HEAD_FONT, 8, color=MIDGRAY)
        r = p.add_run("\t第 ")
        set_run_font(r, HEAD_FONT, 9, color=GRAY)
        _add_field(p, "PAGE")
        r = p.add_run(" 页 / 共 ")
        set_run_font(r, HEAD_FONT, 9, color=GRAY)
        _add_field(p, "NUMPAGES")
        r = p.add_run(" 页")
        set_run_font(r, HEAD_FONT, 9, color=GRAY)
        r = p.add_run("\tC")
        set_run_font(r, HEAD_FONT, 8, color=MIDGRAY)
        add_top_border(p, "D9D9D9", 4, 2)

    # ---------- rich text ----------
    def _rich(self, paragraph, text, size=None, color=None, bold=False, italic=False):
        parts = re.split(r"(\*\*.*?\*\*|`[^`]*`)", text)
        for part in parts:
            if not part:
                continue
            if part.startswith("**") and part.endswith("**") and len(part) >= 4:
                inner = part[2:-2]
                for sub in re.split(r"(`[^`]*`)", inner):
                    if not sub:
                        continue
                    if sub.startswith("`") and sub.endswith("`") and len(sub) >= 2:
                        self._run_code(paragraph, sub[1:-1], size, bold=True)
                    else:
                        r = paragraph.add_run(_safe_text(sub))
                        set_run_font(r, BODY_FONT, size, bold=True, color=color or BLACK, italic=italic)
            elif part.startswith("`") and part.endswith("`") and len(part) >= 2:
                self._run_code(paragraph, part[1:-1], size, bold=bold)
            else:
                r = paragraph.add_run(_safe_text(part))
                set_run_font(r, BODY_FONT, size, bold=bold, color=color or BLACK, italic=italic)

    def _run_code(self, paragraph, text, size, bold=False):
        text = _safe_text(text)
        font = BODY_FONT if text in _NULL_TOKENS else INLINE_CODE_FONT
        r = paragraph.add_run(text)
        set_run_font(r, font, (size - 0.5) if size else 9.5, bold=bold, color=RED)

    # ---------- text ----------
    def H1(self, text, page_break=False):
        if page_break:
            self.doc.add_page_break()
        p = self.doc.add_heading(text, level=1)
        set_run_font(p.runs[0], HEAD_FONT, 18, bold=True, color=NAVY)
        add_bottom_border(p, "1F3864", 10, 4)
        return p

    def H2(self, text):
        p = self.doc.add_heading(text, level=2)
        set_run_font(p.runs[0], HEAD_FONT, 13.5, bold=True, color=BLUE)
        add_bottom_border(p, "D9E2F3", 6, 3)
        return p

    def H3(self, text):
        p = self.doc.add_heading(text, level=3)
        set_run_font(p.runs[0], HEAD_FONT, 11.5, bold=True, color=TEAL)
        return p

    def P(self, text, indent=True, size=10.5, color=BLACK, before=0, after=5, align=None, italic=False):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0.74) if indent else Cm(0)
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = 1.35
        p.alignment = {
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self._rich(p, text, size=size, color=color, italic=italic)
        return p

    def B(self, items, size=10.5):
        if isinstance(items, str):
            items = [items]
        for item in items:
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.78)
            pf.first_line_indent = Cm(-0.42)
            pf.space_before = Pt(0)
            pf.space_after = Pt(2.5)
            pf.line_spacing = 1.3
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            r = p.add_run("•  ")
            set_run_font(r, BODY_FONT, size, bold=True, color=BLUE)
            self._rich(p, item, size=size)

    def N(self, items, start=1, size=10.5):
        for k, item in enumerate(items, start):
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Cm(0.86)
            pf.first_line_indent = Cm(-0.5)
            pf.space_before = Pt(0)
            pf.space_after = Pt(2.5)
            pf.line_spacing = 1.3
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            r = p.add_run(f"{k}. ")
            set_run_font(r, HEAD_FONT, size, bold=True, color=NAVY)
            self._rich(p, item, size=size)

    def Q(self, qid, text, size=10.2):
        """Exercise item: bold ID + text, no first-line indent."""
        self.P(f"**{qid}.** {text}", indent=False, size=size, after=3)

    def CAPTION(self, text):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(1)
        pf.space_after = Pt(6)
        pf.line_spacing = 1.0
        r = p.add_run(text)
        set_run_font(r, HEAD_FONT, 8.5, color=MIDGRAY, italic=True)

    # ---------- code ----------
    def CODE(self, code, title=None):
        self.code_no += 1
        if title is None:
            title = f"代码 {self.code_no}"
        if title:
            cap = self.doc.add_paragraph()
            cap.paragraph_format.space_before = Pt(3)
            cap.paragraph_format.space_after = Pt(2)
            cap.paragraph_format.keep_with_next = True
            r = cap.add_run(title)
            set_run_font(r, HEAD_FONT, 8.8, bold=True, color=TEAL)

        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        cell = table.cell(0, 0)
        set_col_width(cell, 16.6)
        set_cell_shading(cell, "F7F9FC")
        set_cell_borders(cell, "D9E2F3", 4)
        set_cell_margins(cell, 100, 100, 150, 150)
        p0 = cell.paragraphs[0]
        p0._element.getparent().remove(p0._element)
        for line in code.rstrip("\n").split("\n"):
            p = cell.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.left_indent = Cm(0)
            pf.first_line_indent = Cm(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(_safe_text(line if line else " "))
            set_run_font(r, CODE_FONT, 8.6, color=BLACK)
        self._small_spacer()

    # ---------- callout ----------
    def BOX(self, title, body, kind="tip"):
        palette = {
            "tip": ("EAF1FB", "2E75B6", BLUE, "提示"),
            "warn": ("FDECEA", "C00000", RED, "易错"),
            "key": ("E2F0D9", "548235", RGBColor(0x37, 0x5A, 0x22), "重点"),
            "class": ("FFF2CC", "BF9000", ORANGE, "课堂"),
            "note": ("F2F2F2", "7F7F7F", GRAY, "说明"),
            "blind": ("EDE7F6", "5B2C6F", RGBColor(0x5B, 0x2C, 0x6F), "盲点"),
        }
        fill, border, fg, label = palette.get(kind, palette["tip"])
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        cell = table.cell(0, 0)
        set_col_width(cell, 16.6)
        set_cell_shading(cell, fill)
        set_cell_borders(cell, border, 4, left=24)
        set_cell_margins(cell, 100, 100, 170, 160)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(f"【{label}】")
        set_run_font(r, HEAD_FONT, 9.5, bold=True, color=fg)
        self._rich(p, title, size=10, color=fg, bold=True)
        if isinstance(body, str):
            body = [body]
        for line in body:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.left_indent = Cm(0.15)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            self._rich(p, line, size=9.8)
        self._small_spacer()

    # ---------- table ----------
    def TABLE(self, headers, rows, widths=None, font_size=9.0,
              header_fill=NAVY_HEX, first_col_bold=False, align_center=None, zebra=True):
        ncols = len(headers)
        table = self.doc.add_table(rows=1, cols=ncols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        table.style = "Table Grid"
        set_table_borders(table, "B4C6E7", 4)
        if widths is None:
            widths = [16.6 / ncols] * ncols
        hdr = table.rows[0]
        set_repeat_table_header(hdr)
        prevent_row_split(hdr)
        for j, h in enumerate(headers):
            cell = hdr.cells[j]
            set_col_width(cell, widths[j])
            set_cell_shading(cell, header_fill)
            set_cell_margins(cell, 70, 70, 90, 90)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            r = p.add_run(h)
            set_run_font(r, HEAD_FONT, font_size, bold=True, color=WHITE)
        for i, row in enumerate(rows):
            tr = table.add_row()
            prevent_row_split(tr)
            for j, val in enumerate(row):
                cell = tr.cells[j]
                set_col_width(cell, widths[j])
                set_cell_margins(cell, 60, 60, 90, 90)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if zebra and i % 2 == 1:
                    set_cell_shading(cell, "F2F6FA")
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.15
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (align_center and j in align_center) else WD_ALIGN_PARAGRAPH.LEFT
                self._rich(p, str(val), size=font_size, bold=(first_col_bold and j == 0))
        self._small_spacer()
        return table

    # ---------- image ----------
    def IMG(self, path, width_cm=16.2, caption=None):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(str(path), width=Cm(width_cm))
        if caption:
            self.CAPTION(caption)

    # ---------- note lines ----------
    def NOTE_LINES(self, title="课堂随手记", prompts=None, lines=3):
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        cell = table.cell(0, 0)
        set_col_width(cell, 16.6)
        set_cell_shading(cell, "FBFCFE")
        set_cell_borders(cell, "D9E2F3", 4)
        set_cell_margins(cell, 100, 100, 160, 160)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run("✎ " + title)
        set_run_font(r, HEAD_FONT, 9.5, bold=True, color=GRAY)
        if prompts:
            r = p.add_run("   " + prompts)
            set_run_font(r, BODY_FONT, 8.5, color=MIDGRAY)
        for _ in range(lines):
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.0
            add_bottom_border(p, "D9D9D9", 4, 2)
            r = p.add_run(" ")
            set_run_font(r, BODY_FONT, 10)
        self._small_spacer()

    def _small_spacer(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run("")
        set_run_font(r, BODY_FONT, 2)

    def SAVE(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(self.path)
        return self.path
