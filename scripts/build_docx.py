#!/usr/bin/env python3
"""Build a styled exam-review DOCX from a small Markdown dialect.

Usage:
    python build_docx.py guide.md -o guide.docx

Requires python-docx. See references/formatting.md for the Markdown dialect.
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Iterable, Sequence

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

INK = "24323A"
MUTED = "61727E"
TEAL = "0F4C5C"
TEAL_2 = "0B6E75"
ORANGE = "C45A16"
PALE_TEAL = "E8F3F1"
PALE_ORANGE = "FFF2E4"
PALE_BLUE = "EAF2F8"
PALE_GREY = "F1F5F8"
BORDER = "D5DEE5"
TOTAL_WIDTH_CM = 17.2

# ---------------------------------------------------------------------------
# Low-level docx helpers
# ---------------------------------------------------------------------------


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color)


def set_east_asian_font(run, east_asia: str, latin: str = "Arial") -> None:
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), east_asia)


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")


def set_cell_width(cell, width_cm: float) -> None:
    cell.width = Cm(width_cm)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(Cm(width_cm).emu / 635)))
    tc_w.set(qn("w:type"), "dxa")


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for margin, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{margin}"))
        if node is None:
            node = OxmlElement(f"w:{margin}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_width(table, width_cm: float) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(int(Cm(width_cm).emu / 635)))
    tbl_w.set(qn("w:type"), "dxa")
    layout = tbl_pr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tbl_pr.append(layout)
    layout.set(qn("w:type"), "fixed")


def set_table_borders(table, color: str = BORDER) -> None:
    tbl_pr = table._tbl.tblPr
    old = tbl_pr.find(qn("w:tblBorders"))
    if old is not None:
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        if edge in ("left", "right", "insideV"):
            el.set(qn("w:val"), "nil")
        else:
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), color)
        el.set(qn("w:space"), "0")
        borders.append(el)
    tbl_pr.append(borders)


def set_cell_left_border(cell, color: str, size: int = 24) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size))
    left.set(qn("w:color"), color)
    left.set(qn("w:space"), "0")
    borders.append(left)


def set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


def add_paragraph_border(paragraph, color: str = TEAL, size: int = 8, space: int = 4) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)


def shade_paragraph(paragraph, fill: str) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    shd = p_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        p_pr.append(shd)
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")


TOKEN_RE = re.compile(r"(\*\*[^\n]+?\*\*|==[^\n]+?==|`[^`\n]+?`)")


def add_rich_runs(paragraph, text: str, *, font="宋体", size=10.5, color=INK, bold=False) -> None:
    for token in TOKEN_RE.split(text):
        if not token:
            continue
        emphasis = False
        token_color = color
        if token.startswith("**") and token.endswith("**"):
            token = token[2:-2]
            emphasis = True
            token_color = TEAL
        elif token.startswith("==") and token.endswith("=="):
            token = token[2:-2]
            emphasis = True
            token_color = ORANGE
        elif token.startswith("`") and token.endswith("`"):
            token = token[1:-1]
        run = paragraph.add_run(token)
        run.bold = bool(bold or emphasis)
        run.font.size = Pt(size)
        run.font.color.rgb = _rgb(token_color)
        set_east_asian_font(run, font, "Arial")


def add_page_number(paragraph) -> None:
    run = paragraph.add_run("— ")
    set_east_asian_font(run, "微软雅黑", "Arial")
    run.font.size = Pt(8.5)
    run.font.color.rgb = _rgb(MUTED)
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run2 = paragraph.add_run()
    run2._r.append(fld_char1)
    run2._r.append(instr_text)
    run2._r.append(fld_char2)
    run2.font.size = Pt(8.5)
    run2.font.color.rgb = _rgb(MUTED)
    run3 = paragraph.add_run(" —")
    set_east_asian_font(run3, "微软雅黑", "Arial")
    run3.font.size = Pt(8.5)
    run3.font.color.rgb = _rgb(MUTED)


def add_toc_field(paragraph) -> None:
    fld_char = OxmlElement("w:fldChar")
    fld_char.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = ' TOC \\o "1-1" \\h \\z \\u '
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "在 Word 中右键“更新域”即可刷新目录。"
    fld_char3 = OxmlElement("w:fldChar")
    fld_char3.set(qn("w:fldCharType"), "end")
    run = paragraph.add_run()
    run._r.append(fld_char)
    run._r.append(instr_text)
    run._r.append(fld_char2)
    run._r.append(text)
    run._r.append(fld_char3)


def _cjk_ish(ch: str) -> bool:
    """True for CJK ideographs and CJK punctuation (no space needed beside them)."""
    return bool(ch) and ord(ch) >= 0x2E80


def join_wrapped_lines(parts: Sequence[str]) -> str:
    """Join soft-wrapped Markdown lines: no space beside CJK, one space otherwise."""
    if not parts:
        return ""
    out = parts[0]
    for part in parts[1:]:
        if out and part and not _cjk_ish(out[-1]) and not _cjk_ish(part[0]):
            out += " "
        out += part
    return out


# ---------------------------------------------------------------------------
# Building blocks
# ---------------------------------------------------------------------------


class Guide:
    width_cm = TOTAL_WIDTH_CM

    def __init__(self, doc):
        self.doc = doc

    def p(self, text: str = "", *, container=None, size=10.5, color=INK,
          bold=False, before=0, after=3, align=None, line=1.3, indent=0.0,
          keep_with_next=False, italic=False):
        target = container if container is not None else self.doc
        paragraph = target.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(before)
        paragraph.paragraph_format.space_after = Pt(after)
        paragraph.paragraph_format.line_spacing = line
        if indent:
            paragraph.paragraph_format.left_indent = Cm(indent)
        if align is not None:
            paragraph.alignment = align
        if keep_with_next:
            paragraph.paragraph_format.keep_with_next = True
        if text:
            add_rich_runs(paragraph, text, size=size, color=color, bold=bold)
            if italic:
                for run in paragraph.runs:
                    run.italic = True
        return paragraph

    def spacer(self, pts=4):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1
        run = p.add_run("")
        run.font.size = Pt(max(1, pts))
        return p

    def bullets(self, items: Sequence[str], *, container=None, size=10.3,
                level=0, after=2, color=INK):
        target = container if container is not None else self.doc
        style = "List Bullet" if level == 0 else "List Bullet 2"
        for item in items:
            paragraph = target.add_paragraph(style=style)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(after)
            paragraph.paragraph_format.line_spacing = 1.25
            paragraph.paragraph_format.left_indent = Cm(0.55 + 0.45 * level)
            paragraph.paragraph_format.first_line_indent = Cm(-0.32)
            add_rich_runs(paragraph, item, size=size, color=color)

    def numbered(self, items: Sequence[str], *, container=None, size=10.3,
                 after=2, prefix="", start=1):
        target = container if container is not None else self.doc
        for n, item in enumerate(items, start=start):
            paragraph = target.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(after)
            paragraph.paragraph_format.line_spacing = 1.25
            paragraph.paragraph_format.left_indent = Cm(0.64)
            paragraph.paragraph_format.first_line_indent = Cm(-0.48)
            add_rich_runs(paragraph, f"{prefix}{n}. {item}", size=size)

    def h1(self, title: str, *, kicker: str | None = None, page_break: bool = True):
        if kicker:
            p = self.doc.add_paragraph()
            p.paragraph_format.page_break_before = page_break
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(7)
            p.paragraph_format.keep_with_next = True
            add_rich_runs(p, kicker, font="微软雅黑", size=8.5, color=ORANGE, bold=True)
        h = self.doc.add_paragraph(style="Heading 1")
        if page_break and not kicker:
            h.paragraph_format.page_break_before = True
        h.paragraph_format.space_before = Pt(0)
        h.paragraph_format.space_after = Pt(10)
        h.paragraph_format.line_spacing = 1.05
        h.paragraph_format.keep_with_next = True
        h.paragraph_format.left_indent = Cm(0.18)
        h.paragraph_format.right_indent = Cm(0.18)
        shade_paragraph(h, TEAL)
        add_rich_runs(h, title, font="微软雅黑", size=19, color="FFFFFF", bold=True)
        return h

    def h2(self, title: str):
        h = self.doc.add_paragraph(style="Heading 2")
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(5)
        h.paragraph_format.keep_with_next = True
        h.paragraph_format.line_spacing = 1.08
        add_rich_runs(h, title, font="微软雅黑", size=13, color=TEAL, bold=True)
        add_paragraph_border(h, "AAC8CC", 5, 3)
        return h

    def h3(self, title: str):
        h = self.doc.add_paragraph(style="Heading 3")
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(3)
        h.paragraph_format.keep_with_next = True
        add_rich_runs(h, title, font="微软雅黑", size=11, color=ORANGE, bold=True)
        return h

    def table(self, headers: Sequence[str], rows: Sequence[Sequence[str]], widths: Sequence[float],
              *, header_fill: str = TEAL, size: float = 9.1, first_col_bold: bool = True,
              zebra: bool = True, header_size: float | None = None,
              keep_together: bool | None = None):
        assert abs(sum(widths) - self.width_cm) < 0.2, (sum(widths), widths)
        if keep_together is None:
            keep_together = len(rows) <= 4 and sum(len(c) for r in rows for c in r) < 850
        n_cols = len(headers)
        table = self.doc.add_table(rows=1, cols=n_cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_width(table, self.width_cm)
        set_table_borders(table)
        hdr = table.rows[0]
        set_repeat_header(hdr)
        set_row_cant_split(hdr)
        for i, text in enumerate(headers):
            cell = hdr.cells[i]
            set_cell_width(cell, widths[i])
            set_cell_shading(cell, header_fill)
            set_cell_margins(cell, 90, 110, 90, 110)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.1
            if keep_together:
                paragraph.paragraph_format.keep_with_next = True
            add_rich_runs(paragraph, text, font="微软雅黑", size=header_size or size,
                          color="FFFFFF", bold=True)
        for idx, row_data in enumerate(rows):
            row = table.add_row()
            set_row_cant_split(row)
            for j in range(n_cols):
                text = row_data[j] if j < len(row_data) else ""
                cell = row.cells[j]
                set_cell_width(cell, widths[j])
                set_cell_margins(cell, 75, 110, 75, 110)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                if zebra and idx % 2 == 1:
                    set_cell_shading(cell, "F6FAFA")
                lines = text.split("\n")
                for k, line in enumerate(lines):
                    paragraph = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
                    paragraph.paragraph_format.space_after = Pt(0 if k == len(lines) - 1 else 2)
                    paragraph.paragraph_format.line_spacing = 1.2
                    add_rich_runs(
                        paragraph,
                        line,
                        size=size,
                        bold=(first_col_bold and j == 0),
                        color=(TEAL if first_col_bold and j == 0 else INK),
                    )
                    if keep_together and idx < len(rows) - 1:
                        paragraph.paragraph_format.keep_with_next = True
        self.spacer(4)
        return table

    def box(self, title: str, body: Sequence[str] | str, *, kind: str = "teal",
            bullets: bool = False, size: float = 9.8, after_space: bool = True,
            note: str | None = None):
        styles = {
            "teal": (PALE_TEAL, TEAL_2),
            "orange": (PALE_ORANGE, ORANGE),
            "blue": (PALE_BLUE, "245B8A"),
            "grey": (PALE_GREY, MUTED),
        }
        fill, accent = styles[kind]
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_width(table, self.width_cm)
        tbl_pr = table._tbl.tblPr
        old = tbl_pr.find(qn("w:tblBorders"))
        if old is not None:
            tbl_pr.remove(old)
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "nil")
            borders.append(el)
        tbl_pr.append(borders)
        row = table.rows[0]
        set_row_cant_split(row)
        cell = row.cells[0]
        set_cell_width(cell, self.width_cm)
        set_cell_shading(cell, fill)
        set_cell_left_border(cell, accent, 26)
        set_cell_margins(cell, 120, 200, 120, 180)
        head = cell.paragraphs[0]
        head.paragraph_format.space_after = Pt(2)
        head.paragraph_format.keep_with_next = True
        add_rich_runs(head, title, font="微软雅黑", size=9.5, color=accent, bold=True)
        if isinstance(body, str):
            body = [body]
        if bullets:
            self.bullets(list(body), container=cell, size=size, after=1)
        else:
            for line in body:
                paragraph = cell.add_paragraph()
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(2)
                paragraph.paragraph_format.line_spacing = 1.24
                add_rich_runs(paragraph, line, size=size)
        if note:
            paragraph = cell.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(3)
            paragraph.paragraph_format.space_after = Pt(0)
            add_rich_runs(paragraph, note, font="微软雅黑", size=8.1, color=MUTED)
        if after_space:
            self.spacer(4)
        return table

    def code_block(self, code: str):
        """Render a fenced code block verbatim in a light, monospaced box."""
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_width(table, self.width_cm)
        tbl_pr = table._tbl.tblPr
        old = tbl_pr.find(qn("w:tblBorders"))
        if old is not None:
            tbl_pr.remove(old)
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "nil")
            borders.append(el)
        tbl_pr.append(borders)
        row = table.rows[0]
        set_row_cant_split(row)
        cell = row.cells[0]
        set_cell_width(cell, self.width_cm)
        set_cell_shading(cell, PALE_GREY)
        set_cell_left_border(cell, MUTED, 26)
        set_cell_margins(cell, 110, 180, 110, 160)
        first = True
        for line in code.split("\n"):
            paragraph = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.05
            run = paragraph.add_run(line)
            run.font.size = Pt(8.8)
            run.font.color.rgb = _rgb(INK)
            set_east_asian_font(run, "等线", "Consolas")
        self.spacer(4)
        return table

    def quote(self, text: str):
        p = self.doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.4)
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        add_rich_runs(p, text, size=9.9, color=MUTED)
        return p


# ---------------------------------------------------------------------------
# Document setup, cover, TOC
# ---------------------------------------------------------------------------


def configure_document(doc, header: str = "", header_note: str = "") -> None:
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.top_margin = Cm(1.85)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(1.9)
    section.right_margin = Cm(1.9)
    section.header_distance = Cm(0.8)
    section.footer_distance = Cm(0.8)
    section.different_first_page_header_footer = True

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.paragraph_format.space_after = Pt(3)
    normal.paragraph_format.line_spacing = 1.3

    for name in ("Heading 1", "Heading 2", "Heading 3"):
        st = styles[name]
        st.font.name = "微软雅黑"
        st.font.color.rgb = RGBColor.from_string(TEAL)
        st.font.bold = True
        rpr = st.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:eastAsia"), "微软雅黑")
        rfonts.set(qn("w:ascii"), "Arial")
        rfonts.set(qn("w:hAnsi"), "Arial")

    for name in ("List Bullet", "List Bullet 2"):
        st = styles[name]
        st.font.name = "Arial"
        st.font.size = Pt(10.3)
        st.font.color.rgb = RGBColor.from_string(INK)
        st.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")

    header_para = section.header.paragraphs[0]
    header_para.text = ""
    header_para.paragraph_format.space_after = Pt(0)
    header_para.paragraph_format.tab_stops.clear_all()
    header_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if header:
        r = header_para.add_run(header)
        set_east_asian_font(r, "微软雅黑")
        r.font.size = Pt(8)
        r.font.color.rgb = _rgb(MUTED)
    if header_note:
        r2 = header_para.add_run("\t" + header_note)
        set_east_asian_font(r2, "微软雅黑")
        r2.font.size = Pt(8)
        r2.font.color.rgb = _rgb(ORANGE)
        header_para.paragraph_format.tab_stops.add_tab_stop(Cm(17.2), WD_TAB_ALIGNMENT.RIGHT)
    add_paragraph_border(header_para, "C7D5D9", 4, 3)

    footer_para = section.footer.paragraphs[0]
    footer_para.text = ""
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(footer_para)


def add_cover(doc, meta: dict) -> None:
    title = meta.get("title", "").strip()
    subtitle = meta.get("subtitle", "").strip()
    lines = [x.strip() for x in meta.get("cover_lines", "").split("|") if x.strip()]
    for _ in range(6):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.add_run("").font.size = Pt(14)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    set_east_asian_font(r, "微软雅黑")
    r.font.size = Pt(28)
    r.font.bold = True
    r.font.color.rgb = _rgb(TEAL)
    p.paragraph_format.space_after = Pt(10)
    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(subtitle)
        set_east_asian_font(r2, "微软雅黑")
        r2.font.size = Pt(14)
        r2.font.color.rgb = _rgb(ORANGE)
        p2.paragraph_format.space_after = Pt(18)
    # decorative rule
    rule = doc.add_paragraph()
    rule.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rule.paragraph_format.left_indent = Cm(4.5)
    rule.paragraph_format.right_indent = Cm(4.5)
    add_paragraph_border(rule, "C45A16", 12, 1)
    for _ in range(6):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
    for line in lines:
        pl = doc.add_paragraph()
        pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = pl.add_run(line)
        set_east_asian_font(rr, "微软雅黑")
        rr.font.size = Pt(10.5)
        rr.font.color.rgb = _rgb(MUTED)
        pl.paragraph_format.space_after = Pt(5)


def add_toc(doc, header: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.paragraph_format.space_after = Pt(10)
    shade_paragraph(p, TEAL)
    p.paragraph_format.left_indent = Cm(0.18)
    p.paragraph_format.right_indent = Cm(0.18)
    add_rich_runs(p, "目录", font="微软雅黑", size=19, color="FFFFFF", bold=True)
    tp = doc.add_paragraph()
    add_toc_field(tp)


# ---------------------------------------------------------------------------
# Markdown dialect parser
# ---------------------------------------------------------------------------

BULLET_RE = re.compile(r"^(\s*)[-*]\s+(.*)$")
NUMBERED_RE = re.compile(r"^(\s*)(\d+)[.)]\s+(.*)$")
HEADING_RE = re.compile(r"^(#{1,3})\s+(.*)$")
CALLOUT_RE = re.compile(r"^:::\s*(note|warn|info|muted)\s*(.*)$")
COMMENT_RE = re.compile(r"^<!--\s*(.*?)\s*-->$")
HR_RE = re.compile(r"^(?:---|\*\*\*|___)\s*$")
CALLOUT_DEFAULT_TITLES = {"note": "重点", "warn": "注意", "info": "说明", "muted": "备注"}
CALLOUT_STYLE = {"note": "teal", "warn": "orange", "info": "blue", "muted": "grey"}


def parse_front_matter(text: str) -> tuple[dict, str]:
    text = text.lstrip("\ufeff")
    lines = text.splitlines()
    if lines and lines[0].strip() == "---":
        end = None
        for i in range(1, len(lines)):
            if lines[i].strip() == "---":
                end = i
                break
        if end is not None:
            meta: dict[str, str] = {}
            for line in lines[1:end]:
                if ":" in line:
                    key, value = line.split(":", 1)
                    meta[key.strip().lower()] = value.strip().strip('"').strip("'")
            return meta, "\n".join(lines[end + 1:])
    return {}, text


def split_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    cells = re.split(r"(?<!\\)\|", s)
    return [c.replace("\\|", "|").strip() for c in cells]


def is_separator(line: str) -> bool:
    cells = split_row(line)
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", c.strip()) for c in cells)


def normalize_widths(widths: list[float]) -> list[float]:
    total = sum(widths)
    if total <= 0:
        return widths
    return [w * TOTAL_WIDTH_CM / total for w in widths]


def build(md_text: str, out_path: Path) -> tuple[dict, dict]:
    meta, body = parse_front_matter(md_text)
    doc = Document()
    props = doc.core_properties
    props.title = meta.get("title", out_path.stem)
    props.subject = meta.get("subtitle", "")
    props.author = meta.get("author", "期末复习资料整理")
    configure_document(
        doc,
        header=meta.get("header", meta.get("title", "")),
        header_note=meta.get("header_note", ""),
    )
    g = Guide(doc)
    if meta.get("title"):
        add_cover(doc, meta)
    if meta.get("toc", "true").lower() not in ("false", "0", "no"):
        add_toc(doc, meta.get("header", ""))

    lines = body.splitlines()
    i = 0
    pending_kicker: str | None = None
    pending_widths: list[float] | None = None

    def collect_paragraph(start: int) -> tuple[str, int]:
        parts = []
        j = start
        while j < len(lines):
            cur = lines[j]
            st = cur.strip()
            if not st:
                break
            is_table_header = ("|" in st and j + 1 < len(lines) and is_separator(lines[j + 1]))
            if (HEADING_RE.match(st) or CALLOUT_RE.match(st) or st == ":::"
                    or st.startswith("```")
                    or COMMENT_RE.match(st) or HR_RE.match(st)
                    or BULLET_RE.match(cur) or NUMBERED_RE.match(cur)
                    or st.startswith(">") or is_table_header
                    or (st.startswith("|") and "|" in st[1:])):
                break
            parts.append(st)
            j += 1
        return join_wrapped_lines(parts), j

    while i < len(lines):
        line = lines[i]
        s = line.strip()

        if not s:
            i += 1
            continue

        m = COMMENT_RE.match(s)
        if m:
            content = m.group(1)
            low = content.lower()
            if low.startswith("kicker:"):
                pending_kicker = content.split(":", 1)[1].strip()
            elif low.startswith("widths:"):
                raw = content.split(":", 1)[1]
                try:
                    pending_widths = normalize_widths([float(x) for x in raw.replace("，", ",").split(",")])
                except ValueError:
                    pending_widths = None
            i += 1
            continue

        if s.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < len(lines):
                i += 1  # closing fence
            g.code_block("\n".join(code_lines))
            continue

        if CALLOUT_RE.match(s):
            cm = CALLOUT_RE.match(s)
            kind = cm.group(1)
            title = cm.group(2).strip() or CALLOUT_DEFAULT_TITLES[kind]
            i += 1
            raw_body = []
            while i < len(lines) and lines[i].strip() != ":::":
                raw_body.append(lines[i])
                i += 1
            if i < len(lines):
                i += 1  # closing :::
            items: list[tuple[str, str]] = []
            cur: list[str] = []
            for bl in raw_body:
                bm = BULLET_RE.match(bl)
                if bm and not bl.startswith((" ", "\t")):
                    if cur:
                        items.append(("p", join_wrapped_lines(cur)))
                        cur = []
                    items.append(("b", bm.group(2).strip()))
                elif not bl.strip():
                    if cur:
                        items.append(("p", join_wrapped_lines(cur)))
                        cur = []
                else:
                    cur.append(bl.strip())
            if cur:
                items.append(("p", join_wrapped_lines(cur)))
            if not items:
                continue
            style_kind = CALLOUT_STYLE.get(kind, "teal")
            if all(k == "b" for k, _ in items):
                g.box(title, [v for _, v in items], kind=style_kind, bullets=True)
            else:
                paras = [("• " + v if k == "b" else v) for k, v in items]
                g.box(title, paras, kind=style_kind, bullets=False)
            continue

        hm = HEADING_RE.match(s)
        if hm:
            level = len(hm.group(1))
            title = hm.group(2).strip()
            if level == 1:
                g.h1(title, kicker=pending_kicker)
                pending_kicker = None
                pending_widths = None
            elif level == 2:
                g.h2(title)
            else:
                g.h3(title)
            i += 1
            continue

        if HR_RE.match(s):
            i += 1
            continue

        # table: header row followed by a separator row
        if "|" in s and i + 1 < len(lines) and is_separator(lines[i + 1]):
            headers = split_row(s)
            j = i + 2
            rows = []
            while j < len(lines) and lines[j].strip() and "|" in lines[j]:
                row = split_row(lines[j])
                if len(row) < len(headers):
                    row += [""] * (len(headers) - len(row))
                rows.append(row[:len(headers)])
                j += 1
            n = len(headers)
            widths = pending_widths if pending_widths and len(pending_widths) == n else normalize_widths([1.0] * n)
            pending_widths = None
            g.table(headers, rows, widths)
            i = j
            continue

        bm = BULLET_RE.match(line)
        if bm:
            indent = len(bm.group(1).expandtabs(4))
            level = 1 if indent >= 2 else 0
            g.bullets([bm.group(2).strip()], level=level)
            i += 1
            continue

        nm = NUMBERED_RE.match(line)
        if nm:
            start = int(nm.group(2))
            items = [nm.group(3).strip()]
            j = i + 1
            while j < len(lines):
                m2 = NUMBERED_RE.match(lines[j])
                if not m2:
                    break
                items.append(m2.group(3).strip())
                j += 1
            g.numbered(items, start=start)
            i = j
            continue

        if s.startswith(">"):
            quote_parts = []
            j = i
            while j < len(lines) and lines[j].strip().startswith(">"):
                quote_parts.append(lines[j].strip().lstrip(">").strip())
                j += 1
            g.quote(join_wrapped_lines(quote_parts))
            i = j
            continue

        para, j = collect_paragraph(i)
        # guard against a block starter that was not handled above (unknown ":::" etc.)
        if j == i:
            j = i + 1
            para = s
        g.p(para)
        i = j

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    stats = {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "headings_h1": sum(1 for p in doc.paragraphs if p.style.name == "Heading 1"),
    }
    return meta, stats


def main() -> int:
    ap = argparse.ArgumentParser(description="Markdown → styled exam-review DOCX")
    ap.add_argument("input", help="Markdown source file")
    ap.add_argument("-o", "--output", required=True, help="Output .docx path")
    args = ap.parse_args()
    src = Path(args.input).expanduser().resolve()
    out = Path(args.output).expanduser().resolve()
    meta, stats = build(src.read_text(encoding="utf-8"), out)
    print(f"DOCX: {out}")
    print("stats: " + ", ".join(f"{k}={v}" for k, v in stats.items()))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
