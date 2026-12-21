from __future__ import annotations

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "后工具人假说_v0.2_修订稿.docx"

NAVY = RGBColor(0x1F, 0x38, 0x64)
MUTED = RGBColor(0x5A, 0x63, 0x70)
GREY = RGBColor(0x77, 0x7F, 0x8A)
BODY_FONT_CN = "宋体"
HEAD_FONT_CN = "黑体"
EN_FONT = "Times New Roman"

CURRENT_LANG = "zh"
_BM_ID = 1000
_USED_BMS: set[str] = set()
CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6,
          "七": 7, "八": 8, "九": 9, "十": 10, "十一": 11, "十二": 12}

XREF_TOKEN = re.compile(r"\{\{ref:([^|}]+)\|([^}]+)\}\}")


def set_rfonts(rpr, latin: str, east_asian: str) -> None:
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), east_asian)
    rfonts.set(qn("w:cs"), latin)


def style_font(style, *, latin=EN_FONT, east_asian=BODY_FONT_CN, size=None,
               bold=None, italic=None, color=None) -> None:
    style.font.name = latin
    if size is not None:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color is not None:
        style.font.color.rgb = color
    rpr = style.element.get_or_add_rPr()
    set_rfonts(rpr, latin, east_asian)


def add_paragraph_style(doc, name, *, size=10.5, bold=False, italic=False,
                        color=None, latin=EN_FONT, east_asian=BODY_FONT_CN,
                        before=0, after=0, line=1.25, first_line=None,
                        left=None, right=None, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                        keep_with_next=False, hanging=None, left_indent=None):
    styles = doc.styles
    st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = styles["Normal"]
    st.quick_style = True
    style_font(st, latin=latin, east_asian=east_asian, size=size,
               bold=bold, italic=italic, color=color)
    pf = st.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.alignment = alignment
    pf.keep_with_next = keep_with_next
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)
    if left is not None:
        pf.left_indent = Cm(left)
    if right is not None:
        pf.right_indent = Cm(right)
    if left_indent is not None:
        pf.left_indent = Cm(left_indent)
    if hanging is not None:
        pf.first_line_indent = Cm(-hanging)
    try:
        pf.widow_control = True
    except Exception:
        pass
    return st


INLINE = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")


def add_bookmark(paragraph, name: str) -> None:
    """Attach a Word bookmark to the whole paragraph (after its pPr)."""
    global _BM_ID
    if name in _USED_BMS:
        return
    _USED_BMS.add(name)
    bid = str(_BM_ID)
    _BM_ID += 1
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bid)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bid)
    ppr = paragraph._p.pPr
    if ppr is not None:
        ppr.addnext(start)
    else:
        paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_xref_run(paragraph, anchor: str, display: str,
                 bold: bool = False, italic: bool = False) -> None:
    """Add a clickable internal hyperlink to a bookmark anchor."""
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    if bold:
        rpr.append(OxmlElement("w:b"))
    if italic:
        rpr.append(OxmlElement("w:i"))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1F3864")
    rpr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = display
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def add_text_chunk(paragraph, text: str, bold: bool = False, italic: bool = False) -> None:
    pos = 0
    for m in XREF_TOKEN.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.bold = bold
            r.italic = italic
        add_xref_run(paragraph, m.group(1), m.group(2), bold, italic)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.bold = bold
        r.italic = italic


_REF_ZH = re.compile(
    r"(第\s*(?P<s1>\d+(?:\.\d+)?)\s*节)|(第(?P<s2>[一二三四五六七八九十]+)节)|"
    r"(表\s*(?P<t>\d+))|"
    r"(?<![A-Za-z0-9_])(?P<prop>P[1-7])(?![0-9A-Za-z_])|"
    r"(?<![A-Za-z0-9_])(?P<hyp>H[1-7][ab]?)(?![0-9A-Za-z_])"
)
_REF_EN = re.compile(
    r"(Section\s+(?P<s1>\d+(?:\.\d+)?))|"
    r"(Table\s+(?P<t>\d+))|"
    r"(?<![A-Za-z0-9_])(?P<prop>P[1-7])(?![0-9A-Za-z_])|"
    r"(?<![A-Za-z0-9_])(?P<hyp>H[1-7][ab]?)(?![0-9A-Za-z_])"
)


def crossrefify(text: str) -> str:
    """Turn textual references into {{ref:anchor|display}} link tokens.

    Done in one re.sub pass so already-inserted tokens are not rescanned.
    """
    pat = _REF_ZH if CURRENT_LANG == "zh" else _REF_EN

    def repl(m):
        if m.group("s1"):
            anchor = "sec_" + m.group("s1").replace(".", "_")
        elif "s2" in m.groupdict() and m.group("s2"):
            anchor = "sec_" + str(CN_NUM[m.group("s2")])
        elif m.group("t"):
            anchor = "tab_" + m.group("t")
        elif m.group("prop"):
            anchor = "prop_" + m.group("prop")
        else:
            anchor = "hyp_" + m.group("hyp")
        return "{{ref:%s|%s}}" % (anchor, m.group(0))

    return pat.sub(repl, text)


def add_markup(paragraph, text: str) -> None:
    text = crossrefify(text)
    for piece in INLINE.split(text):
        if not piece:
            continue
        if piece.startswith("**") and piece.endswith("**") and len(piece) > 4:
            add_text_chunk(paragraph, piece[2:-2], bold=True)
        elif piece.startswith("*") and piece.endswith("*") and len(piece) > 2:
            add_text_chunk(paragraph, piece[1:-1], italic=True)
        else:
            add_text_chunk(paragraph, piece)


def insert_paragraph_border(paragraph, edge="bottom", color="1F3864", sz=6, space=2):
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        # keep schema order: pBdr comes before shd/tabs/spacing/ind/jc/rPr etc.
        ppr.insert_element_before(
            pbdr,
            "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
            "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
            "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
            "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
            "w:mirrorIndents", "w:suppressOverlap", "w:jc",
            "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
            "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr",
            "w:sectPr", "w:pPrChange",
        )
    line = OxmlElement(f"w:{edge}")
    line.set(qn("w:val"), "single")
    line.set(qn("w:sz"), str(sz))
    line.set(qn("w:space"), str(space))
    line.set(qn("w:color"), color)
    pbdr.append(line)


def get_or_add_cols(sect_pr):
    col = sect_pr.find(qn("w:cols"))
    if col is None:
        col = OxmlElement("w:cols")
        doc_grid = sect_pr.find(qn("w:docGrid"))
        if doc_grid is not None:
            doc_grid.addprevious(col)
        else:
            sect_pr.append(col)
    return col


def set_section_columns(section, num, space_cm=0.8, sep=True):
    col = get_or_add_cols(section._sectPr)
    col.set(qn("w:num"), str(num))
    col.set(qn("w:space"), str(int(space_cm * 566.93)))  # cm -> twips
    col.set(qn("w:equalWidth"), "1")
    if sep and num > 1:
        col.set(qn("w:sep"), "1")
    elif qn("w:sep") in col.attrib:
        del col.attrib[qn("w:sep")]


def add_field(paragraph, instr: str, placeholder: str = "1") -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)
    run = paragraph.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    run._r.append(it)
    run = paragraph.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run._r.append(fld_sep)
    paragraph.add_run(placeholder)
    run = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_end)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_table_borders(table, color="AAB4C3", sz=4):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), color)
        borders.append(e)
    tbl_pr.append(borders)


def set_cell_margins(table, top=35, bottom=35, left=70, right=70):
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:w"), str(val))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tbl_pr.append(mar)


def set_table_width(table, widths_cm):
    total = sum(widths_cm)
    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblW")):
        tbl_pr.remove(old)
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(int(total * 566.93)))
    tw.set(qn("w:type"), "dxa")
    tbl_pr.append(tw)
    table.autofit = False
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = Cm(widths_cm[idx])
    for col_idx, width in enumerate(widths_cm):
        table.columns[col_idx].width = Cm(width)


def add_table(doc, rows, widths_cm, header=True):
    ncols = len(rows[0])
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width(table, widths_cm)
    set_table_borders(table)
    set_cell_margins(table)
    for r_idx, row_data in enumerate(rows):
        for c_idx, value in enumerate(row_data):
            cell = table.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.style = doc.styles["Paper Table Text"]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_markup(p, value)
            if header and r_idx == 0:
                for run in p.runs:
                    run.bold = True
                shade_cell(cell, "E8EDF4")
        # prevent rows splitting across pages
        tr_pr = table.rows[r_idx]._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        tr_pr.append(cant)
        if header and r_idx == 0:
            th = OxmlElement("w:tblHeader")
            tr_pr.append(th)
    return table


def add_spacer(doc, pt=4):
    p = doc.add_paragraph(style="Table Spacer")
    p.paragraph_format.space_after = Pt(pt)
    return p


def read_front(path=None):
    data = {}
    path = path or (ROOT / "paper_front.md")
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("[") and "]" in line:
            tag, value = line[1:].split("]", 1)
            data[tag.strip()] = value.strip()
    return data


def build(lang="zh"):
    global OUTPUT, CURRENT_LANG, _BM_ID
    CURRENT_LANG = lang
    _BM_ID = 1000
    _USED_BMS.clear()
    if lang == "zh":
        OUTPUT = ROOT / "后工具人假说_v0.3_交叉引用版.docx"
        front_file = "paper_front.md"
        body_files = ("paper_body_1.md", "paper_body_2.md", "paper_body_3.md", "paper_refs.md")
    else:
        OUTPUT = ROOT / "The-Post-Instrumental-Human_v0.3_EN.docx"
        front_file = "en_front.md"
        body_files = ("en_body_1.md", "en_body_2.md", "en_body_3.md", "en_refs.md")
    fm = read_front(ROOT / front_file)

    doc = Document()
    # core properties
    doc.core_properties.title = fm["TITLE"]
    doc.core_properties.subject = "后工具人假说" if lang == "zh" else "The Post-Instrumental Human"
    doc.core_properties.author = "DeepSeek V4.1 Flash 1214"
    doc.core_properties.keywords = fm.get("KEY_ZH") or fm.get("KEY_EN", "")
    doc.core_properties.comments = "2026年12月" if lang == "zh" else "December 2026"

    # Page setup
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.55)
    sec.bottom_margin = Cm(1.55)
    sec.left_margin = Cm(1.75)
    sec.right_margin = Cm(1.75)
    sec.header_distance = Cm(0.75)
    sec.footer_distance = Cm(0.8)
    sec.gutter = Cm(0)

    # Normal / base styles
    normal = doc.styles["Normal"]
    style_font(normal, size=10.5)
    normal.paragraph_format.space_after = Pt(0)

    # Custom styles
    add_paragraph_style(doc, "Paper Title", size=21, bold=True, color=NAVY,
                        latin=EN_FONT, east_asian=HEAD_FONT_CN,
                        alignment=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4,
                        line=1.12)
    add_paragraph_style(doc, "Paper Subtitle", size=12.5, bold=False, color=RGBColor(0x33, 0x3A, 0x45),
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                        before=0, after=4, line=1.15)
    add_paragraph_style(doc, "Paper Title EN", size=9.5, italic=True, color=MUTED,
                        alignment=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2, line=1.1)
    add_paragraph_style(doc, "Paper Author", size=10.5, bold=True, color=RGBColor(0x33, 0x3A, 0x45),
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                        before=3, after=0, line=1.05)
    add_paragraph_style(doc, "Paper Date", size=8.5, color=MUTED,
                        alignment=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=3,
                        line=1.0, east_asian=HEAD_FONT_CN)
    add_paragraph_style(doc, "Paper Abs Label", size=9.5, bold=True, color=NAVY,
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                        before=3, after=0, line=1.0)
    add_paragraph_style(doc, "Paper Abs ZH", size=9.5, color=RGBColor(0x22, 0x22, 0x22),
                        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0,
                        line=1.22, left=0.35, right=0.35, first_line=0.56)
    add_paragraph_style(doc, "Paper Keywords", size=9, color=RGBColor(0x33, 0x33, 0x33),
                        alignment=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=0,
                        line=1.15, left=0.35, right=0.35)
    add_paragraph_style(doc, "Paper Abs EN", size=8.8, color=RGBColor(0x22, 0x22, 0x22),
                        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, before=1, after=0,
                        line=1.13, left=0.35, right=0.35)
    add_paragraph_style(doc, "Paper Abs Main EN", size=9.5, color=RGBColor(0x22, 0x22, 0x22),
                        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0,
                        line=1.2, left=0.35, right=0.35)
    add_paragraph_style(doc, "Paper Keywords EN", size=8.5, color=RGBColor(0x33, 0x33, 0x33),
                        alignment=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=0,
                        line=1.1, left=0.35, right=0.35)
    add_paragraph_style(doc, "Paper H1", size=13, bold=True, color=NAVY,
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                        before=10, after=4, line=1.1, keep_with_next=True)
    add_paragraph_style(doc, "Paper H2", size=11, bold=True, color=NAVY,
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                        before=7, after=2, line=1.12, keep_with_next=True)
    add_paragraph_style(doc, "Paper Body", size=10.5, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                        before=0, after=1.5, line=1.24, first_line=0.74)
    add_paragraph_style(doc, "Paper Bullet", size=10.5, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                        before=0, after=1.0, line=1.2, left=0.45, hanging=0.28)
    add_paragraph_style(doc, "Paper Equation", size=10.5, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                        before=3, after=3, line=1.15, east_asian="宋体")
    add_paragraph_style(doc, "Paper Caption", size=8.6, bold=True, color=RGBColor(0x33, 0x3A, 0x45),
                        east_asian=HEAD_FONT_CN, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                        before=4, after=2, line=1.05, keep_with_next=True)
    add_paragraph_style(doc, "Paper Table Text", size=8.1, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                        before=0, after=0, line=1.05)
    add_paragraph_style(doc, "Paper Reference", size=8.4, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                        before=0, after=1.6, line=1.08, left=0.42, hanging=0.42)
    add_paragraph_style(doc, "Table Spacer", size=3, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                        before=0, after=0, line=1.0)
    # ---------- Front matter ----------
    p = doc.add_paragraph(style="Paper Title")
    p.add_run(fm["TITLE"])

    p = doc.add_paragraph(style="Paper Subtitle")
    p.add_run(fm["SUBTITLE"])

    if fm.get("TITLE_EN"):
        p = doc.add_paragraph(style="Paper Title EN")
        p.add_run(fm["TITLE_EN"])

    p = doc.add_paragraph(style="Paper Author")
    p.add_run(fm["AUTHOR"])
    p = doc.add_paragraph(style="Paper Date")
    p.add_run(fm["DATE"])
    # thin navy rule after title block
    rule = doc.add_paragraph(style="Table Spacer")
    insert_paragraph_border(rule, "bottom", "1F3864", 8, 5)
    rule.paragraph_format.space_after = Pt(4)

    if lang == "zh":
        p = doc.add_paragraph(style="Paper Abs Label")
        p.add_run("摘要")
        p = doc.add_paragraph(style="Paper Abs ZH")
        p.add_run(fm["ABS_ZH"])
        p = doc.add_paragraph(style="Paper Keywords")
        r = p.add_run("关键词：")
        r.bold = True
        r.font.color.rgb = NAVY
        p.add_run(fm["KEY_ZH"])

        p = doc.add_paragraph(style="Paper Abs Label")
        p.add_run("Abstract")
        p = doc.add_paragraph(style="Paper Abs EN")
        p.add_run(fm["ABS_EN"])
        p = doc.add_paragraph(style="Paper Keywords EN")
        r = p.add_run("Keywords: ")
        r.bold = True
        r.font.color.rgb = NAVY
        p.add_run(fm["KEY_EN"])
    else:
        p = doc.add_paragraph(style="Paper Abs Label")
        p.add_run("Abstract")
        p = doc.add_paragraph(style="Paper Abs Main EN")
        p.add_run(fm["ABS_EN"])
        p = doc.add_paragraph(style="Paper Keywords")
        r = p.add_run("Keywords: ")
        r.bold = True
        r.font.color.rgb = NAVY
        p.add_run(fm["KEY_EN"])

    # ---------- New continuous section for two-column body ----------
    body_sec = doc.add_section(WD_SECTION.CONTINUOUS)
    body_sec.page_width = sec.page_width
    body_sec.page_height = sec.page_height
    body_sec.top_margin = sec.top_margin
    body_sec.bottom_margin = sec.bottom_margin
    body_sec.left_margin = sec.left_margin
    body_sec.right_margin = sec.right_margin
    body_sec.header_distance = sec.header_distance
    body_sec.footer_distance = sec.footer_distance
    set_section_columns(sec, 1)
    set_section_columns(body_sec, 2, 0.85, True)
    # helper to add display pieces
    def add_h1(text):
        p = doc.add_paragraph(style="Paper H1")
        p.add_run(text)
        if CURRENT_LANG == "zh":
            m = re.match(r"^([一二三四五六七八九十]+)、", text)
            if m:
                add_bookmark(p, "sec_" + str(CN_NUM[m.group(1)]))
        else:
            m = re.match(r"^(\d+)\.", text)
            if m:
                add_bookmark(p, "sec_" + m.group(1))
        return p

    def add_h2(text):
        p = doc.add_paragraph(style="Paper H2")
        p.add_run(text)
        m = re.match(r"^(\d+(?:\.\d+)+)\s", text)
        if m:
            add_bookmark(p, "sec_" + m.group(1).replace(".", "_"))
        return p

    def add_body(text):
        p = doc.add_paragraph(style="Paper Body")
        add_markup(p, text)
        for m in re.finditer(r"\*\*(?:命题\s*|Proposition\s+)?(P[1-7])\b", text):
            add_bookmark(p, "prop_" + m.group(1))
        for m in re.finditer(r"\*\*(H[1-7][ab]?)\b", text):
            add_bookmark(p, "hyp_" + m.group(1))
        return p

    def add_bullet(text):
        p = doc.add_paragraph(style="Paper Bullet")
        p.add_run("• ")
        add_markup(p, text)
        return p

    def add_equation(text):
        p = doc.add_paragraph(style="Paper Equation")
        r = p.add_run(text)
        r.italic = True
        # slightly compact + readable
        r.font.name = EN_FONT
        return p

    def add_caption(text):
        p = doc.add_paragraph(style="Paper Caption")
        p.add_run(text)
        m = re.match(r"^(?:表|Table)\s*(\d+)", text)
        if m:
            add_bookmark(p, "tab_" + m.group(1))
        return p

    def add_ref(text):
        p = doc.add_paragraph(style="Paper Reference")
        add_markup(p, text)
        return p

    def process_markdown(path):
        lines = path.read_text(encoding="utf-8").splitlines()
        i = 0
        while i < len(lines):
            raw = lines[i].rstrip()
            line = raw.strip()
            if not line:
                i += 1
                continue
            if line.startswith("### "):
                p = doc.add_paragraph(style="Paper H2")
                p.add_run(line[4:].strip())
                i += 1
            elif line.startswith("## "):
                add_h2(line[3:].strip())
                i += 1
            elif line.startswith("# "):
                add_h1(line[2:].strip())
                i += 1
            elif line.startswith("[EQ]"):
                add_equation(line[4:].strip())
                i += 1
            elif line == "[COLBREAK]":
                p = doc.add_paragraph(style="Table Spacer")
                p.add_run().add_break(WD_BREAK.COLUMN)
                i += 1
            elif line.startswith("[CAP]"):
                add_caption(line[5:].strip())
                i += 1
            elif line.startswith("[REF]"):
                add_ref(line[5:].strip())
                i += 1
            elif line.startswith("[TABLE]"):
                table_lines = []
                i += 1
                while i < len(lines) and lines[i].strip() != "[/TABLE]":
                    if lines[i].strip():
                        table_lines.append(lines[i].strip())
                    i += 1
                i += 1  # skip [/TABLE]
                rows = [ln.split("\t") for ln in table_lines]
                ncols = len(rows[0])
                for rr in rows:
                    # pad if malformed
                    while len(rr) < ncols:
                        rr.append("")
                h0 = rows[0][0]
                if ncols == 3 and h0 == "符号":
                    widths = [0.85, 4.0, 3.3]
                elif ncols == 3 and h0 == "Symbol":
                    widths = [1.25, 3.65, 3.25]
                elif ncols == 3 and h0 == "条件":
                    widths = [0.7, 4.1, 3.35]
                elif ncols == 3 and h0 == "Condition":
                    widths = [1.25, 3.95, 2.95]
                elif ncols == 3 and h0 == "情景":
                    widths = [1.45, 2.3, 4.4]
                elif ncols == 3 and h0 == "Scenario":
                    widths = [2.15, 1.95, 4.05]
                elif ncols == 4 and h0 == "核心命题":
                    widths = [1.35, 0.95, 2.85, 3.0]
                elif ncols == 4 and h0 == "Prop.":
                    widths = [1.05, 0.95, 2.9, 3.25]
                elif ncols == 4 and h0 == "等级":
                    widths = [0.45, 1.55, 3.35, 2.8]
                elif ncols == 4 and h0 == "Tier":
                    widths = [0.95, 1.95, 2.85, 2.4]
                elif ncols == 4 and h0 == "行动者":
                    widths = [1.45, 1.95, 1.95, 2.8]
                elif ncols == 4 and h0 == "Actor":
                    widths = [2.0, 1.65, 1.7, 2.8]
                else:
                    widths = [1.52, 2.42, 4.36]
                add_table(doc, rows, widths)
                add_spacer(doc, 4)
            elif line.startswith("- "):
                add_bullet(line[2:].strip())
                i += 1
            else:
                # gather lines until blank line to support soft-wrapped paragraphs
                buf = [line]
                i += 1
                while i < len(lines) and lines[i].strip() and not lines[i].startswith(("#", "[", "- ")):
                    buf.append(lines[i].strip())
                    i += 1
                add_body(" ".join(buf))
        return

    for name in body_files:
        process_markdown(ROOT / name)

    # drop final empty paragraph if any (none deliberately)
    doc.save(OUTPUT)
    print(f"Saved {OUTPUT}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        for lang_arg in sys.argv[1:]:
            build(lang_arg)
    else:
        build("zh")
        build("en")
