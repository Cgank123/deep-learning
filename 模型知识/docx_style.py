# -*- coding: utf-8 -*-
"""生成《反向传播算法总结》Word 文档。"""

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import re
import os


# ---------- 基础设置 ----------
NAVY = "17365D"
BLUE = "1F4E79"
MID_BLUE = "2F6B9A"
LIGHT_BLUE = "EAF3FB"
PALE_BLUE = "F4F8FC"
BORDER = "D9E2EC"
TEXT = "1E293B"
MUTED = "5B6B7F"
WHITE = "FFFFFF"

BODY_EA = "宋体"
HEAD_EA = "微软雅黑"
BODY_LATIN = "Cambria"
HEAD_LATIN = "Calibri"
MATH = "Cambria Math"
CODE = "Consolas"


def set_run_font(run, latin=BODY_LATIN, east=BODY_EA, size=11,
                 color=TEXT, bold=False, italic=False):
    run.font.name = latin
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    run.bold = bold
    run.italic = italic


def style_font(style, latin, east, size, color=TEXT, bold=False):
    style.font.name = latin
    style.font.size = Pt(size)
    style.font.color.rgb = RGBColor.from_string(color)
    style.font.bold = bold
    style.element.rPr.rFonts.set(qn("w:eastAsia"), east)


def set_paragraph_border(paragraph, color=BORDER, sz=6, space=1, edge="bottom"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:space"), str(space))
    el.set(qn("w:color"), color)
    pBdr.append(el)


def add_paragraph_shading(paragraph, fill, font_size=4, exact_line=6):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)
    p = paragraph
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(exact_line)
    r = p.add_run(" ")
    set_run_font(r, "Calibri", "Calibri", font_size, WHITE)


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, left=110, bottom=80, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = tcMar.find(qn(f"w:{name}"))
        if el is None:
            el = OxmlElement(f"w:{name}")
            tcMar.append(el)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")


def set_table_borders(table, color=BORDER, sz=4):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def set_table_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)


def set_cell_borders(cell, **kwargs):
    """kwargs: top, left, bottom, right = dict(val, sz, color, space)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for edge, spec in kwargs.items():
        el = tcBorders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            tcBorders.append(el)
        el.set(qn("w:val"), spec.get("val", "single"))
        el.set(qn("w:sz"), str(spec.get("sz", 4)))
        el.set(qn("w:space"), str(spec.get("space", 0)))
        el.set(qn("w:color"), spec.get("color", BORDER))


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


def add_rich_text(paragraph, text, size=11, color=TEXT, east=BODY_EA, latin=BODY_LATIN):
    """支持 **粗体** 与 `行内代码` 的简单富文本。"""
    pattern = re.compile(r"(\*\*.*?\*\*|`.*?`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            set_run_font(r, latin, east, size, color)
        token = m.group(0)
        if token.startswith("**"):
            inner = token[2:-2]
            r = paragraph.add_run(inner)
            set_run_font(r, latin, east, size, color, bold=True)
        else:
            inner = token[1:-1]
            r = paragraph.add_run(inner)
            set_run_font(r, CODE, CODE, size - 0.5, MID_BLUE)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, latin, east, size, color)


def add_body(doc, text, size=11, color=TEXT, space_after=5, first_line_indent=True,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.38
    if first_line_indent:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    add_rich_text(p, text, size=size, color=color)
    return p


def add_bullet(doc, text, level=0, size=10.8, space_after=2):
    style = "List Bullet" if level == 0 else "List Bullet 2"
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    add_rich_text(p, text, size=size)
    return p


def add_heading(doc, text, level, number=None):
    if number:
        label = f"{number}  {text}"
    else:
        label = text
    p = doc.add_paragraph(style=f"Heading {level}")
    r = p.add_run(label)
    if level == 1:
        set_run_font(r, HEAD_LATIN, HEAD_EA, 18, NAVY, bold=True)
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(9)
        set_paragraph_border(p, "D6E4F0", sz=12, space=4)
    elif level == 2:
        set_run_font(r, HEAD_LATIN, HEAD_EA, 14, BLUE, bold=True)
        p.paragraph_format.space_before = Pt(13)
        p.paragraph_format.space_after = Pt(4)
    else:
        set_run_font(r, HEAD_LATIN, HEAD_EA, 12, MID_BLUE, bold=True)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    return p


def add_equation(doc, formula, space_before=2, space_after=6, color="13243A", size=11.2):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(formula)
    set_run_font(r, MATH, MATH, size, color)
    return p


def add_caption(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    set_run_font(r, BODY_LATIN, BODY_EA, 9, MUTED)
    return p


def add_callout(doc, title, body, fill=LIGHT_BLUE, accent=BLUE):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_no_borders(table)
    cell = table.cell(0, 0)
    cell.width = Cm(15.8)
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=130, left=180, bottom=130, right=180)
    set_cell_borders(cell, left={"val": "single", "sz": 24, "color": accent, "space": 0})
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    set_run_font(r, HEAD_LATIN, HEAD_EA, 10.2, accent, bold=True)
    if body:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.25
        add_rich_text(p2, body, size=10.2, color=TEXT)
    # 表后留白
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(5)
    return table


def add_code_block(doc, code, title=None):
    if title:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(title)
        set_run_font(r, HEAD_LATIN, HEAD_EA, 9.5, BLUE, bold=True)
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_no_borders(table)
    cell = table.cell(0, 0)
    cell.width = Cm(15.8)
    set_cell_shading(cell, "F6F8FA")
    set_cell_margins(cell, top=130, left=160, bottom=130, right=160)
    set_cell_borders(
        cell,
        top={"val": "single", "sz": 4, "color": BORDER},
        bottom={"val": "single", "sz": 4, "color": BORDER},
        left={"val": "single", "sz": 16, "color": "8FB9E0"},
        right={"val": "single", "sz": 4, "color": BORDER},
    )
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    lines = code.strip("\n").split("\n")
    for idx, line in enumerate(lines):
        if idx > 0:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
        r = p.add_run(line if line else " ")
        set_run_font(r, CODE, CODE, 8.8, "1F2937")
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(6)
    return table


def add_table(doc, headers, rows, widths_cm, caption=None, header_fill=NAVY,
              font_size=9.4, first_col_bold=False, align_center_cols=None):
    if caption:
        add_caption(doc, caption, align=WD_ALIGN_PARAGRAPH.LEFT)
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table, BORDER, 4)
    for i, w in enumerate(widths_cm):
        table.columns[i].width = Cm(w)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    prevent_row_split(hdr)
    for j, h in enumerate(headers):
        cell = hdr.cells[j]
        cell.width = Cm(widths_cm[j])
        set_cell_shading(cell, header_fill)
        set_cell_margins(cell, top=80, left=90, bottom=80, right=90)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(h)
        set_run_font(r, HEAD_LATIN, HEAD_EA, font_size, WHITE, bold=True)
    for i, row in enumerate(rows, start=1):
        tr = table.rows[i]
        prevent_row_split(tr)
        bg = PALE_BLUE if i % 2 == 0 else WHITE
        for j, val in enumerate(row):
            cell = tr.cells[j]
            cell.width = Cm(widths_cm[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=65, left=90, bottom=65, right=90)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            if align_center_cols and j in align_center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.14
            # 公式列使用 Cambria Math
            is_math = j == 1 and (len(row) == 3 and headers[0] in ("层 / 运算",))
            if is_math:
                r = p.add_run(val)
                set_run_font(r, MATH, MATH, font_size - 0.2, TEXT)
            elif val.startswith("`") and val.endswith("`"):
                r = p.add_run(val.strip("`"))
                set_run_font(r, CODE, CODE, font_size - 0.3, TEXT)
            else:
                add_rich_text(p, val, size=font_size, color=TEXT)
                if first_col_bold and j == 0:
                    for r in p.runs:
                        r.bold = True
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(5)
    return table


def add_flow_strip(doc):
    steps = [
        ("① 前向传播", "计算每层激活\n保存中间结果"),
        ("② 误差函数", "得到标量损失\nL(θ)"),
        ("③ 反向传播", "逆序遍历计算图\n传播梯度"),
        ("④ 全部梯度", "一次得到 ∂L/∂θ\n供所有参数使用"),
        ("⑤ 优化更新", "SGD / AdamW\nθ ← θ − ηg"),
    ]
    table = doc.add_table(rows=1, cols=9)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_no_borders(table)
    fills = ["DCEBFA", "C9E0F5", "B4D2EE", "9CC5E9", "2E6A9F"]
    text_colors = [NAVY, NAVY, NAVY, NAVY, WHITE]
    widths = [2.75, 0.62, 2.75, 0.62, 2.75, 0.62, 2.75, 0.62, 2.75]
    for i, w in enumerate(widths):
        table.columns[i].width = Cm(w)
    for idx, (title, desc) in enumerate(steps):
        col = idx * 2
        cell = table.cell(0, col)
        cell.width = Cm(widths[col])
        set_cell_shading(cell, fills[idx])
        set_cell_margins(cell, top=110, left=70, bottom=110, right=70)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(title)
        set_run_font(r, HEAD_LATIN, HEAD_EA, 9.1, text_colors[idx], bold=True)
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.05
        r2 = p2.add_run(desc)
        set_run_font(r2, BODY_LATIN, BODY_EA, 7.8, text_colors[idx])
        # 箭头
        if idx < len(steps) - 1:
            arrow_cell = table.cell(0, col + 1)
            arrow_cell.width = Cm(widths[col + 1])
            set_cell_margins(arrow_cell, top=40, left=0, bottom=40, right=0)
            arrow_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            pa = arrow_cell.paragraphs[0]
            pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pa.paragraph_format.space_before = Pt(0)
            pa.paragraph_format.space_after = Pt(0)
            ra = pa.add_run("→")
            set_run_font(ra, MATH, MATH, 15, "6B8EB3", bold=True)


def add_page_number_field(paragraph):
    run = paragraph.add_run()
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "1"
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    run._r.append(fld1)
    run._r.append(instr)
    run._r.append(fld2)
    run._r.append(txt)
    run._r.append(fld3)
    set_run_font(run, BODY_LATIN, BODY_EA, 8.5, MUTED)


