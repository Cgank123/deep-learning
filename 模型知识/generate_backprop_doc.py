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


# ---------- 文档初始化 ----------
doc = Document()
section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.25)
section.bottom_margin = Cm(2.0)
section.left_margin = Cm(2.4)
section.right_margin = Cm(2.4)
section.header_distance = Cm(1.0)
section.footer_distance = Cm(0.9)
section.different_first_page_header_footer = True

normal = doc.styles["Normal"]
style_font(normal, BODY_LATIN, BODY_EA, 11, TEXT)
normal.paragraph_format.line_spacing = 1.38
normal.paragraph_format.space_after = Pt(5)

for lvl in (1, 2, 3):
    style = doc.styles[f"Heading {lvl}"]
    style.font.name = HEAD_LATIN
    style.element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_EA)

# 页眉
header = section.header
hp = header.paragraphs[0]
hp.text = ""
hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.2), WD_TAB_ALIGNMENT.RIGHT)
r1 = hp.add_run("反向传播算法总结")
set_run_font(r1, HEAD_LATIN, HEAD_EA, 8.5, MUTED)
r2 = hp.add_run("\t\t深度学习 · 算法笔记")
set_run_font(r2, HEAD_LATIN, HEAD_EA, 8.5, MUTED)
set_paragraph_border(hp, "D9E2EC", sz=4, space=3)

# 页脚
footer = section.footer
fp = footer.paragraphs[0]
fp.text = ""
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("— ")
set_run_font(r, BODY_LATIN, BODY_EA, 8.5, MUTED)
add_page_number_field(fp)
r = fp.add_run(" —")
set_run_font(r, BODY_LATIN, BODY_EA, 8.5, MUTED)

# 文档属性
doc.core_properties.title = "反向传播算法总结"
doc.core_properties.subject = "反向传播、链式法则、梯度下降与 Transformer 训练"
doc.core_properties.author = "深度学习学习笔记"
doc.core_properties.keywords = "反向传播, BP, 梯度下降, Transformer, 深度学习"

# ---------- 封面 ----------
bar = doc.add_paragraph()
add_paragraph_shading(bar, NAVY, font_size=2, exact_line=5)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(76)
p.paragraph_format.space_after = Pt(6)
r = p.add_run("DEEP LEARNING NOTES  /  01")
set_run_font(r, HEAD_LATIN, HEAD_LATIN, 10, "6B7F96", bold=True)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("反向传播算法")
set_run_font(r, HEAD_LATIN, HEAD_EA, 38, NAVY, bold=True)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after = Pt(14)
r = p.add_run("从链式法则到 Transformer 训练")
set_run_font(r, HEAD_LATIN, HEAD_EA, 17, MID_BLUE)

line = doc.add_paragraph()
line.paragraph_format.space_before = Pt(0)
line.paragraph_format.space_after = Pt(18)
r = line.add_run(" ")
set_run_font(r, "Calibri", "Calibri", 2, BLUE)
set_paragraph_border(line, "2F6B9A", sz=18, space=0)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(36)
r = p.add_run("误差函数  ·  计算图  ·  梯度递推  ·  优化更新")
set_run_font(r, HEAD_LATIN, HEAD_EA, 10.5, MUTED)

add_callout(
    doc,
    "内容摘要",
    "本文用统一的计算图视角梳理反向传播：从误差函数出发，沿前向计算保存的中间量反向应用链式法则，高效得到损失对全部参数的梯度；再由优化器完成参数更新。内容覆盖通用递推、常见层梯度、数值例子、Transformer 中注意力与 FFN 的反向传播，以及工程实现中的关键细节。",
    fill="F2F7FC", accent=BLUE,
)

for _ in range(5):
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = Pt(10)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(4)
r = p.add_run("深度学习核心算法系列")
set_run_font(r, HEAD_LATIN, HEAD_EA, 10, NAVY, bold=True)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("2026 年 12 月")
set_run_font(r, BODY_LATIN, BODY_EA, 9.5, MUTED)

doc.add_page_break()

# ---------- 核心速览 ----------
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("00  /  QUICK OVERVIEW")
set_run_font(r, HEAD_LATIN, HEAD_LATIN, 8.8, "6B7F96", bold=True)

add_heading(doc, "核心速览", 1)

add_body(
    doc,
    "反向传播解决的是 **“怎么高效算梯度”**，梯度下降或 Adam 解决的是 **“怎么用梯度更新参数”**。二者共同构成神经网络的训练循环，但并不是同一件事。",
    first_line_indent=False,
)

add_flow_strip(doc)
add_caption(doc, "图 1  神经网络训练循环：前向传播建立计算图，反向传播计算梯度，优化器更新参数")

add_callout(
    doc,
    "一句话定义",
    "反向传播（Backpropagation）是以损失函数为起点，在计算图上按拓扑逆序应用链式法则，计算损失对每个参数的偏导数的一类算法；对神经网络而言，通常指反向模式自动微分（reverse-mode automatic differentiation）。",
)

add_heading(doc, "三个核心公式", 2)
add_body(doc, "**前向计算：**逐层计算激活，并在最后得到标量损失。", first_line_indent=False, space_after=2)
add_equation(doc, "a₀ = x,    zₗ = Wₗaₗ₋₁ + bₗ,    aₗ = σₗ(zₗ),    L = ℓ(a_L, y)")
add_body(doc, "**反向递推：**定义误差项 δₗ = ∂L/∂zₗ，则从输出层逐层向输入层传播。", first_line_indent=False, space_after=2)
add_equation(doc, "δₗ = (Wₗ₊₁ᵀ δₗ₊₁) ⊙ σₗ′(zₗ)")
add_body(doc, "**参数更新：**先得到参数梯度，再由优化器执行更新。", first_line_indent=False, space_after=2)
add_equation(doc, "∂L/∂Wₗ = δₗ aₗ₋₁ᵀ,    Wₗ ← Wₗ − η ∂L/∂Wₗ")

add_heading(doc, "阅读地图", 2)
add_table(
    doc,
    ["章节", "回答的问题"],
    [
        ["1  计算图与训练目标", "为什么需要反向传播，它和梯度下降是什么关系"],
        ["2  前向传播与误差函数", "训练时计算了哪些量，哪些中间结果必须保存"],
        ["3  链式法则与梯度递推", "δₗ 如何从损失逐层传回，参数梯度如何形成"],
        ["4  常见层梯度速查", "线性层、激活、Softmax、LayerNorm、MSE 的公式"],
        ["5  一个数值例子", "用一个小网络完整走一遍前向、反向和更新"],
        ["6  Transformer 中的反向传播", "Q/K/V、注意力、残差、LayerNorm、FFN 如何反传"],
        ["7–8  优化与工程实现", "SGD/Adam/AdamW、梯度检查、混合精度与常见故障"],
    ],
    widths_cm=[5.2, 10.5],
    font_size=9.1,
    first_col_bold=True,
)

# ---------- 1 ----------
add_heading(doc, "反向传播在训练中的位置", 1, "1")
add_body(
    doc,
    "神经网络的训练可以拆成两个相互配合的问题：**如何计算梯度**，以及**如何利用梯度更新参数**。反向传播回答第一个问题，优化算法回答第二个问题。",
    first_line_indent=False,
)

add_heading(doc, "1.1  优化目标", 2)
add_body(
    doc,
    "给定训练集 {(xᵢ, yᵢ)}，模型由参数 θ 表示，训练目标是让经验风险最小：",
)
add_equation(doc, "L(θ) = (1/N) Σᵢ ℓ(fθ(xᵢ), yᵢ)")
add_body(
    doc,
    "这里的 L(θ) 通常称为**误差函数、损失函数或目标函数**；ℓ 是单个样本的损失。神经网络优化一般是非凸问题，梯度下降只能保证在局部沿下降方向移动，并不保证找到全局最优。",
)

add_heading(doc, "1.2  为什么需要反向传播", 2)
add_body(
    doc,
    "参数数量 P 可能达到数百万甚至数十亿。如果对每个参数做数值有限差分：",
)
add_equation(doc, "(L(θ + εeᵢ) − L(θ − εeᵢ)) / (2ε)")
add_body(
    doc,
    "每算一个偏导数就要至少两次前向计算，全部参数需要约 O(P) 次前向传播。反向传播利用计算图中**共享子表达式**的结构，只需一次前向和一次反向，就能同时得到所有参数的梯度；计算量大约是一次前向的几倍，而不是 P 倍。",
)
add_body(
    doc,
    "反向传播是**反向模式自动微分**在标量损失上的应用。它按链式法则精确计算梯度（只受浮点误差影响），不是数值近似，也不是符号推导。",
)

add_heading(doc, "1.3  两条信息流：前向与反向", 2)
add_body(
    doc,
    "前向传播从输入流向损失，计算并保存各层的预激活、激活值等；反向传播则从损失流向输入，沿相反方向传递梯度。计算图是有向无环图，反向传播按照拓扑逆序进行。",
)
add_callout(
    doc,
    "训练时的两条路径",
    "**前向（值）**：x → z₁ → a₁ → z₂ → a₂ → … → L\n**反向（梯度）**：∂L/∂L = 1 → ∂L/∂a_L → ∂L/∂z_L → … → ∂L/∂x\n反向传播需要局部导数与前向保存的中间量，因此显存占用通常随网络深度和 batch 大小增长。",
    fill=PALE_BLUE,
)
add_body(
    doc,
    "例如，对复合函数 L = ℓ(f_L(⋯f₁(x)⋯))，链式法则给出 ∂L/∂x = (∂L/∂y_L)(∂y_L/∂y_(L−1))⋯(∂y₁/∂x)。若把整个雅可比矩阵显式乘出来，代价可能很高；反向模式通过**向量-雅可比乘积**逐步计算，始终只传递与损失相关的梯度向量。",
)

# ---------- 2 ----------
add_heading(doc, "前向传播：从输入到误差", 1, "2")
add_body(
    doc,
    "在讨论反向传播之前，先固定前向计算的形式。以下使用列向量记号；对一个样本有：",
)
add_heading(doc, "2.1  一般的多层结构", 2)
add_equation(doc, "a₀ = x")
add_equation(doc, "zₗ = Wₗaₗ₋₁ + bₗ,    aₗ = σₗ(zₗ),    l = 1, …, L")
add_equation(doc, "L = ℓ(a_L, y)")
add_body(
    doc,
    "其中 Wₗ 是第 l 层的权重矩阵，bₗ 是偏置，σₗ 是逐元素激活函数。若网络的最后一层输出 logits z，再接交叉熵，则损失直接写成 ℓ(z, y)，不必把 Softmax 当成单独的隐藏层。",
)

add_heading(doc, "2.2  常见误差函数", 2)
add_table(
    doc,
    ["任务 / 损失", "定义", "对输出的梯度"],
    [
        ["均方误差 MSE", "L = (1/2B) Σᵦ ‖ŷᵦ − yᵦ‖²", "∂L/∂ŷᵦ = (ŷᵦ − yᵦ)/B"],
        ["二分类交叉熵", "L = −(1/B) Σᵦ [yᵦ ln pᵦ + (1−yᵦ)ln(1−pᵦ)], pᵦ = σ(zᵦ)", "∂L/∂zᵦ = (pᵦ − yᵦ)/B"],
        ["多分类交叉熵", "L = −(1/B) Σᵦ ln softmax(zᵦ)[yᵦ]", "∂L/∂zᵦ = (pᵦ − eᵧᵦ)/B"],
    ],
    widths_cm=[3.0, 8.5, 4.3],
    font_size=9.0,
    first_col_bold=True,
    caption="表 1  三种常见误差函数及其简化梯度",
)
add_body(
    doc,
    "多分类交叉熵与 Softmax 组合的梯度是 **p − y**：预测概率与 one-hot 标签之差。这个形式极大地简化了反向传播。工程实现中应使用 `log_softmax` 或 `cross_entropy` 这类数值稳定实现，避免先取 exp 再取 log 造成上溢或下溢。",
)

add_heading(doc, "2.3  为什么必须保存中间激活", 2)
add_body(
    doc,
    "反向传播需要两类历史信息：一是线性层输入 aₗ₋₁（用于计算 ∂L/∂Wₗ = δₗaₗ₋₁ᵀ），二是激活前的 zₗ 或激活值 aₗ（用于计算局部导数 σₗ′(zₗ)）。因此框架在前向时会缓存这些张量。",
)
add_body(
    doc,
    "这也是训练比推理更耗显存的主要原因。**梯度检查点（gradient checkpointing）**可以选择只保存部分层的激活，反向时重新计算其余层，以额外计算换显存；它不改变梯度的数学结果。",
)

# ---------- 3 ----------
add_heading(doc, "反向传播：链式法则的逆序遍历", 1, "3")
add_body(
    doc,
    "反向传播的数学核心只有一条：**链式法则**。之所以高效，是因为它沿计算图反向组织计算，把大量局部导数复用为向量-雅可比乘积。",
)

add_heading(doc, "3.1  从标量链式法则到向量形式", 2)
add_body(doc, "标量情形为：")
add_equation(doc, "L = f(g(x))  ⇒  dL/dx = (dL/df)(df/dg)(dg/dx)")
add_body(
    doc,
    "向量情形下，若 x ∈ ℝⁿ、y = g(x) ∈ ℝᵐ、L 为标量，则：",
)
add_equation(doc, "∂L/∂x = J_g(x)ᵀ ∂L/∂y")
add_body(
    doc,
    "其中 J_g 是 m×n 的雅可比矩阵。反向模式不必显式构造 J_g，而是直接计算 J_gᵀ 与上游梯度向量的乘积（vector-Jacobian product，VJP）。",
)

add_heading(doc, "3.2  误差项 δₗ 的递推", 2)
add_body(
    doc,
    "定义第 l 层预激活的误差项：",
)
add_equation(doc, "δₗ = ∂L/∂zₗ")
add_body(
    doc,
    "由于 zₗ = Wₗaₗ₋₁ + bₗ，aₗ = σₗ(zₗ)，且 zₗ₊₁ = Wₗ₊₁aₗ + bₗ₊₁，链式法则给出：",
)
add_equation(doc, "δₗ = (Wₗ₊₁ᵀ δₗ₊₁) ⊙ σₗ′(zₗ)")
add_body(
    doc,
    "其中 ⊙ 是逐元素乘积。该式说明：上游误差先通过 Wₗ₊₁ᵀ 传回，再乘以本层激活函数的导数。对于输出层，需要根据具体损失给出 δ_L = ∂L/∂z_L。",
)
add_callout(
    doc,
    "常见特例",
    "若最后一层是 Softmax 且损失为交叉熵，则 δ_L = p − y；若输出层是线性层且损失为 MSE（L = 1/2‖a−y‖²），则 δ_L = a − y。",
    fill="F3F8F3",
    accent="4A8060",
)

add_heading(doc, "3.3  参数梯度与输入梯度", 2)
add_body(doc, "由 zₗ = Wₗaₗ₋₁ + bₗ 及链式法则，立即得到：")
add_equation(doc, "∂L/∂Wₗ = δₗ aₗ₋₁ᵀ")
add_equation(doc, "∂L/∂bₗ = δₗ")
add_equation(doc, "∂L/∂aₗ₋₁ = Wₗᵀ δₗ")
add_body(
    doc,
    "注意 ∂L/∂Wₗ 是**外积**：δₗ 是输出维向量，aₗ₋₁ 是输入维向量，因此结果形状与 Wₗ 一致。梯度也解释了为什么前向必须保存 aₗ₋₁。",
)

add_heading(doc, "3.4  小批量与矩阵形式", 2)
add_body(
    doc,
    "若一个 batch 有 B 个样本，按行排列：A 为 B×d_in 矩阵，Z = AWᵀ + 1bᵀ，Δ = ∂L/∂Z 为 B×d_out 矩阵，则：",
)
add_equation(doc, "∂L/∂W = ΔᵀA,    ∂L/∂b = Δᵀ1,    ∂L/∂A = ΔW")
add_body(
    doc,
    "如果 L 是 batch 上的平均损失，上述梯度还要除以 B。实际框架通常把 batch 维折叠进矩阵运算，由底层线性代数库高效完成。",
)

add_heading(doc, "3.5  三个容易混淆的点", 2)
add_bullet(doc, "**反向传播 ≠ 梯度下降。**反向传播计算梯度，梯度下降或 Adam 使用梯度更新参数。")
add_bullet(doc, "**梯度是局部线性近似，不是全局因果解释。**梯度大只说明在当前位置损失对该参数敏感，不代表该参数在全局意义上最重要。")
add_bullet(doc, "**自动微分 ≠ 数值差分。**自动微分精确应用链式法则；数值差分受步长 ε 影响，通常仅用于梯度检查。")

# ---------- 4 ----------
add_heading(doc, "常见层的梯度速查", 1, "4")
add_body(
    doc,
    "下表采用列向量、单样本记号。若输入为批量，需对样本维求和或平均。记上游梯度为 g_out = ∂L/∂out。",
)
add_table(
    doc,
    ["层 / 运算", "前向公式", "反向公式"],
    [
        ["仿射层", "z = Wa + b", "g_z = g_out;  g_W = g_z aᵀ;  g_b = g_z;  g_a = Wᵀg_z"],
        ["ReLU", "a = max(0, z)", "g_z = g_a ⊙ 𝟙[z > 0]"],
        ["Sigmoid", "a = σ(z)", "g_z = g_a ⊙ a(1 − a)"],
        ["Tanh", "a = tanh(z)", "g_z = g_a ⊙ (1 − a²)"],
        ["Softmax（单独）", "p = softmax(z)", "g_z = p ⊙ (g_p − Σₖ pₖ g_p[k])"],
        ["Softmax + CE", "L = −ln p_y", "g_z = p − e_y"],
        ["MSE", "L = 1/2‖a − y‖²", "g_a = a − y"],
        ["LayerNorm", "a = γ ⊙ (z − μ)/√(σ² + ε) + β", "反向同时经过 μ、σ² 与 γ 的分支；通常由自动微分实现"],
    ],
    widths_cm=[3.0, 5.6, 7.2],
    font_size=8.8,
    first_col_bold=True,
    caption="表 2  常见层与损失的反向梯度",
)
add_body(
    doc,
    "LayerNorm 的前向依赖同一 token 内的均值和方差，因此反向不能像逐元素激活那样只乘一个局部导数；梯度需要把归一化公式对 μ、σ² 的依赖全部考虑进去。实际实现中通常把这一部分交给框架的自动微分，但理解其依赖结构有助于排查梯度异常。",
)

# ---------- 5 ----------
add_heading(doc, "一个完整的数值例子", 1, "5")
add_body(
    doc,
    "用一个只有两个权重的小网络，把前向、反向和参数更新连起来。为了简洁省略偏置，并使用 ReLU 激活：",
)
add_equation(doc, "h = ReLU(w₁x),    ŷ = w₂h,    L = 1/2(ŷ − y)²")
add_body(doc, "取 x = 1、y = 0，初始参数 w₁ = 2、w₂ = −1，学习率 η = 0.05。")

add_table(
    doc,
    ["步骤", "前向计算", "数值"],
    [
        ["1", "z₁ = w₁x", "2"],
        ["2", "h = ReLU(z₁)", "2"],
        ["3", "ŷ = w₂h", "−2"],
        ["4", "L = 1/2(ŷ − y)²", "2"],
    ],
    widths_cm=[1.6, 8.6, 5.6],
    font_size=9.4,
    align_center_cols={0, 2},
    caption="表 3  前向计算",
)

add_table(
    doc,
    ["反向梯度", "计算", "数值"],
    [
        ["g_ŷ", "∂L/∂ŷ = ŷ − y", "−2"],
        ["g_w₂", "g_ŷ · h", "−4"],
        ["g_h", "g_ŷ · w₂", "2"],
        ["g_z₁", "g_h · 𝟙[z₁ > 0]", "2"],
        ["g_w₁", "g_z₁ · x", "2"],
    ],
    widths_cm=[1.6, 8.6, 5.6],
    font_size=9.4,
    align_center_cols={0, 2},
    caption="表 4  反向传播计算梯度",
)
add_body(doc, "按 SGD 更新：")
add_equation(doc, "w₁ ← 2 − 0.05 × 2 = 1.9,    w₂ ← −1 − 0.05 × (−4) = −0.8")
add_body(
    doc,
    "更新后再次前向：h = 1.9，ŷ = −0.8 × 1.9 = −1.52，L = 1/2 × 1.52² ≈ 1.155，比原来的 2 更小。这个例子展示了梯度如何从损失依次传回 w₂、h、w₁，并由优化器完成实际更新。",
)
add_callout(
    doc,
    "观察",
    "梯度 g_w₂ = −4 为负，因此 w₂ 向增大方向更新，使输出从 −2 向目标 0 靠近；梯度 g_w₁ = 2 为正，因此 w₁ 减小，使隐藏激活 h 的幅度减小。**符号决定了更新方向，大小决定了步长。**",
    fill="FFF8EC",
    accent="B7792E",
)

# ---------- 6 ----------
add_heading(doc, "Transformer 中的反向传播", 1, "6")
add_body(
    doc,
    "Transformer 的反向传播并不需要新的原理：它仍然是链式法则，只是计算图更复杂，包含矩阵乘法、Softmax、残差、LayerNorm 和逐元素激活。下面以 Post-LN 结构为例。",
)

add_heading(doc, "6.1  模块链", 2)
add_body(doc, "一个编码器层可以写成：")
add_equation(doc, "H = LN(X + MultiHeadAttn(X))")
add_equation(doc, "Y = LN(H + FFN(H))")
add_body(
    doc,
    "前向时依次计算 Q/K/V、注意力分数、Softmax、加权求和、输出投影、残差、LayerNorm、FFN。反向时按相反顺序回传；其中残差和加法节点会把梯度分叉并在汇合处相加。",
)

add_heading(doc, "6.2  单头注意力前向", 2)
add_body(doc, "以行向量矩阵表示，X 为 n×d 矩阵：")
add_equation(doc, "Q = XW_Q,    K = XW_K,    V = XW_V")
add_equation(doc, "S = QKᵀ / √d_k,    A = softmax_row(S + M),    O = AV")
add_body(
    doc,
    "其中 A 是 n×n 矩阵，每一行是一个 query 对所有 key 的注意力分布；M 是掩码矩阵（因果 mask 用 −∞ 填充上三角）。O 是 n×d_v 矩阵。",
)

add_heading(doc, "6.3  注意力的反向传播", 2)
add_body(doc, "给定上游梯度 G = ∂L/∂O，反向依次为：")
add_equation(doc, "g_V = AᵀG")
add_equation(doc, "g_A = G Vᵀ")
add_equation(doc, "g_S = A ⊙ (g_A − rowsum(A ⊙ g_A))")
add_equation(doc, "g_Q = (1/√d_k) g_S K,    g_K = (1/√d_k) g_Sᵀ Q")
add_body(doc, "如果 Q、K、V 由输入 X 投影得到，则投影矩阵的梯度为：")
add_equation(doc, "g(W_Q) = Xᵀg_Q,    g(W_K) = Xᵀg_K,    g(W_V) = Xᵀg_V")
add_equation(doc, "g_X = g_QW_Qᵀ + g_KW_Kᵀ + g_VW_Vᵀ")
add_body(
    doc,
    "这里 `rowsum` 表示对 Softmax 所在的那一行求和。该式正是逐行 Softmax 的雅可比矩阵作用于上游梯度后的结果；因为 Softmax 的输出各行耦合，g_S 的每个元素都依赖同一行的全部 g_A。",
)

add_heading(doc, "6.4  多头注意力", 2)
add_body(
    doc,
    "设共有 h 个头。每个头有独立的投影矩阵 W_Q⁽ʰ⁾、W_K⁽ʰ⁾、W_V⁽ʰ⁾，得到输出 O_ₕ；拼接后经过输出投影：",
)
add_equation(doc, "H = Concat(O₁, …, O_h),    Y = HW_O")
add_body(
    doc,
    "反向时：g(W_O) = Hᵀg_Y，g_H = g_Y W_Oᵀ；再把 g_H 按头切分回 g(Oₕ)，每个头按 6.3 计算各自的 g_Q、g_K、g_V 和 g_X，最后把所有头的 g_X 相加。不同头之间不会直接共享 Q/K/V，但最终都汇合到同一个输入 X。",
)

add_heading(doc, "6.5  残差与 LayerNorm", 2)
add_body(
    doc,
    "对 Post-LN 块 U = LN(X + F(X))，若已知 g_U = ∂L/∂U，先把梯度反传过 LayerNorm 得到 g_R = ∂L/∂(X + F(X))，然后：",
)
add_equation(doc, "g_X ← g_X + g_R,    g_F ← g_R")
add_body(
    doc,
    "也就是说，加法节点的梯度会复制到两个分支，而 X 在多条路径汇合时会把贡献相加。残差连接因此提供了一条“梯度高速公路”，即使子层 F 的梯度很小，梯度仍可沿恒等路径直接回传到浅层。",
)
add_body(
    doc,
    "LayerNorm 的反向包括均值、方差和仿射参数三条依赖路径，框架会自动微分；需要关注的是 ε、γ、β 的形状，以及 LayerNorm 通常对每个 token 的特征维做归一化，而不是跨 batch 归一化。",
)

add_heading(doc, "6.6  FFN 的反向传播", 2)
add_body(doc, "使用行向量表示，FFN 为：")
add_equation(doc, "Z = HW₁ + b₁,    A = φ(Z),    F = AW₂ + b₂")
add_body(doc, "给定上游梯度 g_F = ∂L/∂F，反向为：")
add_equation(doc, "g(W₂) = Aᵀg_F,    g(A) = g_FW₂ᵀ")
add_equation(doc, "g_Z = g_A ⊙ φ′(Z)")
add_equation(doc, "g(W₁) = Hᵀg_Z,    g(b₁) = colsum(g_Z),    g(H) = g_ZW₁ᵀ")
add_body(
    doc,
    "φ 通常是 ReLU、GELU 或 SiLU。FFN 对每个 token 独立作用，因此其反向传播本质上是一个逐 token 的两层 MLP 反向传播；Attention 负责 token 之间的信息混合，FFN 负责逐 token 特征的非线性加工。",
)

add_heading(doc, "6.7  输出层、掩码与嵌入", 2)
add_bullet(doc, "**输出层：**logits = YW_out + b_out，若损失为多分类交叉熵，则 ∂L/∂logits = p − y，梯度继续传回 W_out 和 Y。")
add_bullet(doc, "**因果掩码：**被 mask 的注意力位置在 Softmax 后权重为 0，因此对应位置的梯度也为 0；它们不会影响有效位置的反向传播。")
add_bullet(doc, "**词嵌入：**token ID 是整数，本身不接收梯度；梯度流到嵌入矩阵中被当前 batch 选中的行。若多个位置共享同一 token，其梯度会累加。")
add_bullet(doc, "**位置编码：**固定正弦位置编码没有可训练参数，不接收梯度；可学习的位置嵌入则像词嵌入一样接收梯度。")

# ---------- 7 ----------
add_heading(doc, "从梯度到参数更新", 1, "7")
add_body(
    doc,
    "反向传播结束后，每个参数都有了梯度 gₜ = ∇L(θₜ)。接下来由优化器决定如何更新。训练时通常使用小批量训练，用一小批样本估计整体梯度：",
)
add_equation(doc, "gₜ = (1/B) Σᵢ ∇ℓᵢ(θₜ)")

add_heading(doc, "7.1  随机梯度下降 SGD", 2)
add_equation(doc, "θₜ₊₁ = θₜ − η gₜ")
add_body(
    doc,
    "η 是学习率。学习率过大可能导致震荡或发散，过小则收敛慢。mini-batch 梯度是全体样本梯度的有噪声估计，这种噪声在实践中也有助于逃离较差的局部区域。",
)

add_heading(doc, "7.2  动量与 Adam", 2)
add_body(doc, "动量法累积历史梯度，减少狭长曲面上的震荡：")
add_equation(doc, "vₜ = βvₜ₋₁ + gₜ,    θₜ₊₁ = θₜ − ηvₜ")
add_body(doc, "Adam 同时维护梯度的一阶矩和二阶矩：")
add_equation(doc, "mₜ = β₁mₜ₋₁ + (1 − β₁)gₜ")
add_equation(doc, "vₜ = β₂vₜ₋₁ + (1 − β₂)gₜ²")
add_equation(doc, "m̂ₜ = mₜ/(1 − β₁ᵗ),    v̂ₜ = vₜ/(1 − β₂ᵗ)")
add_equation(doc, "θₜ₊₁ = θₜ − η m̂ₜ/(√v̂ₜ + ε)")
add_body(
    doc,
    "Adam 对不同参数自适应缩放步长，通常对 Transformer 的训练更稳定。AdamW 进一步将权重衰减与梯度更新解耦：",
)
add_equation(doc, "θₜ₊₁ = θₜ − η( m̂ₜ/(√v̂ₜ + ε) + λθₜ )")
add_body(
    doc,
    "Transformer 训练中常配合学习率 warmup、余弦或线性衰减，以及梯度裁剪。梯度裁剪先把梯度向量整体缩放：",
)
add_equation(doc, "g ← g · min(1, c / ‖g‖)")
add_body(doc, "其中 c 是最大范数阈值。它不改变梯度方向，只限制更新幅度，主要用于防止梯度爆炸。")

# ---------- 8 ----------
add_heading(doc, "工程实现与排错", 1, "8")
add_body(
    doc,
    "现代框架通过自动微分实现反向传播。理解其执行顺序和常见故障，有助于正确编写训练循环。",
)
add_heading(doc, "8.1  训练循环的核心顺序", 2)
add_code_block(
    doc,
    """for epoch in range(num_epochs):
    model.train()
    for x, y in dataloader:
        optimizer.zero_grad(set_to_none=True)
        logits = model(x)
        loss = criterion(logits, y)
        loss.backward()
        clip_grad_norm_(model.parameters(), max_norm=1.0)
        optimizer.step()""",
    title="PyTorch 风格训练循环",
)
add_bullet(doc, "**先清零：**梯度默认会累加；不清零会把上一步的梯度混入当前步。")
add_bullet(doc, "**再反向：**`loss.backward()` 沿计算图反向计算并写入每个参数的 `.grad`。")
add_bullet(doc, "**再裁剪：**在 `step()` 之前对梯度范数做全局裁剪。")
add_bullet(doc, "**最后更新：**优化器读取 `.grad` 并修改参数；更新后梯度仍保留，直到下一次清零。")

add_heading(doc, "8.2  梯度检查", 2)
add_body(
    doc,
    "解析梯度（反向传播）应与数值梯度一致。对参数 θᵢ 做中心差分：",
)
add_equation(doc, "gᵢ(num) = [L(θ + εeᵢ) − L(θ − εeᵢ)] / (2ε)")
add_body(
    doc,
    "常用相对误差 ‖gᵢ(num) − gᵢ‖ / max(1, ‖gᵢ(num)‖, ‖gᵢ‖) 来判断。检查时应使用双精度、小网络、确定性前向，并避免 ReLU 在 0 点附近不可导的情况；ε 通常取 1e−5 到 1e−7 之间。",
)

add_heading(doc, "8.3  常见故障与排查", 2)
add_table(
    doc,
    ["现象", "可能原因", "处理思路"],
    [
        ["梯度范数持续接近 0", "深层连乘导致消失；Sigmoid 饱和；掩码或图被断开", "检查 mask、requires_grad；使用残差/LayerNorm；改用 ReLU/GELU；检查初始化"],
        ["梯度范数突然爆炸", "学习率过大；数值不稳定；深层网络", "降低学习率；梯度裁剪；warmup；检查输入与损失数值范围"],
        ["损失变成 NaN / Inf", "FP16 溢出；学习率过大；log(0)", "使用混合精度 loss scaling；用 log_softmax；跳过非有限梯度的更新"],
        ["部分参数没有梯度", "参数未使用；计算图被 detach；被冻结", "检查 `.grad is None`；检查 forward 是否使用该参数；确认冻结策略"],
        ["显存随步数增长", "保留计算图；缓存未释放", "在推理/验证时关闭梯度；不要累积带图张量；必要时使用梯度检查点"],
        ["验证集效果变差", "过拟合；学习率不当；正则化不足", "早停；weight decay；数据增强；调参并监控训练/验证曲线"],
    ],
    widths_cm=[3.2, 6.0, 6.6],
    font_size=8.6,
    first_col_bold=True,
    caption="表 5  训练中常见的梯度与数值问题",
)

add_heading(doc, "8.4  混合精度与显存", 2)
add_body(
    doc,
    "混合精度训练通常用 FP16 或 BF16 进行计算，但保留 FP32 主权重。由于 FP16 的动态范围较小，梯度可能下溢，需要 loss scaling：把损失放大，反向得到放大后的梯度，反缩放后再裁剪和更新。如果某一步出现 Inf/NaN，应跳过该步并减小 scale。",
)
add_body(
    doc,
    "训练显存的主要组成是：参数、梯度、优化器状态和保存的激活。Adam 会为每个参数保留一阶矩和二阶矩，因此优化器状态可能占用可观显存。梯度检查点、减小 batch、序列并行和参数分片等方法可以缓解。",
)

# ---------- 9 ----------
add_heading(doc, "总结与自检清单", 1, "9")
add_callout(
    doc,
    "一条主线",
    "**前向传播**建立计算图并保存激活 → **误差函数**把预测变成标量 → **反向传播**按 VJP 逆序计算所有梯度 → **优化器**沿负梯度方向更新参数 → 重复。",
    fill=LIGHT_BLUE,
)
add_body(doc, "如果能够独立回答下面这些问题，就说明反向传播的核心已经掌握：", first_line_indent=False)
add_bullet(doc, "为什么说反向传播是反向模式自动微分，而不是数值差分？")
add_bullet(doc, "误差项 δₗ 的递推公式是怎么由链式法则得到的？")
add_bullet(doc, "为什么 ∂L/∂Wₗ = δₗaₗ₋₁ᵀ，而 ∂L/∂aₗ₋₁ = Wₗᵀδₗ？")
add_bullet(doc, "Softmax 与交叉熵组合后，为什么梯度简化为 p − y？")
add_bullet(doc, "Attention 中 g_S、g_Q、g_K、g_V 分别如何计算？")
add_bullet(doc, "残差连接为什么能改善梯度传播？加法节点如何反向？")
add_bullet(doc, "LayerNorm 的反向为什么比 ReLU 复杂？")
add_bullet(doc, "梯度消失、梯度爆炸、NaN 和显存增长分别如何排查？")

add_heading(doc, "公式速查", 2)
add_table(
    doc,
    ["主题", "公式"],
    [
        ["链式法则", "∂L/∂x = J_g(x)ᵀ ∂L/∂y"],
        ["误差项递推", "δₗ = (Wₗ₊₁ᵀδₗ₊₁) ⊙ σₗ′(zₗ)"],
        ["线性层梯度", "g_W = g_z aᵀ,  g_b = g_z,  g_a = Wᵀg_z"],
        ["Softmax + CE", "g_z = p − y"],
        ["Attention 输出梯度", "g_V = AᵀG,  g_A = GVᵀ"],
        ["Softmax 反向", "g_S = A ⊙ (g_A − rowsum(A ⊙ g_A))"],
        ["Attention 投影梯度", "g_Q = (1/√d_k)g_SK,  g_K = (1/√d_k)g_SᵀQ"],
        ["SGD 更新", "θ ← θ − ηg"],
        ["Adam 更新", "θ ← θ − η m̂/(√v̂ + ε)"],
    ],
    widths_cm=[4.4, 11.5],
    font_size=9.0,
    first_col_bold=True,
)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(16)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("参考阅读")
set_run_font(r, HEAD_LATIN, HEAD_EA, 10, BLUE, bold=True)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("Goodfellow, Bengio & Courville, Deep Learning, 2016；Vaswani et al., Attention Is All You Need, 2017；PyTorch Autograd 官方文档。")
set_run_font(r, BODY_LATIN, BODY_EA, 8.8, MUTED)

# 保存
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "反向传播算法总结.docx")
doc.save(out_path)
print(f"Saved: {out_path}")
