# -*- coding: utf-8 -*-
"""生成《交叉注意力机制总结》Word 文档。"""

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_style import (
    NAVY, BLUE, MID_BLUE, LIGHT_BLUE, PALE_BLUE, BORDER, TEXT, MUTED, WHITE,
    BODY_EA, HEAD_EA, BODY_LATIN, HEAD_LATIN, MATH, CODE,
    set_run_font, style_font, set_paragraph_border, add_paragraph_shading,
    add_body, add_bullet, add_heading, add_equation, add_caption, add_callout,
    add_code_block, add_table, add_page_number_field,
)


def add_flow_strip_cross(doc):
    steps = [
        ("① 源序列编码", "Encoder 双向自注意力\n得到 memory"),
        ("② 记忆投影", "每层独立投影\nK = YW_K, V = YW_V"),
        ("③ 目标查询", "Decoder 前缀表示\n产生 Q"),
        ("④ 对齐加权", "softmax(QKᵀ/√d_k)\n读取 V"),
        ("⑤ 融合输出", "残差 + FFN\n继续解码"),
    ]
    table = doc.add_table(rows=1, cols=9)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table.autofit = False
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    from docx_style import set_table_no_borders, set_cell_shading, set_cell_margins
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

header = section.header
hp = header.paragraphs[0]
hp.text = ""
hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.2), WD_TAB_ALIGNMENT.RIGHT)
r1 = hp.add_run("交叉注意力机制总结")
set_run_font(r1, HEAD_LATIN, HEAD_EA, 8.5, MUTED)
r2 = hp.add_run("\t\t深度学习 · 算法笔记")
set_run_font(r2, HEAD_LATIN, HEAD_EA, 8.5, MUTED)
set_paragraph_border(hp, "D9E2EC", sz=4, space=3)

footer = section.footer
fp = footer.paragraphs[0]
fp.text = ""
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("— ")
set_run_font(r, BODY_LATIN, BODY_EA, 8.5, MUTED)
add_page_number_field(fp)
r = fp.add_run(" —")
set_run_font(r, BODY_LATIN, BODY_EA, 8.5, MUTED)

doc.core_properties.title = "交叉注意力机制总结"
doc.core_properties.subject = "交叉注意力、Q/K/V、Encoder-Decoder、掩码与推理"
doc.core_properties.author = "深度学习学习笔记"
doc.core_properties.keywords = "交叉注意力, Cross-Attention, Transformer, Q/K/V, 深度学习"

# ---------- 封面 ----------
bar = doc.add_paragraph()
add_paragraph_shading(bar, NAVY, font_size=2, exact_line=5)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(76)
p.paragraph_format.space_after = Pt(6)
r = p.add_run("DEEP LEARNING NOTES  /  02")
set_run_font(r, HEAD_LATIN, HEAD_LATIN, 10, "6B7F96", bold=True)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("交叉注意力机制")
set_run_font(r, HEAD_LATIN, HEAD_EA, 38, NAVY, bold=True)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2)
p.paragraph_format.space_after = Pt(14)
r = p.add_run("从 Q/K/V 来源到 Encoder-Decoder 对齐")
set_run_font(r, HEAD_LATIN, HEAD_EA, 16, MID_BLUE)

line = doc.add_paragraph()
line.paragraph_format.space_before = Pt(0)
line.paragraph_format.space_after = Pt(18)
r = line.add_run(" ")
set_run_font(r, "Calibri", "Calibri", 2, BLUE)
set_paragraph_border(line, "2F6B9A", sz=18, space=0)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(36)
r = p.add_run("Q 查询  ·  K/V 记忆  ·  对齐权重  ·  条件生成")
set_run_font(r, HEAD_LATIN, HEAD_EA, 10.5, MUTED)

add_callout(
    doc,
    "内容摘要",
    "本文系统梳理交叉注意力：从自注意力与交叉注意力的区别出发，给出单头与多头公式、张量形状、参数量与计算复杂度；定位它在解码器中的位置，解释 padding mask 与因果掩码的边界；再串起 shift right、teacher forcing 与自回归推理，配以形状示例、PyTorch 实现、MQA/GQA 与门控交叉注意力等变体，以及翻译、语音、扩散模型和多模态中的应用。",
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

# ---------- 0 核心速览 ----------
add_heading(doc, "核心速览", 1, "0")
add_body(
    doc,
    "交叉注意力（Cross-Attention）回答一个很具体的问题：**目标序列在当前位置，应该从源序列的哪些位置读取多少信息？** 它的计算方式和缩放点积注意力完全相同，区别只在张量来源——Query 来自目标侧，Key 和 Value 来自另一侧表示的 memory。",
)
add_callout(
    doc,
    "一句话定义",
    "交叉注意力是 Query 与 Key/Value 来源于不同序列的注意力：用目标侧的每个位置去查询源侧的全部位置，按相似度加权求和源侧表示；**输出长度由 Query 侧决定**。",
)
add_flow_strip_cross(doc)
add_body(doc, "单头形式可以先记成三行：", first_line_indent=False)
add_equation(doc, "Q = XW_Q,      K = YW_K,      V = YW_V")
add_equation(doc, "CrossAttn(X, Y) = softmax( QKᵀ / √d_k ) · V")
add_body(doc, "实际模型使用多头形式：")
add_equation(doc, "head_i = Attention( XW_i^Q,  YW_i^K,  YW_i^V )")
add_equation(doc, "CrossAttn(X, Y) = Concat(head_1, …, head_h) W_O")
add_heading(doc, "阅读地图", 2)
add_table(
    doc,
    ["章节", "回答的问题"],
    [
        ["1. 从自注意力到交叉注意力", "两种注意力差在哪，为什么需要交叉注意力"],
        ["2. 数学与形状", "单头/多头公式、张量维度、参数量与计算复杂度"],
        ["3. 架构位置", "解码器层中放在哪，Q/K/V 分别来自哪里"],
        ["4. 掩码", "为什么不需要因果掩码，padding 如何处理"],
        ["5–6. 训练、推理与例子", "shift right 如何参与，输出概率如何产生，形状如何变化"],
        ["7. 代码", "PyTorch 手写实现与 nn.MultiheadAttention 用法"],
        ["8–9. 变体与应用", "MQA/GQA、门控交叉注意力、FiD、扩散模型与多模态应用"],
        ["10–11. 自检与速查", "常见误区、自检问题、公式汇总"],
    ],
    widths_cm=[5.2, 10.6],
    font_size=9.2,
    first_col_bold=True,
    caption="表 1  本文阅读地图",
)

# ---------- 1 ----------
add_heading(doc, "从自注意力到交叉注意力", 1, "1")
add_heading(doc, "1.1  注意力的统一视角", 2)
add_body(
    doc,
    "注意力可以看成一个“软检索”过程：Query 表示当前位置想找什么；Key 是每个可被读取位置的索引特征；Value 是该位置真正携带的信息。先用 Query 与所有 Key 计算相似度并归一化成权重，再对 Value 加权求和。缩放点积注意力用点积衡量相似度，并除以 √d_k：维度变大时点积的方差随之变大，若不缩放，Softmax 容易进入饱和区，梯度变小。",
)
add_heading(doc, "1.2  自注意力与交叉注意力的区别", 2)
add_table(
    doc,
    ["对比项", "Self-Attention", "Cross-Attention"],
    [
        ["Q 来源", "本序列隐藏状态 X", "目标侧隐藏状态 X"],
        ["K、V 来源", "同一序列 X", "另一序列的表示 Y（memory）"],
        ["序列间关系", "同一序列内部建模", "在两个不同表示之间建立对齐"],
        ["输出长度", "等于输入长度 T", "等于 Query 长度 T_q"],
        ["Q/K/V 投影", "同一侧、同一组", "分属两侧，互不共享"],
        ["掩码需求", "编码器双向；解码器需因果掩码", "不需要因果掩码，只需 key padding mask"],
        ["本质", "序列内部关系", "条件信息注入 / 跨序列检索"],
    ],
    widths_cm=[2.7, 5.8, 7.3],
    font_size=9.0,
    first_col_bold=True,
    caption="表 2  自注意力与交叉注意力对比",
)
add_body(
    doc,
    "注意：Q、K、V 的来源不同，并不意味着使用不同的注意力计算公式。公式完全一样，只是输入张量不同。“Cross”描述的是两路输入的来源关系，不是新发明了一个注意力算子。",
)
add_heading(doc, "1.3  为什么要用交叉注意力", 2)
add_bullet(doc, "**直接建模跨序列对齐**：目标序列任意位置都可以直接读取源序列任意位置，无需按步传递；Transformer 把它做成可并行、可多头的标准模块。")
add_bullet(doc, "**突破固定长度瓶颈**：RNN Encoder-Decoder 必须把整个源句压进最后一个隐藏状态；交叉注意力让解码器每一步都能查看完整的源侧 memory。")
add_bullet(doc, "**可解释的中间产物**：注意力权重矩阵大小为 T_q × T_kv，能展示目标位置在源序列上的分布；但它只能作为近似指示，不能当作严格因果解释。")
add_bullet(doc, "**多模态与条件生成的天然接口**：文本、图像、音频、检索文档等不同模态都可以编码成 memory 序列，交给目标序列通过 Query 读取。")

# ---------- 2 ----------
add_heading(doc, "数学定义与张量形状", 1, "2")
add_heading(doc, "2.1  单头形式", 2)
add_body(doc, "设目标侧表示为 X ∈ ℝ^(B×T_q×d_model)，源侧 memory 为 Y ∈ ℝ^(B×T_kv×d_model)。")
add_equation(doc, "Q = XW_Q,   K = YW_K,   V = YW_V")
add_body(doc, "其中 W_Q、W_K、W_V ∈ ℝ^(d_model×d_k)。注意力分数、权重与输出为：")
add_equation(doc, "S = QKᵀ / √d_k  ∈ ℝ^(B×T_q×T_kv)")
add_equation(doc, "A = softmax(S)  ∈ ℝ^(B×T_q×T_kv)")
add_equation(doc, "O = AV  ∈ ℝ^(B×T_q×d_k)")
add_body(doc, "权重 A 的每一行对应一个 Query 位置，对 T_kv 个 Key 求和为 1；输出的 T_q 行是 V 的加权和组合。")
add_heading(doc, "2.2  多头形式", 2)
add_body(doc, "把 d_model 分成 h 个头，每头 d_k = d_v = d_model / h：")
add_equation(doc, "Q_i = XW_i^Q,   K_i = YW_i^K,   V_i = YW_i^V,   i = 1, …, h")
add_equation(doc, "head_i = softmax( Q_iK_iᵀ / √d_k ) V_i")
add_equation(doc, "O = Concat(head_1, …, head_h) W_O")
add_body(doc, "不同头使用各自独立的投影，相当于在多个表示子空间里分别计算“Query 如何读取 memory”。W_O 把拼接结果映回模型维度。实现中常把 h 个头合并成一个大矩阵乘法，再 reshape 成 [B, h, T, d_k]。")
add_heading(doc, "2.3  常用张量形状", 2)
add_table(
    doc,
    ["张量", "形状", "说明"],
    [
        ["x（目标侧）", "[B, T_q, d_model]", "解码器当前表示"],
        ["memory（源侧）", "[B, T_kv, d_enc]", "编码器输出，通常 d_enc = d_model"],
        ["q", "[B, h, T_q, d_k]", "由 x 线性投影后分头"],
        ["k、v", "[B, h, T_kv, d_k]", "由 memory 线性投影后分头"],
        ["scores", "[B, h, T_q, T_kv]", "Q 与 K 的缩放点积"],
        ["attn", "[B, h, T_q, T_kv]", "对 Key 维度做 softmax"],
        ["头输出", "[B, h, T_q, d_k]", "attn @ v"],
        ["最终输出", "[B, T_q, d_model]", "拼头并经过 W_O"],
    ],
    widths_cm=[3.3, 4.6, 7.9],
    font_size=8.9,
    first_col_bold=True,
    caption="表 3  交叉注意力中的张量形状",
    align_center_cols={0, 1},
)
add_heading(doc, "2.4  参数量与计算量", 2)
add_bullet(doc, "**参数量**（忽略偏置）：W_Q、W_K、W_V、W_O 各 d_model²，共约 4 d_model²。")
add_bullet(doc, "**分数计算**：O(T_q T_kv d_model)，再乘批量大小与常数因子（QK、AV、投影等）。")
add_bullet(doc, "**注意力矩阵显存**：O(BhT_qT_kv)。")
add_bullet(doc, "与自注意力对比：若 T_q = T_kv = T，自注意力是 O(T²d)；交叉注意力的开销取决于目标长度与源长度的乘积。长源序列会增大每个解码步的交叉注意力成本，这也是长上下文模型关心交叉注意力效率的原因之一。")
add_body(doc, "当编码器与解码器的 d_model 不同（例如小编码器接大解码器）时，W_K、W_V 的输入维度取编码器维度，输出维度取解码器注意力头所需维度，Q 仍从解码器侧投影。")

# ---------- 3 ----------
add_heading(doc, "在 Transformer 架构中的位置", 1, "3")
add_heading(doc, "3.1  Encoder-Decoder 结构中的位置", 2)
add_body(doc, "原始 Transformer 的每个解码器层包含三个子层：", first_line_indent=False)
add_code_block(
    doc,
    "Decoder Layer l\n"
    "├── 1. Masked Self-Attention   Q=K=V=上一子层输出（只看前缀）\n"
    "├── 2. Cross-Attention         Q=解码表示, K=V=Encoder memory\n"
    "└── 3. Feed-Forward Network",
    title="解码器层结构",
)
add_body(
    doc,
    "每个子层外面都有残差连接和 LayerNorm。原始论文采用 **Post-LN**（先子层、再相加、再 LayerNorm）：",
)
add_equation(doc, "x′ = LN( x + MaskedSelfAttn(x) )")
add_equation(doc, "x″ = LN( x′ + CrossAttn(x′, memory) )")
add_equation(doc, "x_out = LN( x″ + FFN(x″) )")
add_body(
    doc,
    "现代大模型更多使用 **Pre-LN**，即先归一化再进入子层，最后相加：",
)
add_equation(doc, "x′ = x + CrossAttn( LN(x), memory )")
add_body(
    doc,
    "Pre-LN 在深层训练中通常更稳定，梯度回传路径更短；代价是最后需要额外做一次最终的 LayerNorm。",
)
add_heading(doc, "3.2  Q、K、V 的真正来源", 2)
add_bullet(doc, "**Encoder**：读取源序列（加源侧位置编码），经若干层双向自注意力、FFN 得到最后一层输出，通常称为 memory、encoder_hidden_states 或 encoder_output。")
add_bullet(doc, "**Decoder 的 Q**：来自解码器该层交叉注意力子层之前的隐藏状态（Post-LN 中通常是上一子层的归一化输出），包含目标前缀的信息。")
add_bullet(doc, "**Decoder 的 K、V**：来自同一个 memory，但由每个解码器层各自独立的 W_K^(l)、W_V^(l) 投影得到。不同层对源序列的“读法”不同，读取的却是同一份编码器输出。")
add_bullet(doc, "**共享 memory**：解码器逐层堆叠时不会重新编码源序列；计算图上是同一份 memory 被多次复用。")
add_body(doc, "“Q 来自解码器、K/V 来自编码器”是核心记忆点。若把这两者对调，就不再是标准的交叉注意力。")
add_heading(doc, "3.3  训练与推理中的 Q 长度", 2)
add_bullet(doc, "**训练**：teacher forcing 下，目标前缀整句并行送入解码器，Q 的长度为 T_dec；交叉注意力一次性算出 [B, h, T_dec, T_src] 的权重矩阵。")
add_bullet(doc, "**推理**：从起始符 <bos> 开始逐步生成；第 t 步解码器前缀长度是 t。使用 KV 缓存时，自注意力只需计算新 token 的 Q/K/V；而交叉注意力中 K/V 来自固定的 memory，可以只投影一次并缓存，每步只需用当前 token 的 Q 去查缓存的 K/V。若实现不做缓存，则每步对当前前缀重新计算交叉注意力，Q 长度等于前缀长度。")
add_heading(doc, "3.4  与 Decoder-only 的对比", 2)
add_bullet(doc, "**Encoder-Decoder**：源序列由编码器双向编码成 memory，解码器用交叉注意力读取。适合翻译、语音识别等“固定输入 → 条件生成”的任务。")
add_bullet(doc, "**Decoder-only**：没有单独的编码器；源文本（prompt）直接和生成内容放在同一条序列里，由因果自注意力保证生成时能看到前面所有内容。它用“前缀”实现了类似编码器加交叉注意力的作用，但省去了显式的交叉注意力子层。")
add_bullet(doc, "两者并非互斥：一些模型在同一套 Transformer 中同时存在 self-attention、cross-attention 和前缀拼接，多模态模型尤其常见。")

# ---------- 4 ----------
add_heading(doc, "掩码与边界条件", 1, "4")
add_heading(doc, "4.1  交叉注意力不需要因果掩码", 2)
add_body(
    doc,
    "因果掩码的目的是防止自回归生成时当前位置看到未来 token，但交叉注意力读取的 memory 来自源序列——它在编码阶段已经完整给出，没有解码过程的时间顺序：生成第 1 个目标词时应能看到完整源句，生成后续词时也能看到完整源句。因此交叉注意力不需要 causal mask，只需要处理源侧的 padding。",
)
add_body(
    doc,
    "如果出于特殊设计（例如在线流式读取逐步增长的 memory），可以给 memory 加“只能看到已到达位置”的掩码，这属于任务特定的设计，而不是标准交叉注意力的需求。",
)
add_heading(doc, "4.2  Key 侧的 Padding 掩码", 2)
add_body(
    doc,
    "源序列通常被补齐到批内最大长度。设 key_padding_mask 形状为 [B, T_kv]，其中 True 表示该位置是 padding。在 softmax 之前，把这些 Key 对应的分数设为 −∞（有效分数为有限值时可用 −1e9）：",
)
add_equation(doc, "S_(b,h,i,j) ← −∞   若第 b 个样本的第 j 个 Key 是 padding")
add_body(
    doc,
    "这样权重在该位置变为 0，padding 的 Value 不会参与加权求和。实际广播时，把 [B, T_kv] 扩展成 [B, 1, 1, T_kv] 后加到 [B, h, T_q, T_kv] 的分数矩阵上；mask 在 Query 维和头维都广播。",
)
add_heading(doc, "4.3  反向掩码约定", 2)
add_body(doc, "不同框架对 mask 的 True/False 语义相反：")
add_bullet(doc, "PyTorch nn.MultiheadAttention 的 key_padding_mask：**True 表示需要屏蔽**的位置；")
add_bullet(doc, "PyTorch 的 attn_mask（浮点或布尔）：布尔 True 通常表示不允许注意；浮点 mask 直接加到分数上（0 或 −∞）；")
add_bullet(doc, "Hugging Face 模型常用 attention_mask：**1 表示有效 token**，内部再转换成 additive mask；")
add_bullet(doc, "T5 则常用 −inf 的偏置矩阵。")
add_body(
    doc,
    "重实现或更换框架时，掩码符号写反是一个常见 bug：模型可能仍能训练，但注意力会均匀分配到 padding 上，推理效果和长序列表现会明显异常。",
)
add_heading(doc, "4.4  全被掩码的行", 2)
add_body(
    doc,
    "如果一个 Query 位置对应的所有 Key 都被屏蔽，Softmax 会收到整行 −∞，结果是 NaN。实践中需保证每个样本至少有一个有效 Key，或者将全屏蔽行的 softmax 结果显式置零。批次内样本长度不同但每句至少有一个真实 token 时通常安全；空序列要提前处理。",
)
add_heading(doc, "4.5  其他边界", 2)
add_bullet(doc, "**Query 侧 padding**：交叉注意力的输出在 padding Query 位置也会有值，但后续损失通常会忽略这些位置；可另加 tgt_key_padding_mask。")
add_bullet(doc, "**源序列特殊符**：源侧的 <eos>、分隔符等是否被 mask 取决于任务和实现，不属于通用规则。")
add_bullet(doc, "**attention dropout**：训练时可对 softmax 后的权重做 dropout，推理时关闭。")
add_bullet(doc, "**数值类型**：FP16/BF16 下 −inf 和 −1e9 的处理不同，尽量与模型 dtype 匹配。")
add_bullet(doc, "**位置编码**：目标序列位置由 Query 携带；memory 的 K 是否带位置编码由模型设计决定（T5 只在自注意力使用相对位置偏置，交叉注意力不加）。")

# ---------- 5 ----------
add_heading(doc, "训练与推理", 1, "5")
add_heading(doc, "5.1  训练：Teacher Forcing 与 shift right", 2)
add_body(doc, "以目标序列 y = [<bos>, y1, …, ym, <eos>] 为例：", first_line_indent=False)
add_code_block(
    doc,
    "decoder 输入（右移）:  <bos>   y1    y2   ...   ym\n"
    "预测目标 / 标签:        y1    y2    y3   ...  <eos>",
    title="右移一位构造解码器输入",
)
add_bullet(doc, "decoder_input_ids 是目标序列右移一位后、前面补 <bos> 的结果；")
add_bullet(doc, "网络在解码器每个位置输出隐藏状态，经过 Linear 和 Softmax 得到词表分布；")
add_bullet(doc, "每个位置的 Q 来自它前面的真实目标前缀，交叉注意力让这个前缀去查询源侧 memory；")
add_bullet(doc, "损失是交叉熵，通常只计算非 padding 的目标位置。")
add_body(doc, "训练流程可概括为：", first_line_indent=False)
add_code_block(
    doc,
    "memory = Encoder(src_ids)                 # [B, T_src, d]\n"
    "dec_in = shift_right(tgt_ids)             # [B, T_tgt]\n"
    "hidden = Decoder(dec_in, memory)          # [B, T_tgt, d]\n"
    "logits = LMHead(hidden)                   # [B, T_tgt, V]\n"
    "loss   = CrossEntropy(logits[:, :-1], tgt_ids[:, 1:])",
    title="训练前向与损失",
)
add_body(
    doc,
    "**关键点**：训练时所有位置可以并行计算；交叉注意力的 Q 是整段目标前缀的隐藏状态；不需要逐步生成，因为 teacher forcing 提供了真实的历史 token。",
)
add_heading(doc, "5.2  推理：逐步生成", 2)
add_body(doc, "推理时不再有完整的真实目标，只能自回归：", first_line_indent=False)
add_code_block(
    doc,
    "tokens = [<bos>]\n"
    "memory = Encoder(src_ids)                  # 只需算一次\n"
    "for step in range(max_len):\n"
    "    hidden = Decoder(tokens, memory)       # 可带 KV cache 增量计算\n"
    "    probs  = softmax(LMHead(hidden[:, -1])) # output probabilities\n"
    "    nxt    = argmax / sample / beam(probs)\n"
    "    tokens.append(nxt)\n"
    "    if nxt == <eos>:\n"
    "        break",
    title="自回归推理",
)
add_bullet(doc, "第 1 步的 Q 来自 <bos>，预测 y1；第 2 步的 Q 来自 <bos>, y1，预测 y2；依此类推。")
add_bullet(doc, "交叉注意力的 K/V 始终来自同一份 memory，因此在每个解码器层可以只投影一次并缓存。")
add_bullet(doc, "自注意力需要缓存已生成 token 的 K/V，新 token 只计算自己的 Q/K/V 并追加到缓存。")
add_bullet(doc, "最终输出由最后一个位置的 logits 经 softmax 得到的 output probabilities 采样。")
add_heading(doc, "5.3  训练与推理的差异", 2)
add_table(
    doc,
    ["项目", "训练", "推理"],
    [
        ["解码器输入", "真实目标右移（teacher forcing）", "<bos> + 已生成 token"],
        ["计算方式", "整段并行", "逐步自回归"],
        ["Q 长度", "目标序列长度", "当前前缀长度（有缓存时只需当前 token 的 Q）"],
        ["K/V 来源", "同一批样本的 memory", "缓存的 encoder memory 投影"],
        ["输出", "每个位置的词表分布，算 loss", "只取最后位置的概率用于采样"],
        ["误差累积", "不受模型自身历史错误影响", "前面生成的错误会进入后续前缀（曝光偏差）"],
    ],
    widths_cm=[2.4, 6.3, 7.1],
    font_size=8.8,
    first_col_bold=True,
    caption="表 4  训练与推理阶段的交叉注意力",
)
add_body(
    doc,
    "交叉注意力本身不引入随机性，随机性来自采样策略（temperature、top-k、top-p），以及训练中的 dropout 在推理时关闭。",
)
add_heading(doc, "5.4  一个对齐直觉", 2)
add_body(doc, "翻译时模型学到的交叉注意力权重（示意）：")
add_table(
    doc,
    ["解码位置", "我", "爱", "你"],
    [
        ["I", "**0.82**", "0.10", "0.08"],
        ["love", "0.12", "**0.78**", "0.10"],
        ["you", "0.07", "0.10", "**0.83**"],
    ],
    widths_cm=[3.2, 4.2, 4.2, 4.2],
    font_size=9.4,
    first_col_bold=True,
    caption="表 5  交叉注意力权重（示意）",
    align_center_cols={0, 1, 2, 3},
)
add_body(
    doc,
    "训练中没有显式的词对齐监督，权重是在端到端损失下自动学出的。这不是说权重矩阵就是严格的对齐标注，但通常能够反映大致的对应关系。",
)

# ---------- 6 ----------
add_heading(doc, "一个完整的小例子", 1, "6")
add_body(
    doc,
    "设 batch size B = 1，源序列长度 T_src = 3，目标序列（含 <bos>）长度 T_tgt = 4，d_model = 8，头数 h = 2，则 d_k = 4。",
)
add_heading(doc, "6.1  源侧", 2)
add_code_block(
    doc,
    "src_ids:              [1, 3]\n"
    "输入 Embedding + 位置: [1, 3, 8]\n"
    "Encoder 输出 memory:   [1, 3, 8]\n"
    "每层交叉注意力的 K/V 投影:  K, V: [1, 2, 3, 4]",
    title="编码器侧形状",
)
add_heading(doc, "6.2  解码器训练时", 2)
add_code_block(
    doc,
    "tgt_ids:            [<bos>, y1, y2, <eos>]        # 标签\n"
    "decoder 输入:        [<bos>, y1, y2]              # 右移，长度 3\n"
    "decoder hidden:      [1, 3, 8]\n"
    "decoder 自注意力:     Q, K, V: [1, 2, 3, 4]，加因果 mask\n"
    "decoder 交叉注意力:   Q:       [1, 2, 3, 4]\n"
    "                      K, V:    [1, 2, 3, 4]（来自 memory）\n"
    "                      scores:  [1, 2, 3, 3]\n"
    "                      attn:    [1, 2, 3, 3]\n"
    "                      输出:    [1, 3, 8]\n"
    "logits:              [1, 3, V_word]\n"
    "loss:                对 [y1, y2, <eos>] 三个位置计算交叉熵",
    title="解码器侧形状",
)
add_body(
    doc,
    "注意 decoder 输入长度比标签少一个 token，标签中是 <eos> 的位置对应 decoder 最后一个位置。",
)
add_heading(doc, "6.3  对应的公式", 2)
add_equation(doc, "Q_t = X_(t−1) W_Q,    K = YW_K,    V = YW_V")
add_equation(doc, "A_t = softmax( Q_t Kᵀ / √d_k ),    O_t = A_t V")
add_body(
    doc,
    "其中 X_(t−1) 是第 t 个解码位置的隐藏状态，Y 是整个源序列的 memory。O_t 汇总源侧信息后，与 Q 残差相加，再进入 FFN 和输出头。",
)

# ---------- 7 ----------
add_heading(doc, "代码实现", 1, "7")
add_heading(doc, "7.1  PyTorch 手写实现", 2)
add_code_block(
    doc,
    "import math\n"
    "import torch\n"
    "import torch.nn as nn\n"
    "\n"
    "class CrossAttention(nn.Module):\n"
    "    def __init__(self, d_model=512, n_heads=8, dropout=0.0):\n"
    "        super().__init__()\n"
    "        assert d_model % n_heads == 0\n"
    "        self.h = n_heads\n"
    "        self.dk = d_model // n_heads\n"
    "        self.q_proj = nn.Linear(d_model, d_model)\n"
    "        self.k_proj = nn.Linear(d_model, d_model)\n"
    "        self.v_proj = nn.Linear(d_model, d_model)\n"
    "        self.o_proj = nn.Linear(d_model, d_model)\n"
    "        self.dropout = nn.Dropout(dropout)\n"
    "\n"
    "    def forward(self, x, memory, key_padding_mask=None):\n"
    "        B, Tq, _ = x.shape\n"
    "        Tkv = memory.size(1)\n"
    "\n"
    "        q = self.q_proj(x).view(B, Tq, self.h, self.dk).transpose(1, 2)\n"
    "        k = self.k_proj(memory).view(B, Tkv, self.h, self.dk).transpose(1, 2)\n"
    "        v = self.v_proj(memory).view(B, Tkv, self.h, self.dk).transpose(1, 2)\n"
    "\n"
    "        scores = q @ k.transpose(-2, -1) / math.sqrt(self.dk)  # [B,h,Tq,Tkv]\n"
    "        if key_padding_mask is not None:\n"
    "            scores = scores.masked_fill(\n"
    "                key_padding_mask[:, None, None, :], float(\"-inf\")\n"
    "            )\n"
    "        attn = scores.softmax(dim=-1)\n"
    "        attn = self.dropout(attn)\n"
    "\n"
    "        out = attn @ v                                         # [B,h,Tq,dk]\n"
    "        out = out.transpose(1, 2).contiguous().view(B, Tq, -1)\n"
    "        return self.o_proj(out), attn",
    title="手写 CrossAttention",
)
add_bullet(doc, "Q 用 x 投影，K/V 用 memory 投影；")
add_bullet(doc, "softmax 在最后一维（Key 所在维度）进行；")
add_bullet(doc, "key_padding_mask 的形状是 [B, T_kv]，经 [:, None, None, :] 广播到 [B, 1, 1, T_kv]；")
add_bullet(doc, "输出形状是 [B, T_q, d_model]，长度跟随 Query；")
add_bullet(doc, "返回的 attn 形状为 [B, h, T_q, T_kv]，可用于可视化。")
add_heading(doc, "7.2  使用 nn.MultiheadAttention", 2)
add_code_block(
    doc,
    "mha = nn.MultiheadAttention(embed_dim=512, num_heads=8, batch_first=True)\n"
    "out, attn_w = mha(\n"
    "    query=dec_hidden,          # [B, Tq, 512]\n"
    "    key=memory,                # [B, Tkv, 512]\n"
    "    value=memory,              # [B, Tkv, 512]\n"
    "    key_padding_mask=src_pad,  # [B, Tkv]，True 表示 padding\n"
    ")",
    title="库函数调用",
)
add_body(
    doc,
    "nn.MultiheadAttention 本身不区分“自”还是“交叉”，是自注意力还是交叉注意力完全取决于 query 与 key/value 是否来自同一序列。",
)
add_heading(doc, "7.3  在解码器层中使用", 2)
add_code_block(
    doc,
    "decoder_layer = nn.TransformerDecoderLayer(\n"
    "    d_model=512, nhead=8, batch_first=True\n"
    ")\n"
    "out = decoder_layer(\n"
    "    tgt=dec_in,                      # 右移后的解码器输入\n"
    "    memory=memory,                   # 编码器输出\n"
    "    tgt_mask=causal_mask,            # 只用于 masked self-attention\n"
    "    tgt_key_padding_mask=tgt_pad,\n"
    "    memory_key_padding_mask=src_pad, # 用于交叉注意力屏蔽源侧 padding\n"
    ")",
    title="解码器层调用",
)
add_body(
    doc,
    "nn.TransformerDecoder 会把同一个 memory 传给每一层；tgt_mask 作用于自注意力，memory_key_padding_mask 作用于交叉注意力。",
)

# ---------- 8 ----------
add_heading(doc, "变体与工程优化", 1, "8")
add_heading(doc, "8.1  MHA、MQA 与 GQA", 2)
add_table(
    doc,
    ["类型", "Q 头数", "K/V 头数", "特点"],
    [
        ["MHA（多头注意力）", "h", "h", "标准做法，每个头有独立的 Q/K/V"],
        ["MQA（多查询注意力）", "h", "1", "所有 Q 头共享一组 K/V，减少 KV 缓存和带宽"],
        ["GQA（分组查询注意力）", "h", "g < h", "每 h/g 个 Q 头共享一组 K/V，兼顾质量与效率"],
    ],
    widths_cm=[4.6, 2.0, 2.3, 6.9],
    font_size=8.9,
    first_col_bold=True,
    caption="表 6  多头注意力的 K/V 共享变体",
    align_center_cols={1, 2},
)
add_body(
    doc,
    "这些变体同样可以用于交叉注意力（例如编码器-解码器模型共享 memory 的 K/V 头以节省显存）。对推理而言，K/V 头数越少，缓存越小、访存瓶颈越轻。",
)
add_heading(doc, "8.2  门控交叉注意力（Gated Cross-Attention）", 2)
add_body(
    doc,
    "Flamingo 类多模态模型在语言模型层之间插入新的交叉注意力层，并用可学习的门控控制注入强度：",
)
add_equation(doc, "x ← x + tanh(α) · CrossAttn( LN(x), vision memory )")
add_body(
    doc,
    "门控初始化为接近 0，使模型在初始阶段近似保持原语言模型的行为，训练更稳定；随后门控逐渐打开，让视觉信息进入。交叉注意力层的参数可以冻结或新增，从而向现有解码器注入新模态。",
)
add_heading(doc, "8.3  Perceiver 与 Q-Former", 2)
add_bullet(doc, "**Perceiver / Perceiver IO**：用固定数量的可学习 latent 作为 Query，输入（图像、文本、音频）作为 K/V，通过交叉注意力把高维输入压缩到较小的 latent 空间；Q 长度固定的交叉注意力不受输入长度影响。")
add_bullet(doc, "**BLIP-2 的 Q-Former**：一组可学习查询向量对视觉特征做交叉注意力，抽取固定的视觉表示给语言模型。")
add_heading(doc, "8.4  Fusion-in-Decoder（FiD）", 2)
add_body(
    doc,
    "检索增强生成中，FiD 对每个文档分别编码（文档之间不互相 attention），解码器把各文档的编码结果拼成 memory，交叉注意力同时读取所有文档。这样文档编码可并行，交叉注意力负责融合来自不同文档的信息。",
)
add_heading(doc, "8.5  扩散模型中的交叉注意力", 2)
add_body(
    doc,
    "Stable Diffusion 等模型把文本编码器（CLIP/T5）的输出投影成 K/V，U-Net 的图像特征作为 Q：Q 是图像空间位置的特征，K/V 是文本 token 的嵌入；在去噪每一步，图像特征通过交叉注意力读取文本提示。可视化交叉注意力权重常被称为“attention map”，可用于观察提示词对图像区域的响应。",
)
add_body(
    doc,
    "IP-Adapter 等工作还会增加一路解耦的交叉注意力（新增 K/V 来自图像提示），在尽量不破坏原模型行为的前提下注入参考图像。",
)
add_heading(doc, "8.6  检索式记忆与长上下文", 2)
add_body(
    doc,
    "Memorizing Transformer、RETRO 等系统把外部文本片段编码后作为交叉注意力的 K/V，局部窗口内保持自注意力，跨窗口信息通过交叉注意力检索。这相当于把 memory 从“同一个 encoder 的输出”扩展到“外部数据库的编码”。",
)
add_heading(doc, "8.7  工程要点", 2)
add_bullet(doc, "**缓存 K/V**：推理时 memory 不随解码步骤变化，交叉注意力 K/V 每层只投影一次并缓存；Query 每步只算当前 token。")
add_bullet(doc, "**形状与头数**：view/transpose 后要保证 memory 的 K/V 头数与 Q 一致，或按组共享。")
add_bullet(doc, "**mask dtype/device**：mask 与 scores 同设备；不同框架的 True/False 约定仔细核对。")
add_bullet(doc, "**可变长序列**：padding 多时可用 Pack 或 varlen 实现减少无效计算。")
add_bullet(doc, "**FlashAttention**：支持交叉注意力（Q 与 K/V 长度不同），但 padding mask 的支持方式随版本不同，必要时用 additive bias 或 varlen 参数。")
add_bullet(doc, "**混合精度**：softmax 前的分数与遮罩使用与模型一致的 dtype，避免精度异常。")

# ---------- 9 ----------
add_heading(doc, "应用场景", 1, "9")
add_body(doc, "交叉注意力出现在所有“一个序列需要条件性地读取另一个序列”的地方：")
add_table(
    doc,
    ["领域 / 模型", "Q（查询）", "K/V（被读取）", "作用"],
    [
        ["机器翻译（Transformer、NLLB）", "解码器目标前缀", "编码器源句 memory", "目标词对齐源词"],
        ["摘要、改写（BART、T5）", "解码器前缀", "编码器输入 memory", "条件生成"],
        ["语音识别（Whisper）", "文本解码器", "音频编码器输出", "语音转文字"],
        ["图像描述、VQA", "文本解码器", "图像 patch 编码", "看图像生成文本"],
        ["多模态 LLM（Flamingo 等）", "语言模型隐状态 / 可学习查询", "视觉编码器输出", "视觉信息注入语言模型"],
        ["文生图（Stable Diffusion）", "图像特征", "文本编码器输出", "文本条件控制图像"],
        ["检索增强生成（FiD）", "解码器隐藏状态", "多文档编码拼接", "多文档信息融合"],
        ["长上下文记忆（RETRO 等）", "当前局部隐藏状态", "外部检索片段编码", "扩展上下文"],
        ["Perceiver / Perceiver IO", "可学习 latent", "任意模态输入", "固定长度表示、多模态融合"],
    ],
    widths_cm=[4.2, 3.9, 4.2, 3.5],
    font_size=8.3,
    first_col_bold=True,
    caption="表 7  交叉注意力的典型应用",
)
add_body(
    doc,
    "在纯文本对话的 decoder-only LLM 中，主链路没有独立的交叉注意力：用户输入作为前缀，通过因果自注意力被后续每个生成位置看到。但多模态对话、检索增强、工具系统等在输入侧仍可能包含编码器或交叉注意力模块。",
)

# ---------- 10 ----------
add_heading(doc, "易混点与自检清单", 1, "10")
add_heading(doc, "10.1  常见误区", 2)
add_bullet(doc, "**把输出长度当成 Key 的长度**：交叉注意力的输出长度是 Query 的长度 T_q，不是源序列长度。")
add_bullet(doc, "**给交叉注意力加因果掩码**：标准交叉注意力不需要 causal mask；因果掩码只用于解码器自注意力。")
add_bullet(doc, "**认为 K/V 来自“未来”的目标 token**：K/V 来自源序列 memory，与目标序列的生成顺序无关。")
add_bullet(doc, "**把注意力权重当成严格的解释**：权重只表示这一步的读取比例，不是因果贡献；不同头、不同层的行为差异很大。")
add_bullet(doc, "**把 shift right 当成推理时的输入**：shift right 是训练时构造 decoder 输入的方法；推理时从 <bos> 开始逐步生长。")
add_bullet(doc, "**以为 Q/K/V 共享投影**：交叉注意力中 Q 投影与 K/V 投影分属两侧，权重不共享，通常也不在 Q 与 K/V 之间共享。")
add_bullet(doc, "**混淆 encoder-decoder 与 decoder-only**：前者有显式交叉注意力；后者把源内容放进同一条因果序列。")
add_bullet(doc, "**忘记 padding mask**：源句 padding 不 mask 时，注意力会分配给无效位置，长度外推时问题更明显。")
add_bullet(doc, "**把“没有 encoder”理解成“没有编码过程”**：decoder-only 的 prefill 也在编码提示词，只是没有独立的编码器模块。")
add_bullet(doc, "**Mask 语义写反**：PyTorch 中 padding mask 的 True 是“屏蔽”，Hugging Face 的 attention_mask 的 1 是“有效”，转换时要小心。")
add_heading(doc, "10.2  与前几问的串联", 2)
add_bullet(doc, "**“Outputs (shifted right)”**：训练时喂给解码器的目标序列，是交叉注意力中 Query 的历史来源；推理时换成 <bos> 与已生成 token。")
add_bullet(doc, "**“Output probabilities”**：解码器每个位置最终经过线性层与 Softmax 得到的词表分布；交叉注意力是生成这些分布之前的信息融合步骤。")
add_bullet(doc, "**“推理时用户输入是什么量”**：在 Encoder-Decoder 中是编码器输入，处理后成为 memory，作为交叉注意力的 K/V；在 decoder-only LLM 中用户输入是 prompt 前缀 token。")
add_bullet(doc, "**“Encoder 用在哪”**：理解型模型（BERT）、条件生成模型（T5/Whisper）的编码器、多模态视觉/语音编码器、检索和重排的 encoder、扩散模型的文本 encoder 等。")
add_heading(doc, "10.3  自检问题", 2)
for q in [
    "为什么交叉注意力的输出长度等于 Query 长度？",
    "为什么交叉注意力只需要 key padding mask，不需要 causal mask？",
    "多头交叉注意力中，Q、K、V 各自的投影矩阵如何设置？",
    "训练时 decoder_input_ids 和 labels 各是什么？二者差几位？",
    "推理时为什么可以缓存交叉注意力的 K/V？每步真正需要重新算的是什么？",
    "单头 d_k 与 d_model 的关系是什么？缩放项为什么是 √d_k？",
    "为什么说交叉注意力解决了 Seq2Seq 的固定长度瓶颈？",
    "MQA/GQA 在交叉注意力中节省了什么？",
    "你能写出交叉注意力完整的 [B, h, Tq, Tkv] 形状演化吗？",
    "门控交叉注意力中，门控 α 初始化为接近 0 的意义是什么？",
]:
    add_bullet(doc, q)

# ---------- 11 ----------
add_heading(doc, "公式速查", 1, "11")
add_table(
    doc,
    ["主题", "公式 / 要点"],
    [
        ["单头交叉注意力", "softmax( QKᵀ / √d_k ) V"],
        ["Q/K/V 投影", "Q = XW_Q,  K = YW_K,  V = YW_V"],
        ["多头输出", "Concat(head_1, …, head_h) W_O"],
        ["分数矩阵", "[B, h, T_q, T_kv]"],
        ["权重归一化", "沿 T_kv 维度做 softmax，每行和为 1"],
        ["输出形状", "[B, T_q, d_model]"],
        ["参数量", "约 4 d_model²（忽略偏置）"],
        ["复杂度", "O(T_q T_kv d_model)"],
        ["训练输入", "目标右移：[<bos>, y1, …, y_(T−1)]"],
        ["训练标签", "[y1, …, y_(T−1), <eos>]"],
        ["padding 处理", "softmax 前把无效 Key 的分数置 −∞"],
        ["因果掩码", "仅解码器自注意力使用，交叉注意力不用"],
        ["门控交叉注意力", "x ← x + tanh(α) · CrossAttn(LN(x), memory)"],
    ],
    widths_cm=[3.6, 12.0],
    font_size=9.0,
    first_col_bold=True,
    caption="表 8  交叉注意力公式速查",
)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(16)
p.paragraph_format.space_after = Pt(2)
r = p.add_run("参考阅读")
set_run_font(r, HEAD_LATIN, HEAD_EA, 10, BLUE, bold=True)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
r = p.add_run("Vaswani et al., Attention Is All You Need, 2017；Bahdanau et al., Neural Machine Translation by Jointly Learning to Align and Translate, 2015；Raffel et al., T5, 2020；Jaegle et al., Perceiver, 2021；Borgeaud et al., RETRO, 2022；PyTorch 官方文档。")
set_run_font(r, BODY_LATIN, BODY_EA, 8.6, MUTED)

out_path = "交叉注意力机制总结.docx"
doc.save(out_path)
print(f"Saved: {out_path}")
