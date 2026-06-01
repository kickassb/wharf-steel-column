# -*- coding: utf-8 -*-
"""AI辅助结构设计实践与反思 — 汇报PPT生成 (配图增强版)"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os, io

os.chdir(r"e:\projects")

# ── matplotlib 图表生成 ──
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import numpy as np

# 找系统中文字体
font_candidates = ['Microsoft YaHei', 'SimHei', 'SimSun', 'KaiTi', 'FangSong']
zh_font = None
for fname in font_candidates:
    for fp in fm.findSystemFonts():
        if fname.lower() in os.path.basename(fp).lower():
            zh_font = fp
            break
    if zh_font:
        break
if zh_font:
    plt.rcParams['font.family'] = fm.FontProperties(fname=zh_font).get_name()
plt.rcParams['axes.unicode_minus'] = False

# 配色
C_DARK  = '#1B3A5C'
C_BLUE  = '#2E86C1'
C_ORANGE = '#E67E22'
C_GREEN  = '#27AE60'
C_RED   = '#C0392B'
C_GRAY  = '#7F8C8D'
C_LIGHT = '#BDC3C7'

def save_chart(fig, filename):
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=200, bbox_inches='tight', facecolor='white', edgecolor='none')
    buf.seek(0)
    plt.close(fig)
    # also save to disk for pptx
    with open(filename, 'wb') as f:
        f.write(buf.read())
    return filename

# ═══════════════════════════════════════════════════════════
#  PPT 基础
# ═══════════════════════════════════════════════════════════
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW = prs.slide_width
SH = prs.slide_height

def set_font(run, size=18, bold=False, color=C_DARK, name='Microsoft YaHei'):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*tuple(int(color[i:i+2],16) for i in (1,3,5))) if isinstance(color, str) else color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.makeelement(qn('a:ea'), {})
    ea.set('typeface', name)
    rPr.append(ea)

def hex_to_rgb(h):
    return RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))

def add_bg(slide, color=C_DARK):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = hex_to_rgb(color)

def add_rect(slide, left, top, width, height, color, radius=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color)
    shape.line.fill.background()
    return shape

def add_rounded_rect(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color)
    shape.line.fill.background()
    return shape

def add_circle(slide, left, top, size, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color)
    shape.line.fill.background()
    return shape

def add_arrow_right(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color)
    shape.line.fill.background()
    return shape

def add_chevron(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color)
    shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text, size=18, color=C_DARK, bold=False, align=PP_ALIGN.LEFT):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    if p.runs:
        set_font(p.runs[0], size, bold, color)
    return tf

def add_multiline(slide, left, top, width, height, lines, default_size=16, default_color=C_DARK):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for line_data in lines:
        if isinstance(line_data, str):
            text, bold, clr, sz = line_data, False, default_color, default_size
        else:
            text = line_data[0]
            bold = line_data[1] if len(line_data) > 1 else False
            clr  = line_data[2] if len(line_data) > 2 else default_color
            sz   = line_data[3] if len(line_data) > 3 else default_size
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.text = text if text else " "
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(sz * 0.3)
        if p.runs:
            set_font(p.runs[0], sz, bold, clr if clr else default_color)
    return tf

def add_slide_number(slide, num):
    add_textbox(slide, SW - Inches(1), SH - Inches(0.5), Inches(0.8), Inches(0.4),
                str(num), size=10, color=C_GRAY, align=PP_ALIGN.RIGHT)

def add_picture(slide, path, left, top, width=None, height=None):
    if width and height:
        return slide.shapes.add_picture(path, left, top, width, height)
    elif width:
        return slide.shapes.add_picture(path, left, top, width=width)
    elif height:
        return slide.shapes.add_picture(path, left, top, height=height)
    else:
        return slide.shapes.add_picture(path, left, top)

# ── 幻灯片模板函数 ──
def title_slide(title, subtitle, num):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, C_DARK)
    # decorative geometric shapes
    add_circle(slide, Inches(11.5), Inches(0.5), Inches(2.5), C_BLUE)
    add_circle(slide, Inches(10.8), Inches(5.5), Inches(1.8), C_BLUE)
    add_rect(slide, Inches(0), Inches(5.8), SW, Inches(0.06), C_ORANGE)
    # accent bar
    add_rect(slide, Inches(1), Inches(2.8), Inches(0.08), Inches(0.6), C_ORANGE)
    add_textbox(slide, Inches(1.3), Inches(2.7), Inches(10), Inches(1), title,
                size=36, color=C_DARK, bold=True)
    # white title
    for shape in slide.shapes:
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                for run in p.runs:
                    if run.font.size and run.font.size >= Pt(30):
                        run.font.color.rgb = hex_to_rgb('#FFFFFF')
    add_textbox(slide, Inches(1.3), Inches(3.7), Inches(10), Inches(0.6), subtitle,
                size=16, color=C_LIGHT)
    add_slide_number(slide, num)
    return slide

def section_slide(title, num, color=C_DARK):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, color)
    add_rect(slide, Inches(0), Inches(5.8), SW, Inches(0.05), C_ORANGE)
    add_textbox(slide, Inches(1), Inches(3.0), Inches(11), Inches(1.5), title,
                size=32, color='#FFFFFF', bold=True)
    add_slide_number(slide, num)
    return slide

def content_slide(title, body_lines, num):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, '#FFFFFF')
    add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), title,
                size=26, color='#FFFFFF', bold=True)
    add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_ORANGE)
    add_multiline(slide, Inches(0.8), Inches(1.5), Inches(7.5), Inches(5.5), body_lines)
    add_slide_number(slide, num)
    return slide

def table_slide(title, headers, rows, num, col_widths=None, note=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, '#FFFFFF')
    add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
    add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), title,
                size=26, color='#FFFFFF', bold=True)

    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(0.5), Inches(1.4),
                                        Inches(12.3), Inches(0.42 * n_rows))
    tbl = tbl_shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = hex_to_rgb(C_DARK)
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                set_font(run, 12, True, '#FFFFFF')

    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = tbl.cell(i+1, j)
            cell.text = str(val)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_rgb('#F2F3F4' if i % 2 == 0 else '#FFFFFF')
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT
                for run in p.runs:
                    clr = C_RED if j == 1 and '✗' in str(val) else (C_GREEN if j == 2 and '✓' in str(val) else C_DARK)
                    set_font(run, 10, False, clr)

    if note:
        add_textbox(slide, Inches(0.5), SH - Inches(0.8), Inches(12), Inches(0.5),
                    note, size=9, color=C_GRAY)
    add_slide_number(slide, num)
    return slide

# ═══════════════════════════════════════════════════════════
#  生成图表 (matplotlib)
# ═══════════════════════════════════════════════════════════

def make_error_bar_chart():
    """5类错误的横向柱状图"""
    fig, ax = plt.subplots(figsize=(5.5, 3.2))
    categories = ['概念性\n错误', '算法性\n错误', '参数性\n错误', '力学性\n错误', '技术性\n错误']
    counts = [4, 4, 6, 4, 3]
    colors = [C_RED, C_ORANGE, C_BLUE, C_RED, C_GRAY]
    bars = ax.barh(categories, counts, color=colors, height=0.6, edgecolor='white', linewidth=0.5)
    for bar, count in zip(bars, counts):
        ax.text(bar.get_width() + 0.1, bar.get_y() + bar.get_height()/2, f'{count}处',
                va='center', fontsize=11, fontweight='bold', color=C_DARK)
    ax.set_xlim(0, 8)
    ax.set_xlabel('错误数量', fontsize=10, color=C_GRAY)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color(C_LIGHT)
    ax.spines['bottom'].set_color(C_LIGHT)
    ax.tick_params(colors=C_GRAY, labelsize=10)
    fig.tight_layout()
    return save_chart(fig, 'chart_errors.png')

def make_steel_saving_chart():
    """省钢对比图"""
    fig, ax = plt.subplots(figsize=(5, 3))
    labels = ['C1 中列\n标准跨', 'C2 中列\n特殊跨', 'C3 端列柱']
    before = [3902, 4510, 3294]
    after  = [2690, 3113, 2266]
    x = np.arange(len(labels))
    w = 0.3
    bars1 = ax.bar(x - w/2, before, w, label='优化前 (热轧)', color=C_GRAY, edgecolor='white')
    bars2 = ax.bar(x + w/2, after, w, label='优化后 (焊接)', color=C_GREEN, edgecolor='white')
    for bar, val in zip(bars1, before):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 50, f'{val}', ha='center', fontsize=9, color=C_GRAY)
    for bar, val in zip(bars2, after):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 50, f'{val}', ha='center', fontsize=9, color=C_GREEN, fontweight='bold')
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel('用钢量 (kg)', fontsize=10, color=C_GRAY)
    ax.legend(fontsize=9, loc='upper right')
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color(C_LIGHT)
    ax.spines['bottom'].set_color(C_LIGHT)
    ax.tick_params(colors=C_GRAY)
    fig.tight_layout()
    return save_chart(fig, 'chart_steel.png')

def make_iteration_pie():
    """迭代分布饼图"""
    fig, ax = plt.subplots(figsize=(4, 3))
    labels = ['荷载修正\n(5轮)', '截面优化\n(3轮)', '梁影响线\n(3轮)', '制动桁架\n(3轮)', '其他\n(6轮)']
    sizes = [5, 3, 3, 3, 6]
    colors_pie = [C_BLUE, C_GREEN, C_ORANGE, C_RED, C_GRAY]
    explode = (0.05, 0, 0, 0, 0)
    wedges, texts = ax.pie(sizes, explode=explode, colors=colors_pie, startangle=90,
                            textprops={'fontsize': 8, 'color': C_DARK})
    ax.legend(wedges, labels, title="迭代分类", loc="center left", bbox_to_anchor=(1, 0, 0.5, 1), fontsize=8)
    fig.tight_layout()
    return save_chart(fig, 'chart_pie.png')

def make_efficiency_chart():
    """效率对比: 人工 vs AI"""
    fig, ax = plt.subplots(figsize=(5, 2.8))
    tasks = ['荷载计算', '截面验算', '计算书\n生成', '截面优化\n迭代', '整体\n协作']
    manual = [60, 45, 120, 90, 480]
    ai = [0.5, 0.5, 0.5, 0.5, 240]
    x = np.arange(len(tasks))
    w = 0.3
    ax.bar(x - w/2, manual, w, label='纯人工 (分钟)', color=C_GRAY, edgecolor='white')
    ax.bar(x + w/2, ai, w, label='AI辅助 (分钟)', color=C_BLUE, edgecolor='white')
    ax.set_xticks(x)
    ax.set_xticklabels(tasks, fontsize=8)
    ax.set_ylabel('耗时 (分钟)', fontsize=9, color=C_GRAY)
    ax.legend(fontsize=8)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color(C_LIGHT)
    ax.spines['bottom'].set_color(C_LIGHT)
    ax.tick_params(colors=C_GRAY)
    fig.tight_layout()
    return save_chart(fig, 'chart_efficiency.png')


# ═══════════════════════════════════════════════════════════
#  幻灯片内容
# ═══════════════════════════════════════════════════════════

# ── Slide 1: 封面 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, C_DARK)
add_circle(slide, Inches(10.5), Inches(-0.8), Inches(3.5), C_BLUE)
add_circle(slide, Inches(-0.5), Inches(5.5), Inches(2.2), C_BLUE)
add_rect(slide, Inches(0), Inches(5.8), SW, Inches(0.06), C_ORANGE)
add_rect(slide, Inches(1), Inches(2.8), Inches(0.08), Inches(0.6), C_ORANGE)
add_textbox(slide, Inches(1.3), Inches(2.7), Inches(10), Inches(1),
            "AI辅助结构设计实践与反思", size=36, color='#FFFFFF', bold=True)
add_textbox(slide, Inches(1.3), Inches(3.7), Inches(10), Inches(0.6),
            "码头重型行车钢柱项目 — AI协作经验总结  |  设计院AI小组会议汇报  |  2026年5月31日",
            size=16, color=C_LIGHT)
# bottom decorative line
add_rect(slide, Inches(1.3), Inches(4.6), Inches(3), Inches(0.03), C_ORANGE)
add_slide_number(slide, 1)

# ── Slide 2: 目录 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), "目录",
            size=26, color='#FFFFFF', bold=True)

toc_items = [
    ("01", "项目背景", C_BLUE),
    ("02", "AI使用的优点", C_GREEN),
    ("03", "AI易犯的错误", C_RED),
    ("04", "关键风险点总结", C_ORANGE),
    ("05", "最佳实践建议", C_BLUE),
    ("06", "量化效果与结论", C_DARK),
]
for i, (num, title, clr) in enumerate(toc_items):
    y = Inches(1.6 + i * 0.9)
    add_circle(slide, Inches(1.2), y + Inches(0.05), Inches(0.45), clr)
    add_textbox(slide, Inches(1.35), y + Inches(0.08), Inches(0.4), Inches(0.4),
                num, size=14, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
    add_rect(slide, Inches(1.85), y + Inches(0.2), Inches(0.04), Inches(0.2), clr)
    add_textbox(slide, Inches(2.1), y + Inches(0.1), Inches(5), Inches(0.4),
                title, size=20, color=C_DARK, bold=False)
add_slide_number(slide, 2)

# ── Slide 3: 项目背景 + 流程图 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "01  项目背景", size=26, color='#FFFFFF', bold=True)
add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_ORANGE)

# 左侧文字
add_multiline(slide, Inches(0.8), Inches(1.5), Inches(7.2), Inches(2.5), [
    ("项目: 码头重型行车钢柱 + 吊车梁 + 制动桁架 全套设计验算", True, C_BLUE, 18),
    ("工具: Claude Code + 飞书连接 + Word(python-docx) 自动出计算书", False, C_DARK, 15),
    ("协作: 结构工程师主导判断, AI辅助计算与文档生成", False, C_DARK, 15),
], default_size=14)

# 右侧: 工作流图
flow_y = Inches(1.6)
add_rounded_rect(slide, Inches(8.5), flow_y, Inches(2.0), Inches(0.55), C_DARK)
add_textbox(slide, Inches(8.6), flow_y + Inches(0.1), Inches(1.8), Inches(0.35),
            "🏗 结构工程师", size=12, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
add_arrow_right(slide, Inches(10.55), flow_y + Inches(0.08), Inches(0.5), Inches(0.4), C_BLUE)
add_rounded_rect(slide, Inches(11.1), flow_y, Inches(1.7), Inches(0.55), C_BLUE)
add_textbox(slide, Inches(11.15), flow_y + Inches(0.1), Inches(1.6), Inches(0.35),
            "🤖 Claude Code", size=12, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)

flow_y2 = Inches(2.4)
add_rounded_rect(slide, Inches(8.5), flow_y2, Inches(2.0), Inches(0.55), C_GREEN)
add_textbox(slide, Inches(8.6), flow_y2 + Inches(0.1), Inches(1.8), Inches(0.35),
            "📄 Word 计算书", size=12, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
add_arrow_right(slide, Inches(10.55), flow_y2 + Inches(0.08), Inches(0.5), Inches(0.4), C_BLUE)
add_rounded_rect(slide, Inches(11.1), flow_y2, Inches(1.7), Inches(0.55), C_ORANGE)
add_textbox(slide, Inches(11.15), flow_y2 + Inches(0.1), Inches(1.6), Inches(0.35),
            "🔍 PKPM 复核", size=12, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)

# 中间箭头 (从上到下)
add_arrow_right(slide, Inches(9.3), Inches(2.2), Inches(0.3), Inches(0.4), C_DARK)

# 底部: 工作内容卡片
add_rect(slide, Inches(0.8), Inches(4.2), Inches(11.7), Inches(0.03), C_LIGHT)
add_textbox(slide, Inches(0.8), Inches(4.4), Inches(11.5), Inches(0.4),
            "工作内容", size=16, color=C_DARK, bold=True)

cards = [
    ("3种工况", "中列标准跨/特殊跨/端列柱\n荷载+截面+缀条"),
    ("吊车梁", "10m/15m跨 全套验算\n抗弯/抗剪/挠度/承压"),
    ("制动桁架", "空间传力分析\nWarren桁架内力"),
    ("截面优化", "热轧→焊接\n省钢28%"),
    ("8份计算书", "完整公式展开\n影响线推导"),
]
for i, (title, desc) in enumerate(cards):
    cx = Inches(0.8 + i * 2.4)
    add_rounded_rect(slide, cx, Inches(4.9), Inches(2.1), Inches(1.5), '#F2F3F4')
    add_textbox(slide, cx + Inches(0.15), Inches(5.0), Inches(1.8), Inches(0.35),
                title, size=13, color=C_BLUE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.15), Inches(5.4), Inches(1.8), Inches(0.9),
                desc, size=10, color=C_DARK, align=PP_ALIGN.CENTER)
add_slide_number(slide, 3)

# ── Slide 4: AI优点-效率 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "02  AI使用的优点 — 效率提升", size=26, color='#FFFFFF', bold=True)
add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_GREEN)

advantages = [
    ("⚡", "自动计算", "荷载组合/截面特性/稳定验算\n一键完成, 省去手算和Excel", C_BLUE),
    ("📄", "自动出书", "Word计算书含全部中间步骤\n公式展开清晰可复核", C_GREEN),
    ("🔄", "快速迭代", "截面优化/肢距调整/缀条更换\n每次重算仅需数秒", C_ORANGE),
    ("📐", "规范引用", "自动关联GB50017/GB50009\n折减系数/稳定曲线取值有据", C_BLUE),
]
for i, (icon, title, desc, clr) in enumerate(advantages):
    cx = Inches(0.5 + i * 3.15)
    cy = Inches(1.6)
    add_rounded_rect(slide, cx, cy, Inches(2.9), Inches(2.8), '#F8F9FA')
    add_rect(slide, cx, cy, Inches(2.9), Inches(0.06), clr)
    add_textbox(slide, cx + Inches(0.3), cy + Inches(0.3), Inches(2.3), Inches(0.6),
                icon, size=32, color=C_DARK, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.2), cy + Inches(1.0), Inches(2.5), Inches(0.4),
                title, size=18, color=clr, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.2), cy + Inches(1.5), Inches(2.5), Inches(1.2),
                desc, size=12, color=C_DARK, align=PP_ALIGN.CENTER)

# 效率对比图
make_efficiency_chart()
add_picture(slide, 'chart_efficiency.png', Inches(0.5), Inches(4.7), height=Inches(2.6))
add_textbox(slide, Inches(0.5), Inches(4.45), Inches(5), Inches(0.3),
            "人工 vs AI辅助 — 耗时对比 (分钟)", size=10, color=C_GRAY, align=PP_ALIGN.CENTER)

# 右侧: 减少错误 + 知识扩展
add_multiline(slide, Inches(6.5), Inches(4.6), Inches(6.3), Inches(2.5), [
    ("减少低级错误", True, C_GREEN, 17),
    ("▪ 单位换算/数值代入 人为疏忽大幅减少", False, C_DARK, 13),
    ("▪ 希腊字母 λ γ φ α ψ 格式统一", False, C_DARK, 13),
    ("▪ 版本管理 v1→v5 自动追踪", False, C_DARK, 13),
    ("", False, None, 6),
    ("知识扩展", True, C_GREEN, 17),
    ("▪ 影响线扫描: 穷举2/3/4轮取包络", False, C_DARK, 13),
    ("▪ 卡轨力/刹车力: 多工况自动对比取大", False, C_DARK, 13),
    ("▪ 非对称截面: 焊接槽钢质心自动计算", False, C_DARK, 13),
])
add_slide_number(slide, 4)

# ── Slide 5: AI错误总览 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "03  AI易犯的错误 — 5大类15处典型错误", size=26, color='#FFFFFF', bold=True)
add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_RED)

# 图表
make_error_bar_chart()
add_picture(slide, 'chart_errors.png', Inches(0.5), Inches(1.5), height=Inches(2.8))

# 右侧: 分类说明
error_cats = [
    ("3.1 荷载模型理解偏差", "概念性 — 吊车台数/横向力分布/卡轨力算法", C_RED),
    ("3.2 影响线计算错误", "算法性 — 轮位分布/控制轮数/扫描上界", C_ORANGE),
    ("3.3 荷载系数与规范取值", "参数性 — 折减系数ψ/动力系数φ/净截面", C_BLUE),
    ("3.4 结构力学与传力路径", "力学性 — 制动桁架斜杆/槽钢质心/纵向弯矩", C_RED),
    ("3.5 文档与代码错误", "技术性 — 拼写/希腊字母/文件命名", C_GRAY),
]
for i, (title, desc, clr) in enumerate(error_cats):
    y = Inches(1.6 + i * 0.85)
    add_rounded_rect(slide, Inches(6), y, Inches(0.12), Inches(0.55), clr)
    add_textbox(slide, Inches(6.3), y, Inches(6.5), Inches(0.35), title, size=15, color=clr, bold=True)
    add_textbox(slide, Inches(6.3), y + Inches(0.35), Inches(6.5), Inches(0.3), desc, size=11, color=C_DARK)

add_rect(slide, Inches(6), Inches(5.9), Inches(6.3), Inches(0.03), C_LIGHT)
add_textbox(slide, Inches(6), Inches(6.0), Inches(6.5), Inches(0.6),
            "⚠ 以上均为本次项目中实际出现的AI错误\n    均需人工发现并纠正",
            size=14, color=C_RED, bold=True)
add_slide_number(slide, 5)

# ── Slides 6-10: 5张错误详情表 ──
table_slide("3.1  荷载模型理解偏差 (概念性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [["吊车小车数量", "按20+20=2台小车/台计算", "改为1台小车/台, 20+20指2台吊车"],
     ["中间柱吊车台数", "只算单跨2台", "中间柱承受相邻两跨, 共4台"],
     ["横向力分布", "总力直接加总", "改为每轮刹车力×影响线"],
     ["卡轨力", "α×总轮压ΣP (严重高估!)", "改为每轮卡轨力×影响线 (816→310)"]],
    6, [2.5, 4.5, 5.3],
    "核心教训: AI不会自动理解结构布置和传力路径, 工程师必须明确告知工况")

table_slide("3.2  影响线计算错误 (算法性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [["轮位分布", "固定假设'两跨各2台'", "跨柱布置, 一台轮压柱心, 另一台邻跨紧贴"],
     ["10m跨控制轮数", "只算2轮", "扫描2/3/4轮取包络, 实际3轮控制 (Mk=1703)"],
     ["3轮扫描上界", "L-ws-gap (错误公式)", "应为 L-gap (Mk: 1484→1703, +15%)"],
     ["弯矩取大验证", "轮组固定不验证", "轮压跨中M可能更大, 需额外验证"]],
    7, [2.5, 4.5, 5.3],
    "核心教训: AI倾向简化假设, 工程师须验证所有可能工况并取包络")

table_slide("3.3  荷载系数与规范取值 (参数性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [["4台行车折减 ψ4", "0.80 (轻中级默认)", "A6重级应取 0.85"],
     ["2台行车折减 ψ2", "0.90 (轻中级默认)", "A6重级应取 0.95"],
     ["动力系数 φdyn", "1.05 (A4-A5默认)", "A6重级应取 1.10"],
     ["净截面系数", "遗漏未考虑", "补充 0.95"],
     ["柱自重", "漏计缀条重量", "补横L80×6+斜L110×8, 约6.5kN"],
     ["梁轨反力", "只算1条轨道梁", "B轴柱顶有2条轨梁"]],
    8, [2.5, 4.5, 5.3],
    "核心教训: 系数取值依赖工作级别/吊车类型, AI可能用错默认值, 必须逐项核对规范")

table_slide("3.4  结构力学与传力路径 (力学性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [["制动桁架斜杆内力", "H直接当轴力, 未除 sinθ", "N = H/sinθ (单斜Warren桁架)"],
     ["两侧同时取大", "只考虑单侧卡轨力", "中间列柱两侧可同向, 力翻倍"],
     ["槽钢截面特性", "按对称H截面算, 质心错", "焊接槽钢非对称, 需算质心偏移"],
     ["纵向弯矩", "悬臂柱全弯矩", "有纵向支撑, 仅剩残余约15%"]],
    9, [2.5, 4.5, 5.3],
    "核心教训: 空间双向传力是AI薄弱环节, 结构力学判断必须工程师主导")

table_slide("3.5  文档与代码错误 (技术性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [["拼写错误", "wheels 反复拼成 wheeels", "应为 wheels (少一个e)"],
     ["希腊字母", "lambda/gamma/phi 英文音译", "改为 λ γ φ 等 Unicode 字符"],
     ["文件命名版本", "A6_final / revB 等不一致后缀", "统一为 _v1 / _v2 / _v3"]],
    10, [2.5, 5.0, 4.8],
    "核心教训: 细节格式错误虽不影响计算, 但影响专业形象和版本追溯")

# ── Slide 11: 关键风险点 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "04  关键风险点总结", size=26, color='#FFFFFF', bold=True)
add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_ORANGE)

risks = [
    ("🔴", "荷载建模", "AI不会自动理解结构布置,\n需明确传力路径和工况"),
    ("🟠", "影响线包络", "AI倾向简化假设,\n须验证所有工况取包络"),
    ("🔵", "规范参数", "系数取值依赖工作级别,\nAI可能用错默认值"),
    ("🔴", "非对称截面", "截面特性AI可能算错,\n必须PKPM复核"),
    ("🟠", "传力路径", "空间双向传力\n是AI最薄弱环节"),
    ("🔵", "输出复核", "AI输出必须逐项核实,\n不可直接用于出图"),
]
for i, (icon, title, desc) in enumerate(risks):
    col = i % 3
    row = i // 3
    cx = Inches(0.5 + col * 4.2)
    cy = Inches(1.5 + row * 2.9)
    add_rounded_rect(slide, cx, cy, Inches(3.8), Inches(2.5), '#F8F9FA')
    add_textbox(slide, cx + Inches(0.3), cy + Inches(0.3), Inches(3.2), Inches(0.6),
                icon, size=28, color=C_DARK, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.3), cy + Inches(1.0), Inches(3.2), Inches(0.4),
                title, size=17, color=C_RED, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.3), cy + Inches(1.5), Inches(3.2), Inches(0.9),
                desc, size=12, color=C_DARK, align=PP_ALIGN.CENTER)

add_slide_number(slide, 11)

# ── Slide 12: 最佳实践 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "05  最佳实践建议 — 7条黄金法则", size=26, color='#FFFFFF', bold=True)
add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.04), C_BLUE)

practices = [
    ("1", "人工主导\nAI辅助", "结构布置/传力路径由\n工程师确定, AI执行计算"),
    ("2", "分步验证", "每步先口头确认逻辑\n再让AI生成文档"),
    ("3", "关键参数\n先明确", "工作级别/折减系数/吊车参数\n开始前一一确认"),
    ("4", "PKPM\n交叉验证", "AI计算结果须用专业\n软件复核应力比和稳定性"),
    ("5", "影响线\n须穷举", "扫描所有轮数组合\n(2/3/4轮) 取包络"),
    ("6", "版本管理", "统一 _v1/_v2 命名\n每次重大修正新建版本"),
    ("7", "希腊字母\n规范化", "使用 Unicode 希腊字母\nλ γ φ α ψ π σ θ"),
]
# 中间大圆: 最佳实践
add_circle(slide, Inches(5.2), Inches(2.0), Inches(3.0), C_BLUE)
add_textbox(slide, Inches(5.4), Inches(2.6), Inches(2.6), Inches(1.5),
            "最佳\n实践", size=32, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)

for i, (num, title, desc) in enumerate(practices):
    angle = -90 + i * (360 / 7)
    import math
    rad = math.radians(angle)
    r = 2.6
    cx = Inches(6.7 + r * math.cos(rad) - 0.65)
    cy = Inches(3.5 + r * math.sin(rad) - 0.55)
    # small card
    add_rounded_rect(slide, cx, cy, Inches(1.5), Inches(1.1), '#F8F9FA')
    add_textbox(slide, cx + Inches(0.05), cy + Inches(0.02), Inches(0.3), Inches(0.25),
                num, size=14, color=C_BLUE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx + Inches(0.05), cy + Inches(0.22), Inches(1.4), Inches(0.85),
                f"{title}\n{desc}", size=8, color=C_DARK, align=PP_ALIGN.CENTER)

add_slide_number(slide, 12)

# ── Slide 13: 量化效果(大数字) ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, '#FFFFFF')
add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), C_DARK)
add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8),
            "06  量化效果", size=26, color='#FFFFFF', bold=True)

bigs = [
    ("8份", "Word计算书", C_BLUE),
    ("~20轮", "计算迭代", C_GREEN),
    ("-28%", "省钢幅度", C_ORANGE),
    ("~4h", "总协作时长", C_GREEN),
]
for i, (val, label, clr) in enumerate(bigs):
    cx = Inches(1 + i * 3.0)
    add_rounded_rect(slide, cx, Inches(1.5), Inches(2.5), Inches(2.0), '#F8F9FA')
    add_rect(slide, cx, Inches(1.5), Inches(2.5), Inches(0.06), clr)
    add_textbox(slide, cx, Inches(1.8), Inches(2.5), Inches(0.8), val,
                size=40, color=clr, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(slide, cx, Inches(2.6), Inches(2.5), Inches(0.5), label,
                size=14, color=C_DARK, align=PP_ALIGN.CENTER)

# 省钢图
make_steel_saving_chart()
add_picture(slide, 'chart_steel.png', Inches(0.5), Inches(4.0), height=Inches(3.2))
# 迭代分布
make_iteration_pie()
add_picture(slide, 'chart_pie.png', Inches(7), Inches(3.8), height=Inches(3.3))

add_slide_number(slide, 13)

# ── Slide 14: 量化详情 ──
table_slide("06  量化效果 — 详细数据",
    ["指标", "数据"],
    [["计算书产出", "8份 Word (柱×3 + 梁×2 + 制动桁架×1 + 对比×1 + 详细×1)"],
     ["计算迭代次数", "约20轮 (荷载修正×5, 截面优化×3, 梁影响线×3, 制动桁架×3, 其他×6)"],
     ["AI错误 / 人工纠正", "约15处概念/算法/参数错误, 均需人工发现"],
     ["截面优化效果", "三柱用钢: 11,706 → 8,069 kg, 省钢 28% (3,637 kg)"],
     ["单次迭代耗时", "AI计算+出书约30秒, 人工复核约5-15分钟"],
     ["整体协作时长", "约4小时 (含讨论+计算+修正+出书)"]],
    14, [3.0, 9.3])

# ── Slide 15: 结论 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, C_DARK)
add_circle(slide, Inches(10.5), Inches(-0.8), Inches(3.5), C_BLUE)
add_circle(slide, Inches(-0.5), Inches(5.5), Inches(2.2), C_BLUE)
add_rect(slide, Inches(0), Inches(5.8), SW, Inches(0.06), C_ORANGE)

add_textbox(slide, Inches(1.5), Inches(2.0), Inches(10), Inches(1.5),
            "结论", size=40, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)

add_textbox(slide, Inches(1.5), Inches(3.5), Inches(10), Inches(2.5),
            "AI可大幅提升结构设计效率, 但工程师必须全程主导关键判断。\n\n"
            "AI的错误集中在概念理解、规范取值和影响线包络,\n"
            "这些恰恰是结构工程师的核心价值所在。",
            size=18, color=C_LIGHT, align=PP_ALIGN.CENTER)

# bottom key message bar
add_rounded_rect(slide, Inches(1.5), Inches(4.8), Inches(10), Inches(0.7), C_BLUE)
add_textbox(slide, Inches(1.7), Inches(4.85), Inches(9.6), Inches(0.5),
            "人工主导判断 + AI执行计算 + PKPM交叉验证 = 当前最优结构设计协作模式",
            size=16, color='#FFFFFF', bold=True, align=PP_ALIGN.CENTER)
add_slide_number(slide, 15)

# ═══════════════════════════════════════════════════════════
#  保存 & 清理
# ═══════════════════════════════════════════════════════════
output = "AI辅助结构设计实践与反思_汇报PPT.pptx"
prs.save(output)
print(f"Done: {output}")
print(f"Slides: {len(prs.slides)}")

# 清理临时图表文件
for f in ['chart_errors.png', 'chart_steel.png', 'chart_pie.png', 'chart_efficiency.png']:
    try: os.remove(f)
    except: pass
