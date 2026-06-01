# -*- coding: utf-8 -*-
"""AI辅助结构设计实践与反思 — 汇报PPT生成"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import os

os.chdir(r"e:\projects")

# ── 颜色方案 ──
DARK_BLUE  = RGBColor(0x1B, 0x3A, 0x5C)
ACCENT_BLUE = RGBColor(0x2E, 0x86, 0xC1)
ACCENT_ORANGE = RGBColor(0xE6, 0x7E, 0x22)
ACCENT_GREEN  = RGBColor(0x27, 0xAE, 0x60)
ACCENT_RED    = RGBColor(0xC0, 0x39, 0x2B)
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF2, 0xF3, 0xF4)
DARK_GRAY  = RGBColor(0x2C, 0x3E, 0x50)
MID_GRAY   = RGBColor(0x7F, 0x8C, 0x8D)
BLACK      = RGBColor(0x00, 0x00, 0x00)

prs = Presentation()
prs.slide_width  = Inches(13.333)  # 16:9
prs.slide_height = Inches(7.5)

SW = prs.slide_width
SH = prs.slide_height

# ── 辅助函数 ──
def set_font(run, size=18, bold=False, color=DARK_GRAY, name='Microsoft YaHei'):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    # East Asian font fallback
    rPr = run._r.get_or_add_rPr()
    ea = rPr.makeelement(qn('a:ea'), {})
    ea.set('typeface', name)
    rPr.append(ea)

def add_bg(slide, color=DARK_BLUE):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, left, top, width, height, color, alpha=None):
    shape = slide.shapes.add_shape(1, left, top, width, height)  # MSO_SHAPE.RECTANGLE
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height, text, size=18, color=DARK_GRAY, bold=False, align=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    set_font(p.runs[0], size, bold, color, font_name)
    return tf

def add_multiline(slide, left, top, width, height, lines, size=16, color=DARK_GRAY, line_spacing=1.5):
    """lines: list of (text, bold, color_override, size_override) or str"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for line_data in lines:
        if isinstance(line_data, str):
            text, bold, clr, sz = line_data, False, color, size
        else:
            text = line_data[0]
            bold = line_data[1] if len(line_data) > 1 else False
            clr  = line_data[2] if len(line_data) > 2 else color
            sz   = line_data[3] if len(line_data) > 3 else size

        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()

        p.text = text if text else " "
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(sz * 0.4)
        if p.runs:
            set_font(p.runs[0], sz, bold, clr if clr else color)
    return tf

def add_slide_number(slide, num):
    add_textbox(slide, SW - Inches(1), SH - Inches(0.5), Inches(0.8), Inches(0.4),
                str(num), size=10, color=MID_GRAY, align=PP_ALIGN.RIGHT)

def title_slide(title, subtitle, num):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    add_bg(slide, DARK_BLUE)
    # accent bar
    add_rect(slide, Inches(1), Inches(2.8), Inches(0.08), Inches(0.6), ACCENT_ORANGE)
    add_textbox(slide, Inches(1.3), Inches(2.7), Inches(10), Inches(1), title,
                size=36, color=WHITE, bold=True)
    add_textbox(slide, Inches(1.3), Inches(3.7), Inches(10), Inches(0.6), subtitle,
                size=16, color=RGBColor(0xBD, 0xC3, 0xC7))
    add_slide_number(slide, num)
    return slide

def section_slide(title, num, color=DARK_BLUE):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, color)
    add_textbox(slide, Inches(1), Inches(3.2), Inches(11), Inches(1), title,
                size=32, color=WHITE, bold=True)
    add_slide_number(slide, num)
    return slide

def content_slide(title, body_lines, num, accent_bar=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    # title bar
    add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), DARK_BLUE)
    add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), title,
                size=26, color=WHITE, bold=True)
    if accent_bar:
        add_rect(slide, Inches(0.8), Inches(1.1), Inches(2), Inches(0.05), ACCENT_ORANGE)
    # body
    add_multiline(slide, Inches(0.8), Inches(1.5), Inches(11.5), Inches(5.5), body_lines)
    add_slide_number(slide, num)
    return slide

def table_slide(title, headers, rows, num, col_widths=None, note=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    # title bar
    add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), DARK_BLUE)
    add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), title,
                size=26, color=WHITE, bold=True)

    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(0.5), Inches(1.4),
                                        Inches(12.3), Inches(0.4 * n_rows))
    tbl = tbl_shape.table

    if col_widths:
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

    # header row
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK_BLUE
        for p in cell.text_frame.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for run in p.runs:
                set_font(run, 12, True, WHITE)

    # data rows
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = tbl.cell(i+1, j)
            cell.text = str(val)
            if i % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT_GRAY
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.LEFT
                for run in p.runs:
                    set_font(run, 10, False, DARK_GRAY)

    if note:
        add_textbox(slide, Inches(0.5), SH - Inches(0.8), Inches(12), Inches(0.5),
                    note, size=9, color=MID_GRAY)

    add_slide_number(slide, num)
    return slide

def big_number_slide(title, numbers, num):
    """numbers: list of (value, label)"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, WHITE)
    add_rect(slide, Inches(0), Inches(0), SW, Inches(1.1), DARK_BLUE)
    add_textbox(slide, Inches(0.8), Inches(0.15), Inches(11), Inches(0.8), title,
                size=26, color=WHITE, bold=True)

    n = len(numbers)
    box_w = Inches(11.5 / n)
    for i, (val, label) in enumerate(numbers):
        left = Inches(0.8 + i * (11.5 / n))
        # big number
        add_textbox(slide, left, Inches(2.2), box_w, Inches(1.2), val,
                    size=48, color=ACCENT_BLUE, bold=True, align=PP_ALIGN.CENTER)
        # label
        add_textbox(slide, left, Inches(3.4), box_w, Inches(0.8), label,
                    size=14, color=DARK_GRAY, align=PP_ALIGN.CENTER)
    add_slide_number(slide, num)
    return slide

# ═══════════════════════════════════════════════════════════
#  Slide 1: 封面
# ═══════════════════════════════════════════════════════════
title_slide(
    "AI辅助结构设计实践与反思",
    "码头重型行车钢柱项目 — AI协作经验总结  |  设计院AI小组会议汇报  |  2026年5月31日",
    1
)

# ═══════════════════════════════════════════════════════════
#  Slide 2: 目录
# ═══════════════════════════════════════════════════════════
content_slide("目录", [
    ("01  项目背景", True, ACCENT_BLUE, 20),
    ("02  AI使用的优点 — 效率·质量·知识扩展", False, DARK_GRAY, 18),
    ("03  AI易犯的错误 — 5大类15处典型错误", False, DARK_GRAY, 18),
    ("04  关键风险点总结", False, DARK_GRAY, 18),
    ("05  最佳实践建议 — 7条黄金法则", False, DARK_GRAY, 18),
    ("06  量化效果与结论", False, DARK_GRAY, 18),
], 2)

# ═══════════════════════════════════════════════════════════
#  Slide 3: 项目背景
# ═══════════════════════════════════════════════════════════
content_slide("01  项目背景", [
    ("项目概况", True, DARK_BLUE, 20),
    ("码头重型行车钢柱 + 吊车梁 + 制动桁架 全套设计验算", False, DARK_GRAY, 16),
    ("", False, None, 8),
    ("工具链", True, DARK_BLUE, 20),
    ("Claude Code (AI编程助手)  +  飞书连接  +  Word (python-docx) 自动出计算书", False, DARK_GRAY, 16),
    ("", False, None, 8),
    ("工作内容", True, DARK_BLUE, 20),
    ("▪ 3种工况 (中列标准跨 / 中列特殊跨 / 端列柱) — 荷载计算、截面验算、缀条设计", False, DARK_GRAY, 16),
    ("▪ 吊车梁 10m/15m跨 — 抗弯/抗剪/挠度/局部承压 全套验算", False, DARK_GRAY, 16),
    ("▪ 制动桁架 — 空间传力分析", False, DARK_GRAY, 16),
    ("▪ 截面优化对比 — 热轧改焊接, 省钢 28%", False, DARK_GRAY, 16),
    ("▪ 输出 Word 计算书 8份, 含详尽的公式展开与影响线推导", False, DARK_GRAY, 16),
], 3)

# ═══════════════════════════════════════════════════════════
#  Slide 4: AI优点 — 效率
# ═══════════════════════════════════════════════════════════
content_slide("02  AI使用的优点 — 效率提升", [
    ("① 自动计算", True, ACCENT_BLUE, 18),
    ("   荷载组合、截面特性、稳定验算、缀条设计一键完成, 省去手算和Excel", False, DARK_GRAY, 15),
    ("", False, None, 6),
    ("② 自动出图出书", True, ACCENT_BLUE, 18),
    ("   Word计算书含全部中间步骤, 公式展开清晰可复核", False, DARK_GRAY, 15),
    ("", False, None, 6),
    ("③ 快速迭代", True, ACCENT_BLUE, 18),
    ("   截面优化 (热轧→焊接)、肢距调整、缀条截面更换, 每次重算仅需数秒", False, DARK_GRAY, 15),
    ("", False, None, 6),
    ("④ 规范引用", True, ACCENT_BLUE, 18),
    ("   自动关联 GB50017 / GB50009 条文, 折减系数、稳定曲线等取值有据可查", False, DARK_GRAY, 15),
], 4)

# ═══════════════════════════════════════════════════════════
#  Slide 5: AI优点 — 质量
# ═══════════════════════════════════════════════════════════
content_slide("02  AI使用的优点 — 减少低级错误 & 知识扩展", [
    ("减少低级错误", True, ACCENT_GREEN, 20),
    ("▪ 单位换算、数值代入等人为疏忽大幅减少", False, DARK_GRAY, 16),
    ("▪ 希腊字母/格式统一 — λ γ φ α ψ 全部使用 Unicode 规范字符", False, DARK_GRAY, 16),
    ("▪ 版本管理 v1→v5 自动追踪, 不再有 revB/final/A6_final 等混乱命名", False, DARK_GRAY, 16),
    ("", False, None, 10),
    ("知识扩展", True, ACCENT_GREEN, 20),
    ("▪ 影响线扫描: AI可穷举2/3/4轮布置取包络, 人工容易漏算", False, DARK_GRAY, 16),
    ("▪ 卡轨力/刹车力包络: 多工况自动对比取大值", False, DARK_GRAY, 16),
    ("▪ 非对称截面: 焊接槽钢质心偏移自动计算", False, DARK_GRAY, 16),
], 5)

# ═══════════════════════════════════════════════════════════
#  Slide 6: 错误总览
# ═══════════════════════════════════════════════════════════
content_slide("03  AI易犯的错误 — 5大类15处典型错误", [
    ("3.1  荷载模型理解偏差 — 概念性错误 (吊车台数/横向力分布/卡轨力算法)", True, ACCENT_RED, 17),
    ("3.2  影响线计算错误 — 算法性错误 (轮位分布/控制轮数/扫描上界)", True, ACCENT_RED, 17),
    ("3.3  荷载系数与规范取值 — 参数性错误 (折减系数ψ/动力系数φ/净截面系数)", True, ACCENT_RED, 17),
    ("3.4  结构力学与传力路径 — 力学性错误 (制动桁架斜杆/槽钢质心/纵向弯矩)", True, ACCENT_RED, 17),
    ("3.5  文档与代码错误 — 技术性错误 (拼写/希腊字母/文件命名)", True, ACCENT_RED, 17),
    ("", False, None, 8),
    ("⚠ 以上均为本次项目中实际出现的AI错误, 均需人工发现并纠正", True, ACCENT_ORANGE, 16),
], 6)

# ═══════════════════════════════════════════════════════════
#  Slide 7: 概念性错误
# ═══════════════════════════════════════════════════════════
table_slide("3.1  荷载模型理解偏差 (概念性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [
        ["吊车小车数量", "按20+20=2台小车/台计算", "改为1台小车/台, 20+20指2台吊车"],
        ["中间柱吊车台数", "只算单跨2台", "中间柱承受相邻两跨, 共4台"],
        ["横向力分布", "总力直接加总", "改为每轮刹车力×影响线"],
        ["卡轨力", "α×总轮压 ΣP (高估!)", "改为每轮卡轨力×影响线"],
    ],
    7, col_widths=[2.5, 4.5, 5.3],
    note="核心教训: AI不会自动理解结构布置和传力路径, 工程师必须明确告知工况"
)

# ═══════════════════════════════════════════════════════════
#  Slide 8: 算法性错误
# ═══════════════════════════════════════════════════════════
table_slide("3.2  影响线计算错误 (算法性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [
        ["轮位分布", "固定假设'两跨各2台'", "跨柱布置, 一台轮压柱心, 另一台邻跨紧贴"],
        ["10m跨控制轮数", "只算2轮", "扫描2/3/4轮取包络, 实际3轮控制 (Mk=1703)"],
        ["3轮扫描上界", "L-ws-gap (错误上界)", "应为 L-gap (修正后 Mk: 1484→1703)"],
        ["弯矩取大验证", "轮组固定", "轮压跨中M可能更大, 需额外验证"],
    ],
    8, col_widths=[2.5, 4.5, 5.3],
    note="核心教训: AI倾向简化假设, 工程师须验证所有可能工况并取包络"
)

# ═══════════════════════════════════════════════════════════
#  Slide 9: 参数性错误
# ═══════════════════════════════════════════════════════════
table_slide("3.3  荷载系数与规范取值 (参数性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [
        ["4台行车折减 ψ4", "0.80 (轻中级默认值)", "A6重级应取 0.85"],
        ["2台行车折减 ψ2", "0.90 (轻中级默认值)", "A6重级应取 0.95"],
        ["动力系数 φdyn", "1.05 (A4-A5默认值)", "A6重级应取 1.10"],
        ["净截面系数", "遗漏未考虑", "补充 0.95"],
        ["柱自重", "漏计缀条重量", "补横L80×6+斜L110×8, 约6.5kN"],
        ["梁轨反力", "只算1条轨道梁", "B轴柱顶有2条轨梁, 需×2"],
    ],
    9, col_widths=[2.5, 4.5, 5.3],
    note="核心教训: 系数取值依赖工作级别/吊车类型, AI可能用错默认值, 必须逐项核对规范"
)

# ═══════════════════════════════════════════════════════════
#  Slide 10: 力学性错误
# ═══════════════════════════════════════════════════════════
table_slide("3.4  结构力学与传力路径 (力学性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [
        ["制动桁架斜杆内力", "H直接当轴力, 未除 sinθ", "N = H / sinθ (单斜 Warren桁架)"],
        ["两侧同时取大", "只考虑单侧卡轨力", "中间列柱两侧可同向, 力翻倍"],
        ["槽钢截面特性", "按对称H截面算, 质心偏移错误", "焊接槽钢非对称, 需算质心偏移"],
        ["纵向弯矩", "悬臂柱全弯矩", "有纵向支撑, 仅剩残余约15%"],
    ],
    10, col_widths=[2.5, 4.5, 5.3],
    note="核心教训: 空间双向传力是AI薄弱环节, 结构力学判断必须工程师主导"
)

# ═══════════════════════════════════════════════════════════
#  Slide 11: 技术性错误
# ═══════════════════════════════════════════════════════════
table_slide("3.5  文档与代码错误 (技术性错误)",
    ["错误项", "AI的做法 ✗", "人工纠正 ✓"],
    [
        ["拼写错误", "wheels 反复拼成 wheeels", "应为 wheels (少一个e)"],
        ["希腊字母", "lambda/gamma/phi 英文音译", "改为 λ γ φ 等 Unicode 字符"],
        ["文件命名版本", "A6_final / revB 等不一致后缀", "统一为 _v1 / _v2 / _v3 数字排序"],
    ],
    11, col_widths=[2.5, 5.0, 4.8],
    note="核心教训: 细节格式错误虽不影响计算结果, 但影响专业形象和版本追溯"
)

# ═══════════════════════════════════════════════════════════
#  Slide 12: 关键风险点
# ═══════════════════════════════════════════════════════════
table_slide("04  关键风险点总结",
    ["风险点", "说明"],
    [
        ["1. 荷载建模", "AI不会自动理解结构布置, 需人工明确传力路径和工况"],
        ["2. 影响线包络", "AI倾向简化假设, 工程师须验证所有可能工况并取包络"],
        ["3. 规范参数", "系数取值依赖工作级别、吊车类型等, AI可能用错默认值"],
        ["4. 非对称截面", "槽钢/不等翼缘的截面特性AI可能算错, 必须PKPM复核"],
        ["5. 传力路径", "空间双向传力是AI薄弱环节, 需结构工程师主导判断"],
        ["6. 输出复核", "AI输出必须逐项核实, 不可直接用于出图或施工"],
    ],
    12, col_widths=[2.5, 9.8],
    note=""
)

# ═══════════════════════════════════════════════════════════
#  Slide 13: 最佳实践
# ═══════════════════════════════════════════════════════════
content_slide("05  最佳实践建议 — 7条黄金法则", [
    ("① 人工主导, AI辅助", True, ACCENT_BLUE, 17),
    ("   结构布置、传力路径、荷载工况由工程师确定; AI执行计算和文档生成", False, DARK_GRAY, 14),
    ("② 分步验证", True, ACCENT_BLUE, 17),
    ("   每步计算 (荷载→截面→验算) 先口头确认逻辑, 再让AI生成文档", False, DARK_GRAY, 14),
    ("③ 关键参数明确", True, ACCENT_BLUE, 17),
    ("   工作级别、折减系数、吊车参数在开始前一一确认, 不依赖AI猜测", False, DARK_GRAY, 14),
    ("④ PKPM交叉验证", True, ACCENT_BLUE, 17),
    ("   AI计算结果须用专业软件复核, 尤其是应力比和稳定性", False, DARK_GRAY, 14),
    ("⑤ 影响线须穷举", True, ACCENT_BLUE, 17),
    ("   让AI扫描所有轮数组合 (2/3/4轮), 而非依赖固定假设", False, DARK_GRAY, 14),
    ("⑥ 版本管理", True, ACCENT_BLUE, 17),
    ("   统一命名规则 _v1/_v2, 每次重大修正新建版本", False, DARK_GRAY, 14),
    ("⑦ 希腊字母规范", True, ACCENT_BLUE, 17),
    ("   计算书用 Unicode 希腊字母 (λ γ φ α ψ π σ θ), 符合工程习惯", False, DARK_GRAY, 14),
], 13)

# ═══════════════════════════════════════════════════════════
#  Slide 14: 量化效果
# ═══════════════════════════════════════════════════════════
big_number_slide("06  量化效果", [
    ("8份", "Word计算书"),
    ("~20轮", "计算迭代"),
    ("28%", "省钢幅度"),
    ("~4小时", "总协作时长"),
], 14)

# ═══════════════════════════════════════════════════════════
#  Slide 15: 量化详情
# ═══════════════════════════════════════════════════════════
table_slide("06  量化效果 — 详细数据",
    ["指标", "数据"],
    [
        ["计算书产出", "8份 Word (柱×3 + 梁×2 + 制动桁架×1 + 对比×1 + 详细×1)"],
        ["计算迭代次数", "约20轮 (荷载修正×5, 截面优化×3, 梁影响线×3, 制动桁架×3...)"],
        ["AI错误 / 人工纠正", "约15处概念/算法/参数错误, 均需人工发现"],
        ["截面优化效果", "三柱用钢: 11,706 → 8,069 kg, 省钢 28%"],
        ["单次迭代耗时", "AI计算+出书约30秒, 人工复核约5-15分钟"],
        ["整体协作时长", "约4小时 (含讨论+计算+修正+出书)"],
    ],
    15, col_widths=[3.0, 9.3]
)

# ═══════════════════════════════════════════════════════════
#  Slide 16: 结论
# ═══════════════════════════════════════════════════════════
section_slide("结论", 16, DARK_BLUE)

# add key message on conclusion slide
slide = prs.slides[-1]
add_textbox(slide, Inches(1.5), Inches(4.5), Inches(10), Inches(1.5),
            "AI可大幅提升结构设计效率, 但工程师必须全程主导关键判断。\nAI的错误集中在概念理解、规范取值和影响线包络,\n这些恰恰是结构工程师的核心价值所在。",
            size=18, color=RGBColor(0xBD, 0xC3, 0xC7), align=PP_ALIGN.CENTER)

# ── 保存 ──
output = "AI辅助结构设计实践与反思_汇报PPT.pptx"
prs.save(output)
print(f"Done: {output}")
print(f"Slides: {len(prs.slides)}")
