---
name: generate-report
description: 生成码头钢柱计算书 Word 文档 (python-docx + Unicode 希腊字母 + 完整推导步骤)
triggers:
  - 生成计算书
  - 输出计算书
  - 导出Word
  - 写计算报告
  - 计算书
---

# 计算书生成 Skill

## 触发条件
用户要求生成/导出/写计算书时激活。

## 执行流程

### Step 1: 确定版本号
```python
import glob, re, os
os.chdir(r"e:\projects")
existing = glob.glob("码头钢柱结构计算书_v*.docx")
nums = [int(re.search(r'_v(\d+)', f).group(1)) for f in existing]
next_v = max(nums) + 1 if nums else 1
filename = f"码头钢柱结构计算书_v{next_v}.docx"
print(f"输出文件: {filename}")
```

### Step 2: 编写 Python 脚本生成 Word
使用 `python-docx` 库, 关键规范:
- **编码**: 文件头 `# -*- coding: utf-8 -*-`
- **希腊字母**: 直接用 Unicode 字符 (`λ` `γ` `φ` `α` `β` `ψ` `π` `σ` `θ` `δ` `ε` `η` `μ`)
- **表格**: 三线表风格
- **公式**: 居中等宽字体

模板代码:
```python
# -*- coding: utf-8 -*-
"""码头钢柱结构计算书 — 自动生成"""
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import os

doc = Document()

# 页面设置
section = doc.sections[0]
section.page_width  = Cm(21.0)   # A4
section.page_height = Cm(29.7)

# ── 标题 ──
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("码头重型行车钢柱结构计算书")
run.bold = True
run.font.size = Pt(16)
run.font.name = "宋体"
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── 章节 ──
def add_heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = "黑体"
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    return h

def add_para(text, bold=False, indent=False):
    p = doc.add_paragraph()
    if indent: p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    run.font.size = Pt(11)
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.bold = bold
    return p

def add_table(headers, rows, col_widths=None):
    """三线表"""
    table = doc.add_table(rows=1+len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # 表头
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9)
    # 数据行
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell = table.rows[r+1].cells[c]
            cell.text = str(val)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c > 0 else WD_ALIGN_PARAGRAPH.LEFT
                for run in p.runs:
                    run.font.size = Pt(9)
    doc.add_paragraph()  # 表后空行
    return table

# ── 内容 ──
add_heading("1. 工程概况", 1)
add_para("本工程为码头重型行车钢柱设计，A/B/C/D四轴布置，B/C/D轴设钢柱。", indent=True)

add_heading("2. 设计参数", 1)
add_table(
    ["参数", "符号", "数值", "单位"],
    [
        ["轮压最大值", "Pmax", "400", "kN"],
        ["轮距", "ws", "2.8", "m"],
        ["动力系数", "φdyn", "1.10", "—"],
        ["恒载分项系数", "γG", "1.3", "—"],
        ["活载分项系数", "γQ", "1.5", "—"],
        ["多台折减系数(中列柱)", "ψ4", "0.85", "—"],
        ["多台折减系数(端列柱)", "ψ2", "0.95", "—"],
        ["卡轨力系数", "αsk", "0.10", "—"],
        ["钢材牌号", "—", "Q355B", "—"],
    ]
)

# ... 更多章节按实际计算填充 ...

# ── 保存 ──
doc.save(filename)
print(f"✅ 已生成: {filename}")
```

### Step 3: 执行并确认
```bash
python generate_report_vN.py
```
确认文件生成后告知用户路径和版本号。

### 注意事项
- 每份计算书展开**完整中间推导步骤**
- 表格和公式展开到每一步数值
- 版本号确保不覆盖已有文件
