# -*- coding: utf-8 -*-
"""Build a concise Word report from the audit findings."""
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(r"D:\质检院\research")
OUT = ROOT / "analysis" / "PE给水管材数据审计与科研建议.docx"

CN_FONT = "Microsoft YaHei"


def set_run_font(run, name=CN_FONT, size=None, bold=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def set_cell_text(cell, text, size=9, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(str(text))
    set_run_font(r, size=size, bold=bold)


def add_table(doc, headers, rows, widths=None, header_fill="E8EEF7"):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_text(hdr[i], h, size=9, bold=True)
        # light header shading
        tcPr = hdr[i]._tc.get_or_add_tcPr()
        shd = tcPr.makeelement(qn("w:shd"), {qn("w:fill"): header_fill})
        tcPr.append(shd)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            set_cell_text(cells[i], val, size=8.5)
    # Keep each row intact and repeat the header row across pages.
    for idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
    if widths:
        for row in table.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return table


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    set_run_font(r, size=10)


doc = Document()

# page setup
for section in doc.sections:
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

# base styles
normal = doc.styles["Normal"]
normal.font.name = CN_FONT
normal.font.size = Pt(10)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)
for style_name in ["Heading 1", "Heading 2", "Heading 3", "Title", "Subtitle"]:
    st = doc.styles[style_name]
    st.font.name = CN_FONT
    st._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)

# title
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("PE给水管材检测数据审计与科研选题建议")
set_run_font(r, size=20, bold=True, color=(31, 41, 55))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("基于 5 个实验工作簿的只读审计 ｜ 2026-12-24")
set_run_font(r, size=10.5, color=(107, 114, 128))

doc.add_paragraph()

# 1. summary
doc.add_heading("一、结论摘要", level=1)
summary = [
    "现有数据最适合做“测量系统与质量诊断”研究：灰分方法学、纵向回缩率 SDR/壁厚效应、尺寸—静液压试验条件。",
    "7449 工作簿的灰分公式用错分母，7551-7555 灰分被低估约 6—8 倍；这批灰分不能直接使用。",
    "同一编号的灰分在不同轮次/分区之间差异很大（8 组轮次配对中 6 组相差 >2 倍）；部分均值只取前 3 个重复。",
    "静液压 24 个试样全部 100 h 通过，且压力由尺寸计算；它只能支持合规通过记录，不能做寿命/性能预测。",
    "纵向回缩率低 SDR 组更高，但口径、SDR、批次混杂；适合做第二课题，必须先平衡取样。",
]
for s in summary:
    add_bullet(doc, s)

# 2. key findings table
doc.add_heading("二、数据审计的关键发现", level=1)
rows = [
    ("灰分公式", "7449 灰分表除以空坩埚质量，而非试样质量；6 个样品全部复现。", "7551-7555 灰分被低估约 6—8 倍", "该表作废/重算，不并入统计"),
    ("灰分轮次", "同编号多轮结果差异大；8 组配对中 6 组 >2 倍；最大约 8.8 倍。", "方法/轮次/批次的影响远大于重复性", "确认 new 含义；前瞻配对试验"),
    ("灰分均值", "6 个块只取前 3 个重复；7555-225 第 4 个值未编号、未计入。", "结果可复现性/透明度不足", "区分标准平行样与额外检查样"),
    ("灰分修约", "3 处修约值与均值不符（如 0.060% 记 0.00）。", "影响低值报告/合格判定", "统一修约/报告规则；低值写 <LOD"),
    ("回缩率汇总", "7551-160、7555-225 的均值/最大值只统计 24 个值中的 12 个。", "均值偏差约 0.03—0.10 个百分点", "修正汇总范围；用全部值重算"),
    ("回缩率列序", "L0/L1 在不同块中相反；7553-110 与 7554-110 编号不一致。", "公式/样品对应关系易错", "统一表头；核对称号"),
    ("尺寸", "7553-75、7556-50 的 8 个外径全部超过表内上限；8613 壁厚出现 325 mm。", "需先排除记录/规格错误", "核对标准/合同/量具；保留异常标记"),
    ("静液压", "24 个试样全部通过；压力与公式计算值最大差 0.0005 MPa。", "无失效时间/模式，不能做寿命", "只做合规/试验条件分析"),
    ("伸长率", "速度/标距不统一；11/39 为未断裂；2 行状态为空；跨样品同值。", "不能直接做跨规格比较", "作为测量系统/删失数据处理"),
    ("炭黑/密度", "5 个样品 r≈0.966，但标签含义不明、n 太小。", "只能作方法线索", "扩充 30+ 样品并用 TGA 标定"),
]
add_table(doc, ["项目", "审计发现", "影响", "建议"], rows, widths=[2.2, 6.2, 4.0, 4.0])

# 3. topics
doc.add_heading("三、推荐选题", level=1)

doc.add_heading("主课题 A（优先）：灰分测定的取样/灰化稳健性与判定风险", level=2)
for s in [
    "问题：低灰分区，位置、称样量、坩埚/空白、灰化程序、重复测量各占多少？限值附近误判风险多大？",
    "设计：3 个样品×3 个位置×3 重复；同一样品 2 种灰化程序配对 5 对；10 个全程序空白；必要时加做 3 个样品×2 称样量×2 坩埚×2 重复。",
    "产出：SOP + 不确定度预算 + guard band/判定规则 + 方法学论文。",
    "先做：约 67 次灰分测定（6—9 炉，2—3 周）。",
]:
    add_bullet(doc, s)

doc.add_heading("第二课题 B：纵向回缩率的 SDR/壁厚效应", level=2)
for s in [
    "问题：控制 SDR 后，口径是否还影响回缩率？批次/材料差异是否仍存在？",
    "设计：固定 SDR 11 比较 25/50/75/110 mm；固定 110 mm 比较 SDR 11/17/21；每条件 3 试样×2 读数；优先 2 批。",
    "产出：论文/技术报告；如果无法平衡取样，降级为探索性分析。",
]:
    add_bullet(doc, s)

doc.add_heading("快速内部报告 C：尺寸偏差对静液压试验条件的影响", level=2)
for s in [
    "用现有 8 点壁厚计算：按最小壁厚与按平均壁厚的试验压力差约 0.5%—5.6%；环应力不均匀约 1.5%—9.2%。",
    "适合 2 周内完成内部报告；不建议单独投论文，更不要写成“静液压寿命”。",
]:
    add_bullet(doc, s)

doc.add_heading("暂不建议", level=2)
for s in [
    "灰分/尺寸预测静液压寿命：全部通过、无失效时间。",
    "小样本机器学习判级：约 12 个规格，批次/厂家/工艺缺失。",
    "炭黑—密度单独成文：n=5，需扩充并用 TGA 标定。",
]:
    add_bullet(doc, s)

# 4. next steps
doc.add_page_break()
doc.add_heading("四、建议时间表", level=1)
rows = [
    ("0—2 周", "确认标签/规格/标准；完成数据审计与内部报告 C", "审计报告、Track C 报告"),
    ("2—6 周", "主课题 A 阶段 1：位置 27 次 + 方法配对 30 次 + 空白 10 次", "SOP、原始数据、初步方差分量"),
    ("6—12 周", "主课题 A 阶段 2（如需要）；不确定度/判定风险；论文初稿", "论文初稿、不确定度预算"),
    ("3—6 个月", "第二课题 B 平衡取样与回缩试验", "论文/技术报告"),
    ("6—12 个月", "长表模板固化；积累 100 批后再考虑多指标诊断", "数据库/后续立项"),
]
add_table(doc, ["时间", "工作", "产出"], rows, widths=[2.5, 9.0, 5.0])

# 5. confirm
doc.add_heading("五、需要确认的记录含义", level=1)
for s in [
    "“new”是复测、新方法还是新批次？",
    "“浅/深”是颜色、表面/芯部还是其它取样位置？",
    "“双光/双糙 1.5/2 mm”是表面状态、样品类型还是工艺条件？",
    "回缩率表的 7553-110 是否应为 7554-110？",
    "“未断裂”是达到试验上限、未测完，还是试样未断？",
    "7553-75、7556-50 的规格范围来自哪个产品标准/合同？",
    "8610-8615 中的 8615 是否漏录？管件灰分表的 7551-160 是管材复测还是模板拷贝？",
]:
    add_bullet(doc, s)

# 6. files
doc.add_heading("六、详细文件", level=1)
rows = [
    ("00_data_audit.md", "完整数据审计（20 条发现、表格、图）"),
    ("01_exploratory_summary.md", "回顾性分析：灰分、回缩率、尺寸、伸长率、炭黑"),
    ("02_trackC_dimension_hydrostatic.md", "尺寸—静液压内部报告"),
    ("03_trackA_ash_protocol.md", "主课题前瞻方案"),
    ("04_trackB_reversion_protocol.md", "第二课题方案"),
    ("data/measurements_long.csv", "628 行合并长表（含来源行/列）"),
    ("figures/", "3 张 SVG 图"),
    ("templates/", "前瞻试验记录模板"),
]
add_table(doc, ["文件", "内容"], rows, widths=[7.0, 9.5])

doc.add_paragraph()
p = doc.add_paragraph()
r = p.add_run("说明：本报告是探索性/审计性工作，不是确认性统计；现有样本量、批次信息和试验条件不足以做行业外推或因果推断。所有标准号/限值/试验条件在执行前需与现行有效标准核对。")
set_run_font(r, size=8.5, color=(107, 114, 128))

# footer
section = doc.sections[0]
footer = section.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("PE给水管材数据审计与科研建议 ｜ 2026-12-24")
set_run_font(fr, size=8, color=(156, 163, 175))

doc.save(OUT)
print("wrote", OUT)
