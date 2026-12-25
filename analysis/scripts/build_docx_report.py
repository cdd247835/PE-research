# -*- coding: utf-8 -*-
"""Build the revised 3-4 page Word report."""
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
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
        tcPr = hdr[i]._tc.get_or_add_tcPr()
        tcPr.append(tcPr.makeelement(qn("w:shd"), {qn("w:fill"): header_fill}))
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            set_cell_text(cells[i], val, size=8.5)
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


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    set_run_font(r, size=10)


doc = Document()
for section in doc.sections:
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

normal = doc.styles["Normal"]
normal.font.name = CN_FONT
normal.font.size = Pt(10)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)
for style_name in ["Heading 1", "Heading 2", "Heading 3", "Title", "Subtitle"]:
    st = doc.styles[style_name]
    st.font.name = CN_FONT
    st._element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("PE给水管材检测数据审计与科研建议（修订版）")
set_run_font(r, size=19, bold=True, color=(31, 41, 55))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("基于 2026-12-24 修改后数据 ｜ 目标：科技核心 ｜ GB/T 13663.2-2018")
set_run_font(r, size=10, color=(107, 114, 128))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("约束：无生产企业工艺参数 ｜ 不做多实验室比对")
set_run_font(r, size=9, color=(107, 114, 128))

doc.add_paragraph()

# 1. summary
doc.add_heading("一、结论摘要", level=1)
for s in [
    "7551 当前灰分已清理：只保留每个规格的最终 3 个重复，均值/修约与重复值一致；上一版的“多轮差异、只取前3、0.060%记0.00”等问题已消除。",
    "7449 灰分仍不能当最终结果：前 3 个样品公式仍错；后 3 个样品与 7551 当前值冲突，按 0.1% 限值判定相反。实物样品已清理，无法复测，按历史数据封存。",
    "7551-160-石英组 0.427% vs 瓷坩埚组 0.060%，但称样量从约 10 g 降到约 2.2—2.5 g，坩埚与称样量混杂；不能直接归因。",
    "历史数据中 0.1% 限值附近有现实样本（7552-50 0.099%、7555-225 0.091%、7554-110 0.085%）；若实物已清理，新样需重新筛选。",
    "回缩率 24 个值只统计 12 个、7553-110/7554-110 编号不一致；静液压 24 个试样全部通过且压力由尺寸计算，不能做寿命/性能预测。",
]:
    add_bullet(doc, s)

# 2. standard table
doc.add_heading("二、GB/T 13663.2-2018 相关限值", level=1)
add_table(
    doc,
    ["项目", "要求", "本数据现状"],
    [
        ("灰分", "≤0.1%", "7551 当前 0.036—0.099%（石英组0.427%除外）；8379/7449 多数>0.1%"),
        ("纵向回缩率", "≤3%", "全部 1.19—2.52%，低于限值"),
        ("断裂伸长率", "≥350%", "记录值均>350%，但含“未断裂”/条件不统一"),
        ("炭黑含量", "2.0%—2.5%", "5 个对比样品中仅 7453（2.14%）在范围内"),
    ],
    widths=[2.6, 3.0, 10.0],
)

# 3. findings table
doc.add_heading("三、修订版数据审计的关键发现", level=1)
rows = [
    ("7551 灰分", "7 个块、每块 3 个重复；均值/修约正确；多数低于 0.1%，3 个接近限值。", "当前版本可作为主课题基础", "保留；不要再混入旧轮次"),
    ("7449 灰分", "前 3 个样品公式错；后 3 个公式正确但与 7551 冲突 2.7—8.8 倍。", "同一编号判定相反", "实物已清理，无法复测；按历史封存"),
    ("石英组", "0.427% vs 瓷坩埚 0.060%；称样量 2.2—2.5 g vs 10 g。", "坩埚/称样量混杂", "阶段 2 配对拆开"),
    ("8379-8383", "均值只取前 3 个；8380-75 有 1.429% 异常值；浅/深差 3.2 倍；多数>0.1%。", "需确认是否同一产品/标准", "暂不并入主设计"),
    ("回缩率", "7551-160/7555-225 的 24 个值只统计 12 个；7553-110 编号待核对。", "均值偏差 0.03—0.10 个百分点", "修正汇总范围；核对编号"),
    ("尺寸", "7553-75、7556-50 的 8 个外径全部超过表内上限；8613 壁厚 325 mm。", "需先排除规格/记录错误", "按标准公差表核对"),
    ("静液压", "24 个试样全部 100 h 通过；压力与公式计算最大差 0.0005 MPa。", "无失效时间/模式", "只做合规/试验条件分析"),
    ("伸长率", "11/39 为未断裂；速度/标距不统一；2 行状态为空；跨样品同值。", "不能直接跨规格比较", "按删失/分层处理"),
    ("炭黑/密度", "5 个样品 r≈0.966；按 2.0—2.5% 仅 7453 在范围内。", "是方法对比样，不是产品总体", "扩充 30+ 样品并用 TGA 标定"),
]
add_table(doc, ["项目", "审计发现", "影响", "建议"], rows, widths=[2.2, 6.6, 4.2, 4.0])

# 4. topics
doc.add_heading("四、推荐选题（按你的约束）", level=1)

doc.add_heading("主课题 A（优先）：单实验室灰分方法与 0.1% 判定风险", level=2)
for s in [
    "问题：0.1% 限值附近，取样位置、称样量、坩埚/空白、灰化程序、日间/人员各占多少？简单接受规则是否会误判？",
    "设计：3 个新收样（低/中/近限值；旧样已清理，需从日常检测中筛选）×3 位置×3 重复；2 种灰化程序×5 对/样品；10 个空白；必要时加做 3 样品×2 称样量×2 坩埚×2 重复。",
    "约束匹配：单实验室、不要工艺参数、不要多实验室；论文写“重复性/中间精密度”，不写“再现性”。",
    "产出：SOP + 不确定度预算 + 0.1% guard band/判定规则 + 方法学论文（科技核心）。",
]:
    add_bullet(doc, s)

doc.add_heading("第二课题 B（可选）：无工艺参数下的 SDR/回缩率抽样研究", level=2)
for s in [
    "问题：控制 SDR 后，口径是否还影响回缩率？批内/批间变异有多大？",
    "设计：固定 SDR 11 比较 25/50/75/110 mm；固定 110 mm 比较 SDR 11/17/21；每条件 3 试样×2 读数；优先 2 批。",
    "约束匹配：拿不到工艺参数，因此不写“工艺—结构—回缩率”机理；做不了平衡取样就降级为探索性/技术报告。",
]:
    add_bullet(doc, s)

doc.add_heading("快速内部报告 C：尺寸偏差对静液压试验条件的影响", level=2)
for s in [
    "用现有 8 点壁厚计算：按最小/平均壁厚的试验压力差约 0.5%—5.6%；环应力不均匀约 1.5%—9.2%。",
    "2 周可完成；不单独投论文，更不要写成“静液压寿命”。",
]:
    add_bullet(doc, s)

doc.add_heading("暂不建议", level=2)
for s in [
    "静液压寿命/MRS：全部通过、无失效时间。",
    "小样本机器学习判级：约 12 个规格，批次/厂家/工艺缺失。",
    "炭黑—密度单独成文：n=5，且多数不在 2.0—2.5% 产品范围。",
    "多实验室比对：条件不允许。",
]:
    add_bullet(doc, s)

# 5. timeline
doc.add_heading("五、建议时间表", level=1)
add_table(
    doc,
    ["时间", "工作", "产出"],
    [
        ("0—2 周", "确认 7449 封存、石英/8379 可得性；完成审计与内部报告 C", "审计报告、Track C 报告"),
        ("2—6 周", "主课题 A 阶段 1：位置 27 次 + 方法配对 30 次 + 空白 10 次", "SOP、原始数据、方差分量"),
        ("6—12 周", "阶段 2（如需要）；不确定度/0.1% 判定风险；论文初稿", "论文初稿、不确定度预算"),
        ("3—6 个月", "第二课题 B 平衡取样与回缩试验（如样品允许）", "论文/技术报告"),
        ("6—12 个月", "长表模板固化；积累 100 批后再考虑多指标诊断", "数据库/后续立项"),
    ],
    widths=[2.5, 9.0, 5.0],
)

# 6. confirm
doc.add_heading("六、需要确认的记录含义", level=1)
for s in [
    "7449 灰分表：实物已清理、无法复测，是否同意按历史/待核实封存？",
    "7551-160-石英/8379-8383：还有实物留样吗？能否复测或只能作历史数据？",
    "8379-8383：是否适用 GB/T 13663.2-2018？是否同一产品/同一批次？",
    "“浅/深”是颜色、表面/芯部还是其它位置？",
    "回缩率表的 7553-110 是否应为 7554-110？",
    "“未断裂”是达到试验上限、未测完，还是试样未断？",
    "7553-75、7556-50 的规格范围来自 GB/T 13663.2-2018 哪个条款？",
    "8610-8615 中的 8615 是否漏录？管件灰分表的 7551-160 是管材复测还是模板拷贝？",
]:
    add_bullet(doc, s)

# 7. files
doc.add_heading("七、详细文件", level=1)
add_table(
    doc,
    ["文件", "内容"],
    [
        ("00—05 Markdown 报告", "数据审计（22 条发现）、回顾性分析、Track C、主课题 A/B 方案、样品清理补充说明"),
        ("data/ + figures/ + templates/", "608 行长表、7551/7449 版本对照、3 张 SVG 图、记录模板"),
    ],
    widths=[7.0, 9.5],
)

section = doc.sections[0]
footer = section.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr = fp.add_run("PE给水管材数据审计与科研建议（修订版） ｜ 2026-12-24")
set_run_font(fr, size=8, color=(156, 163, 175))

doc.save(OUT)
print("wrote", OUT)
