# -*- coding: utf-8 -*-
"""08_report.py：生成 202471023 孙思怡 题目G 分析报告 DOCX。"""
from pathlib import Path
import json
import argparse
from docx import Document
from docx.shared import Cm, Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parents[2]
OUT = BASE / "04_报告"
OUT.mkdir(parents=True, exist_ok=True)
FIG = OUT / "图表"

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
TEAL = RGBColor(0x2A, 0x7F, 0x7F)
GRAY = RGBColor(0x66, 0x6F, 0x6F)
LIGHT = RGBColor(0x8A, 0x9A, 0x9A)
BODY_FONT = "Noto Serif CJK SC"
HEAD_FONT = "Noto Sans CJK SC"

TITLE = "跨境电商选品与商品生命周期分析助手"
SUBTITLE = "——三平台 18 个月的口径治理、选品评分与变更响应"


def set_run_font(run, name, size=None, bold=None, color=None, italic=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    if size: run.font.size = Pt(size)
    if bold is not None: run.bold = bold
    if italic is not None: run.italic = italic
    if color is not None: run.font.color.rgb = color


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for k, v in (("top", top), ("bottom", bottom), ("start", left), ("end", right)):
        el = OxmlElement(f"w:{k}")
        el.set(qn("w:w"), str(v))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def set_table_borders(table, color="D5DEDE", sz=4):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def no_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)


def add_page_field(paragraph):
    run = paragraph.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = " PAGE "
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    fld3 = OxmlElement("w:fldChar"); fld3.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2); run._r.append(t); run._r.append(fld3)
    set_run_font(run, "Noto Serif CJK SC", 9, False, LIGHT)


def para_border_bottom(p, color="1F3A5F", sz=8):
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "4"); bottom.set(qn("w:color"), color)
    pBdr.append(bottom); pPr.append(pBdr)


def body_para(doc, text, lead=None, first_indent=True, size=10.5, after=3, before=0, line=1.38, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if first_indent:
        pf.first_line_indent = Cm(0.74)
    if lead:
        r = p.add_run(lead)
        set_run_font(r, BODY_FONT, size, True, NAVY)
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, size, False, RGBColor(0x22, 0x2A, 0x2A))
    return p


def bullet_para(doc, text, lead=None, size=10.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.74)
    pf.first_line_indent = Cm(-0.37)
    pf.line_spacing = 1.32
    pf.space_after = Pt(2)
    r = p.add_run("• ")
    set_run_font(r, BODY_FONT, size, False, TEAL)
    if lead:
        r = p.add_run(lead)
        set_run_font(r, BODY_FONT, size, True, NAVY)
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, size, False, RGBColor(0x22, 0x2A, 0x2A))
    return p


def h1(doc, text, page_break=False):
    p = doc.add_paragraph()
    if page_break:
        p.paragraph_format.page_break_before = True
    pf = p.paragraph_format
    pf.space_before = Pt(10)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, HEAD_FONT, 15, True, NAVY)
    para_border_bottom(p, "C9D6D6", 6)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after = Pt(3)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, HEAD_FONT, 12.5, True, NAVY)
    return p


def h3(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(5)
    pf.space_after = Pt(2)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, HEAD_FONT, 10.8, True, TEAL)
    return p


def add_figure(doc, filename, caption, width_cm=15.6, source=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIG / filename), width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(5)
    r = cap.add_run(caption)
    set_run_font(r, HEAD_FONT, 8.8, False, GRAY)
    if source:
        s = doc.add_paragraph()
        s.alignment = WD_ALIGN_PARAGRAPH.CENTER
        s.paragraph_format.space_after = Pt(6)
        rr = s.add_run(source)
        set_run_font(rr, BODY_FONT, 7.8, False, LIGHT)


def add_core_table(doc, kpi):
    # 表题
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.space_before = Pt(5)
    cap.paragraph_format.space_after = Pt(3)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run("表 1　基础期核心指标（2025-06—2026-11，按订单月归属）")
    set_run_font(r, HEAD_FONT, 9.4, True, NAVY)

    plats = ["Shopee-SG", "Amazon-US", "TikTokShop-UK"]
    p = {x["platform"]: x for x in kpi["platforms"]}
    v1 = kpi["v1"]
    rows = [
        ("GMV（万元）", [v1["gmv"] / 1e4] + [p[x]["gmv"] / 1e4 for x in plats], 2),
        ("净 GMV（万元）", [v1["net_gmv"] / 1e4] + [p[x]["net_gmv"] / 1e4 for x in plats], 2),
        ("贡献（万元）", [v1["contrib"] / 1e4] + [p[x]["contrib"] / 1e4 for x in plats], 2),
        ("贡献率", [v1["margin"]] + [p[x]["margin"] for x in plats], 2),
        ("广告占比", [v1["ad_share"]] + [p[x]["ad_share"] for x in plats], 2),
        ("退款率（件数）", [v1["refund_rate_units"]] + [p[x]["refund_rate_units"] for x in plats], 2),
        ("销量（件）", [v1["units"]] + [p[x]["units"] for x in plats], 0),
    ]
    table = doc.add_table(rows=1 + len(rows), cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(4.25), Cm(3.05), Cm(3.05), Cm(3.05), Cm(3.05)]
    set_table_borders(table)
    hdr = table.rows[0]
    labels = ["指标", "合计", "Shopee-SG", "Amazon-US", "TikTokShop-UK"]
    for i, (c, label) in enumerate(zip(hdr.cells, labels)):
        c.width = widths[i]
        shade(c, "1F3A5F")
        cell_margins(c, 70, 70, 80, 80)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i else WD_ALIGN_PARAGRAPH.LEFT
        r = c.paragraphs[0].add_run(label)
        set_run_font(r, HEAD_FONT, 8.8, True, RGBColor(0xFF, 0xFF, 0xFF))
    for ri, (name, vals, nd) in enumerate(rows, 1):
        row = table.rows[ri]
        row.height = Cm(0.55)
        for ci, val in enumerate([name] + vals):
            cell = row.cells[ci]
            cell.width = widths[ci]
            cell_margins(cell, 50, 50, 80, 80)
            if ri % 2 == 0:
                shade(cell, "F3F7F7")
            pcell = cell.paragraphs[0]
            pcell.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.CENTER
            if ci == 0:
                txt = str(val)
            elif isinstance(val, float) and name not in ("贡献率", "广告占比", "退款率（件数）"):
                txt = f"{val:,.{nd}f}"
            elif name in ("贡献率", "广告占比", "退款率（件数）"):
                txt = f"{val*100:.2f}%"
            else:
                txt = f"{val:,.0f}"
            rr = pcell.add_run(txt)
            set_run_font(rr, BODY_FONT, 8.3, ci == 0, RGBColor(0x22, 0x2A, 0x2A) if ci else NAVY)
    # 表注
    note = doc.add_paragraph()
    note.paragraph_format.space_before = Pt(2)
    note.paragraph_format.space_after = Pt(5)
    rr = note.add_run("注：GMV 按订单日汇率逐笔折算；退款回原订单月；贡献 = 净 GMV − 发货成本 − 广告费。数据来源：sales_clean.csv、returns_clean.csv。")
    set_run_font(rr, BODY_FONT, 7.8, False, LIGHT)


def cell_bottom_border(cell, color="000000", sz=6):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "0")
    bottom.set(qn("w:color"), color)
    tcBorders.append(bottom)


def cover_cell_text(cell, text, size=12.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
                    color=RGBColor(0, 0, 0), font=BODY_FONT):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    set_run_font(r, font, size, bold, color)


def table_left_indent(table, cm):
    tblPr = table._tbl.tblPr
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(int(cm * 567)))
    ind.set(qn("w:type"), "dxa")
    tblPr.append(ind)


def set_table_width(table, cm):
    tblPr = table._tbl.tblPr
    tblW = tblPr.first_child_found_in("w:tblW")
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(int(cm * 567)))
    tblW.set(qn("w:type"), "dxa")


def cover(doc):
    """按学院大作业封面模板排版：校名、学年、题目、学生信息、评分标准表。"""
    # 校名
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    logo = OUT / "素材" / "校名.png"
    if logo.exists():
        p.add_run().add_picture(str(logo), width=Cm(7.4))

    # 学年
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("2026—2027 学年（1）学期")
    set_run_font(r, BODY_FONT, 15, False, RGBColor(0, 0, 0))

    # 大作业名称
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(13)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run("大作业名称：")
    set_run_font(r, BODY_FONT, 13.5, True, RGBColor(0, 0, 0))
    r = p.add_run("题目 G 跨境电商选品与商品生命周期分析助手")
    set_run_font(r, BODY_FONT, 13.5, True, RGBColor(0, 0, 0))

    # 学生信息
    info = [
        ("姓　　名：", "孙思怡"),
        ("年　　级：", "24 级"),
        ("专业班级：", "24 级电商（商务智能方向）班"),
        ("学　　号：", "202471023"),
        ("指导教师：", "孙智广"),
    ]
    table = doc.add_table(rows=len(info), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    no_table_borders(table)
    table_left_indent(table, 3.8)
    widths = [Cm(2.8), Cm(8.0)]
    for idx, w in enumerate(widths):
        table.columns[idx].width = w
    set_table_width(table, 10.8)
    for row in table.rows:
        row.height = Cm(1.25)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for idx, w in enumerate(widths):
            row.cells[idx].width = w
    for ri, (label, value) in enumerate(info):
        lc, vc = table.cell(ri, 0), table.cell(ri, 1)
        cover_cell_text(lc, label, 13.5, False, WD_ALIGN_PARAGRAPH.RIGHT)
        cover_cell_text(vc, value, 13.5, False, WD_ALIGN_PARAGRAPH.LEFT)
        vc.paragraphs[0].paragraph_format.left_indent = Cm(0.0)
        cell_bottom_border(vc, "000000", 6)

    # 评分标准表
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(38)
    p.paragraph_format.space_after = Pt(2)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # 用空段落只承担间距，不显示文字

    rows = [
        ("数据/文档预处理", "15"),
        ("规则/口径设计", "15"),
        ("应用实现与调优", "25"),
        ("评测与分析", "20"),
        ("报告结构与表达", "15"),
        ("创新性与业务价值", "10"),
    ]
    rubric = doc.add_table(rows=len(rows) + 2, cols=4)
    rubric.alignment = WD_TABLE_ALIGNMENT.CENTER
    rubric.autofit = False
    set_table_borders(rubric, "000000", 6)
    widths = [Cm(6.2), Cm(3.4), Cm(3.2), Cm(3.2)]
    for idx, w in enumerate(widths):
        rubric.columns[idx].width = w
    set_table_width(rubric, 16.0)
    for row in rubric.rows:
        row.height = Cm(0.681)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for idx, w in enumerate(widths):
            row.cells[idx].width = w
    headers = ["评分标准", "各项标准满分", "学生得分", "总分"]
    for ci, text in enumerate(headers):
        cover_cell_text(rubric.cell(0, ci), text, 9.5, True)
    for ri, (name, score) in enumerate(rows, start=1):
        cover_cell_text(rubric.cell(ri, 0), name, 9.0, False)
        cover_cell_text(rubric.cell(ri, 1), score, 9.0, False)
        cover_cell_text(rubric.cell(ri, 2), "", 9.0, False)
    # 总分列纵向合并（表头 + 6 个评分项）
    total_cell = rubric.cell(0, 3)
    for ri in range(1, len(rows) + 1):
        total_cell = total_cell.merge(rubric.cell(ri, 3))
    cover_cell_text(total_cell, "总分", 9.5, True)
    total_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    total_cell.paragraphs[0].paragraph_format.space_before = Pt(2)

    # 备注行合并
    note_row = len(rows) + 1
    note_cell = rubric.cell(note_row, 0)
    for ci in range(1, 4):
        note_cell = note_cell.merge(rubric.cell(note_row, ci))
    cover_cell_text(note_cell, "备注：如有大段抄袭或雷同文章均为不合格", 9.0, True, WD_ALIGN_PARAGRAPH.LEFT)
    note_cell.paragraphs[0].paragraph_format.left_indent = Cm(0.12)

    # 表下注
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.1)
    r = p.add_run("注：评分标准和各项标准满分仅供教师参考")
    set_run_font(r, BODY_FONT, 9.0, False, RGBColor(0, 0, 0))


TOC_ENTRIES = [
    ("摘　要", "摘要"),
    ("一、总体介绍", "一、总体介绍"),
    ("（一）项目背景与目标", "（一）项目背景与目标"),
    ("（二）数据来源与范围", "（二）数据来源与范围"),
    ("（三）技术路线与交付物", "（三）技术路线与交付物"),
    ("二、数据分析", "二、数据分析"),
    ("（一）数据体检：先确认能不能算", "（一）数据体检：先确认能不能算"),
    ("（二）八张口径卡与清洗规则", "（二）八张口径卡与清洗规则"),
    ("（三）指标定义与人工基准", "（三）指标定义与人工基准"),
    ("（四）生命周期与选品评分", "（四）生命周期与选品评分"),
    ("三、数据可视化", "三、数据可视化"),
    ("（一）图表体系", "（一）图表体系"),
    ("（二）六张图的读法", "（二）六张图的读法"),
    ("四、运行结果及总结分析", "四、运行结果及总结分析"),
    ("（一）平台与价格带：差距在广告", "（一）平台与价格带：差距在广告"),
    ("（二）生命周期与评分卡：14 个加码、39 个清仓", "（二）生命周期与评分卡：14 个加码、39 个清仓"),
    ("（三）退款、停售与尾货", "（三）退款、停售与尾货"),
    ("（四）五条洞察与建议", "（四）五条洞察与建议"),
    ("（五）变更响应与结论稳定性", "（五）变更响应与结论稳定性"),
    ("（六）局限与后续", "（六）局限与后续"),
    ("五、感想及体会", "五、感想及体会"),
]


def toc(doc, page_map):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run("目　录")
    set_run_font(r, HEAD_FONT, 18, True, NAVY)

    for label, key in TOC_ENTRIES:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_after = Pt(3 if key.startswith("（") else 5)
        pf.line_spacing = 1.25
        pf.left_indent = Cm(0.0 if not key.startswith("（") else 0.55)
        pf.tab_stops.add_tab_stop(Cm(15.8), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        r = p.add_run(label)
        bold = not key.startswith("（")
        set_run_font(r, HEAD_FONT if bold else BODY_FONT, 11 if bold else 10.2, bold,
                     NAVY if bold else RGBColor(0x33, 0x3B, 0x3B))
        r = p.add_run("\t" + str(page_map.get(key, "—")))
        set_run_font(r, BODY_FONT, 10.2, False, GRAY)


def body(doc, kpi):
    # 摘要
    h1(doc, "摘　要", page_break=True)
    body_para(doc, "本报告以澜途出海在 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台的 2025 年 6 月至 2026 年 11 月销售数据为基础样本，回答管理层最关心的三个问题：哪些商品加码、哪些清仓、广告预算往哪里投。分析先做数据体检，再用八张口径卡固定汇率时点、退款归属、同款异码、退款截断、库存缺失、成本口径、生命周期与评分权重，随后用六维评分卡把 60 个标准 SKU 拆成 180 个平台×SKU 决策单元。基础期 GMV 为 1,338.63 万元，净 GMV 1,290.21 万元，贡献 666.45 万元，贡献率 51.65%。结果显示：平台贡献率差 3.13 个百分点，品类结构只能解释 0.02 个百分点，广告强度才是主因；50—100 元价格带以 7.31% 的 GMV 消耗 16.77% 的广告，是效率黑洞；5 个停售 SKU 仍贡献 7.79% 的毛利；15 个成长商品中只有 12 个是真增长；2026 年 12 月后的 TikTok 增量只是覆盖不对称，不能当作业务加速。最终给出 14 个加码、81 个维持、46 个观察、39 个清仓的平台×SKU 动作。", first_indent=True)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    r = p.add_run("关键词：")
    set_run_font(r, HEAD_FONT, 10.5, True, NAVY)
    r = p.add_run("跨境电商；选品；商品生命周期；口径治理；贡献率；变更响应")
    set_run_font(r, BODY_FONT, 10.5, False, RGBColor(0x22, 0x2A, 0x2A))
    body_para(doc, "报告按五部分展开：总体介绍、数据分析、数据可视化、运行结果及总结分析、感想及体会；文末附交付物与复现索引，便于按图索骥地核对数字。", first_indent=True)

    # 一、总体介绍
    h1(doc, "一、总体介绍", page_break=True)
    h2(doc, "（一）项目背景与目标")
    body_para(doc, "澜途出海同时经营三个站点，SKU 多、价格带跨度大、平台流量成本不同。管理层不需要更多报表，而是要在下一次预算会前回答三个具体问题：哪些商品继续加码、哪些停止补货、广告预算从哪个平台挪到哪个平台。")
    body_para(doc, "本项目的目标不是把图做漂亮，而是把“选品”拆成可复核的决策链：先定义口径，再算指标，再评分，再做变更响应，最后把结论放进一个能按平台、品类、生命周期和月份联动的看板。报告里的每个关键数字都能回到逐笔销售表或中间结果 CSV。")
    body_para(doc, "执行中守住三条红线：第一，不能用最新汇率把 18 个月一次性折算；第二，退款不能记在退款发生月；第三，P005B 与 P005 必须先做同一性判断再合并。三条红线分别对应汇率时点、退款归属和同款异码，后文的口径卡会逐条说明。")

    h2(doc, "（二）数据来源与范围")
    body_para(doc, "数据来自期末大作业交付包（修订版，20261207）题目 G 素材包：products 61 行、sales_daily 5,772 行、fx_rates 2,097 行、inventory 720 行、returns 402 行；第三步增量 sales_daily_tiktok_ext 953 行、fx_rates_ext 270 行。销售日期从 2025-06-01 到 2026-11-30，覆盖 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台和六个品类。")
    body_para(doc, "基础期口径 v1 锁定 2025-06-01—2026-11-30，共 18 个月；全期口径 v2 延伸到 2027-02-28，共 21 个月，但 2026-12 之后只有 TikTokShop-UK。这个覆盖差异决定了 v2 只能回答“规模有多大”，不能回答“哪个平台效率更高”。另外采集了 5 条公开平台价格作旁证，不进入主指标；TikTok Shop UK 公开页受地区与登录限制，未采集，也不编造价格。")

    h2(doc, "（三）技术路线与交付物")
    body_para(doc, "处理链路按“原始数据→清洗层→指标层→图表与看板→报告”组织，脚本依次为 01_prepare、02_hand_baseline、03_metrics、04_process、05_charts、06_hand_image、07_dashboard、08_report。清洗层输出逐笔销售、退货、商品、库存、汇率五张干净表；指标层输出平台、品类、价格带、月度、商品、平台×SKU 评分、生命周期、退款原因、汇率对照和变更响应等中间结果。")
    body_para(doc, "交付物包括：8—12 页分析报告、单文件离线看板、8 张口径卡、P003 手算工作簿、7 行对账表、180 行选品评分卡、5 条结论稳定性表、5 条 AI 纠错记录、5 条平台采集记录、3 条假设检验、5 条洞察、12 条决策日志、清洗规则说明、一页纸摘要和演讲稿。看板不依赖外部 CDN，断网也能打开。")

    # 二、数据分析
    h1(doc, "二、数据分析")
    h2(doc, "（一）数据体检：先确认能不能算")
    body_para(doc, "先检查主键与关联：sales 的 sale_id 5,772 个唯一值；returns 的 return_id 402 个唯一值，402 条退货全部能通过 sale_id 回联销售；fx 的 date+currency 2,097 个唯一组合，销售行汇率缺失 0 行。金额恒等式 revenue_local = units × unit_price_local 的最大差异为 2.27×10⁻¹³，属于浮点误差，不是业务差异。")
    body_para(doc, "销量为 0 的记录共 62 条：基础期 3 条，延展期 59 条。保留这些记录，但不让它们进入销量和贡献计算。退货原因原值有 7 类，归并后为 5 类：物流损坏 88 条、不喜欢 83 条、重复下单 82 条、尺码 76 条、质量 73 条；其中“七天无理由”并入不喜欢，“质量问题”并入质量。270/402 条退货的退款月与订单月不同，占 67.16%，所以退款归属不是小问题。")
    body_para(doc, "库存只有 40 个 SKU 的 18 个月末快照，最新快照 2026-11-22；P041—P060 共 20 个 SKU 没有快照，占基础期 GMV 的 32.23%（4,314,695.43 元）。这 20 个 SKU 的周转判断不可用，后文评分时统一给中性 50 分，不插值、不补零。")
    body_para(doc, "P005B 与 P005 的名称、成本 47.77 元、标准售价 86.09 元、品类四项一致，编码只差 B 后缀，按同一商品处理，标准 SKU 从 61 个降到 60 个。合并后 P005 的 GMV 为 203,993.60 元、贡献 58,955.20 元；不合并时 P005B 单独 116,511.48 元、P005 只有 87,482.12 元，同一商品会被拆成两段。")

    h2(doc, "（二）八张口径卡与清洗规则")
    body_para(doc, "八张口径卡不是装饰，而是把“可以争议的选择”提前写死，避免报告与看板各算一套。")
    body_para(doc, "订单日汇率逐笔折算，月末汇率只做对照。基础期 GMV 13,386,304.25 元；月末法 13,345,732.26 元，差 −40,571.99 元（−0.30%），平台排序不变。", lead="K1 汇率时点：")
    body_para(doc, "退款回原订单月，退款发生月只做 v1 对照。2026-10 退款件数从退款月口径的 269 件降到订单月口径的 147 件，退款金额从 51,904.70 元降到 29,749.00 元；2026-12 从 104.17 件降到 0 件；全年总量不变。", lead="K2 退款归属：")
    body_para(doc, "P005B 并入 P005，标准 SKU 61→60；映射表保留在 products_clean.csv 的 raw_codes 字段。合并的依据是名称、成本、售价、品类四项一致，而不是编码看起来像。", lead="K3 同款异码：")
    body_para(doc, "同一 sale_id 的退货件数超过销量时，按销量等比例截断。11 个 sale_id 被截断，退款件数 2,859→2,806 件，退款金额 491,184.15→484,228.50 元，影响约 0.07 个百分点。删除异常会丢失原因结构，保留原值又会虚增退款率，截断是折中。", lead="K4 退款截断：")
    body_para(doc, "P041—P060 缺失库存不插值、不补零，标记 inv_missing，评分周转维度给中性 50 分。20 个 SKU 占基础期 GMV 32.23%，这部分排名存在不确定性，报告在结论里明确标注。", lead="K5 库存缺失：")
    body_para(doc, "成本按发货件计，退货不冲减。COGS 为 5,409,211.67 元；若按净件成本 5,212,097.11 元，贡献会被高估 197,114.56 元，贡献率从 51.65% 升到 53.18%。数据没有退货品状态（可二次销售还是报废），保守把退货成本留在贡献里。", lead="K6 成本口径：")
    body_para(doc, "生命周期锁定 18 个月同口径：近 3 月月均销量低于 10 件判衰退；近 3 月/前 3 月≥1.15 且达到峰值 3 月均值的 70% 判成长；环比<0.70 或不足峰值 45% 判衰退；其余为成熟。另设恢复标记：近 3 月低于首 6 月均值的 95% 视为低基数恢复，不直接当成长。", lead="K7 生命周期：")
    body_para(doc, "评分权重为贡献率 30%、净 GMV 20%、成长 20%、退款 15%、广告 10%、库存 5%。动作规则：非在售或评分<40 直接清仓；衰退且评分<50 清仓；成长/成熟且评分≥78、贡献率≥50%、广告≤8% 才加码，库存<15 天先观察；评分≥55 维持；其余观察。", lead="K8 评分权重：")

    h2(doc, "（三）指标定义与人工基准")
    body_para(doc, "GMV = 销量 × 当地单价 × 订单日汇率；净 GMV = GMV − 退款；贡献 = 净 GMV − 发货成本 − 广告；贡献率 = 贡献 ÷ 净 GMV；广告占比 = 广告 ÷ GMV；退款率（件数）= 退款件数 ÷ 销量。所有比率都写清分母，避免“广告/净 GMV”“退款/GMV”这类口径混用。")
    body_para(doc, "人工基准选 P003 / Amazon-US / 2025-09：9 笔销售、149 件，销售额 USD 5,731.31，按订单日汇率折 GMV 41,359.75 元；广告 USD 602.52，折 4,351.35 元，广告占比 10.52%。退款月口径 0 件、0.00%；订单月口径 3 件、2.013%，退款金额 862.83 元、金额率 2.086%。月末汇率法 GMV 41,477.49 元，比订单日法高 117.74 元。")
    body_para(doc, "两笔退货分别是 R0401/S005765（2 件，不喜欢）和 R0402/S005768（1 件，质量），都在 2025-10 退货，按订单月回填到 2025-09。7 行对账（销售笔数、件数、GMV、广告占比、退款月率、订单月率、退款金额率）的手算值、工具值、报告值差异全部为 0，说明后面的汇总不是“拍出来的”。")

    h2(doc, "（四）生命周期与选品评分")
    body_para(doc, "按商品级 18 个月销量矩阵计算，60 个标准 SKU 中导入期 0 个、成长 15 个、成熟 31 个、衰退 14 个。15 个成长商品里有 3 个只是低基数恢复（P022、P035、P045），真正高于首 6 月均值的只有 12 个。若只用“近 3 月/前 3 月”环比，会有 21 个被判成长，其中 6 个峰值比不足 0.70；加上峰值比和最低销量约束后，成长数降到 15 个，规则更保守。")
    body_para(doc, "评分在平台×SKU 层做，共 180 行。贡献率和净 GMV 决定“值不值得留”，成长决定“有没有未来”，退款和广告是风险项，库存只做护栏。动作不是按商品一刀切，而是按平台×SKU 分开：同一商品在 Amazon 可能维持、在 Shopee 可能加码，因为流量成本和退款结构不同。")
    body_para(doc, "规则把“先补货再加油”写进了动作：P034/Shopee 评分 91.7，贡献率 65.3%、广告占比 3.3%，但库存只有 8.7 天，因此从加码降为观察。这类“评分高但库存不够”的情况不靠人工拍脑袋，而是规则自动拦截。")

    # 三、可视化
    h1(doc, "三、数据可视化")
    h2(doc, "（一）图表体系")
    body_para(doc, "六张图各回答一个问题：平台差在哪、价格带差在哪、生命周期怎么分布、评分与广告是什么关系、延展期份额为什么跳升、退款结构与跨月归属怎样影响月度报表。三平台统一配色，报告与看板共用同一套中间结果；每张图只保留一个主信息，更细的筛选和排序放到看板里。")

    h2(doc, "（二）六张图的读法")
    add_figure(doc, "fig1_platform.png", "图 1　三平台 GMV、贡献率与广告占比（基础期）", 15.2)
    body_para(doc, "三平台 GMV 分别为 442.9、446.7、449.0 万元，份额 33.09%、33.37%、33.54%，规模几乎相同；贡献率却是 Shopee 53.2%、Amazon 51.7%、TikTok 50.1%，最大差 3.13 个百分点；广告占比分别为 4.7%、6.2%、7.7%。规模不是差距来源，广告强度才是。")

    add_figure(doc, "fig2_price_band.png", "图 2　价格带贡献率与广告占比（基础期）", 12.8)
    body_para(doc, "50—100 元组以 7.31% 的 GMV 消耗 16.77% 的广告，贡献率只有 40.84%；200 元以上组广告占比 4.13%，贡献率 55.49%；50 元以下组广告占比 30.18%，贡献率 19.09%，GMV 只占 0.73%。价格带越低，广告越重、贡献越薄，这不是退款造成的，而是低客单付不起点击成本。")

    add_figure(doc, "fig3_lifecycle.png", "图 3　60 个标准 SKU 的生命周期分布", 12.4)
    body_para(doc, "成长 15 个、成熟 31 个、衰退 14 个、导入 0 个。成熟组是现金牛基本盘，衰退组是清仓候选，成长组不能全部加码，因为其中 3 个只是恢复。导入期为 0 说明基础期内没有新上架商品，增长只能来自存量。")

    add_figure(doc, "fig4_sku_score.png", "图 4　平台×SKU 评分与广告强度", 14.2)
    body_para(doc, "横轴是广告占 GMV 比例，纵轴是选品评分，气泡大小是 GMV。左上角“低投放、高评分”是加码区，右下角“高投放、低评分”是清仓区。P034/Shopee 落在右上角但被库存规则拦下；P059/Shopee、P046/Amazon 落在左上角，是加码组的主力。")

    add_figure(doc, "fig5_coverage.png", "图 5　基础期月度 GMV 与全期份额对照", 15.2)
    body_para(doc, "基础期三平台月度 GMV 在 19—31 万元之间波动，没有明显单边趋势；全期份额图里 TikTok 从 33.5% 跳到 47.1%，不是因为抢了另外两个平台的份额，而是 2026-12 之后只补了 TikTok 一个平台。这张图是后文“覆盖不对称”结论的直接证据。")

    add_figure(doc, "fig6_refund.png", "图 6　退款原因结构与跨月归属", 15.2)
    body_para(doc, "退款原因中物流损坏件数占 24.14%、金额占 21.60%，是第一大原因；不喜欢 21.41%、重复下单 19.43%、质量 17.90%、尺码 17.13%。质量不是第一，包装和履约更值得先改。右图显示同一批退货落在不同月份：2026-10 退款月口径 269 件、订单月口径 147 件，2026-12 退款月口径 104.17 件、订单月口径 0 件；用退款月口径会把 10 月和 12 月的高峰误读成需求变化。")

    # 四、结果
    h1(doc, "四、运行结果及总结分析")
    h2(doc, "（一）平台与价格带：差距在广告")
    body_para(doc, "基础期核心指标见表 1。三平台 GMV 份额 33.37%、33.09%、33.54%，规模几乎持平；贡献率 51.68%、53.21%、50.08%，最大差 3.13 个百分点；广告占比 6.17%、4.69%、7.68%，TikTok 比 Shopee 高 2.99 个百分点。")
    add_core_table(doc, json.loads((BASE / "02_分析" / "中间结果" / "kpi_summary.json").read_text(encoding="utf-8")))
    body_para(doc, "把三平台广告占比统一到全盘 6.19%，贡献率变成 51.66%、51.67%、51.64%，最大差 0.03 个百分点；把各平台品类结构替换成全品类权重，贡献率只变动 −0.02～+0.02 个百分点。也就是说，平台差距既不是“卖什么”造成的，也不是“退款多”造成的，而是站内投放强度造成的。")
    body_para(doc, "价格带的结论更直接：50—100 元组 GMV 占 7.31%、广告占 16.77%、贡献率 40.84%；200 元以上组 GMV 占 60.43%、广告占 4.13%、贡献率 55.49%。低价组不是不能卖，而是不能用同样的投放强度卖。建议 TikTok 广告占比上限 6.2%，50—100 元组上限 8%，50 元以下停投或改捆绑；按基础期静态测算，合计可释放约 8.24 万元广告费，贡献率约 +0.64 个百分点。")

    h2(doc, "（二）生命周期与评分卡：14 个加码、39 个清仓")
    body_para(doc, "生命周期结果是成长 15、成熟 31、衰退 14。15 个成长商品中 12 个真增长，3 个是恢复（P022、P035、P045）。最终 14 个加码动作中，11 个是成熟现金牛、3 个是成长品（P019/Shopee、P057/Amazon、P057/TikTok）；加码组 GMV 162.22 万元（占基础期 12.12%）、贡献 93.44 万元（占 14.02%），贡献率高于全盘。")
    body_para(doc, "39 个清仓动作是平台×SKU 层，不是 39 个商品；同一商品可能在一个平台清仓、在另一个平台维持。清仓组里既有 17 个衰退单元，也有 16 个成熟单元和 6 个成长单元，后者多半是评分低、退款高或广告超限，不是“商品本身不行”。这也是报告坚持平台×SKU 颗粒度的原因。")
    body_para(doc, "集中度方面，Top10 商品贡献占 34.34%，Bottom20 占 14.31%，没有负贡献商品。头部集中但没有“尾部全亏”，所以清仓不能一刀切；对尾部要做的是停止加预算、按库存自然卖穿，而不是一次性折价清空。")
    body_para(doc, "动作规则还拦下了一个“看起来该加码”的案例：P034/Shopee 评分 91.7，贡献率 65.3%、广告占比 3.3%，但库存只有 8.7 天；直接加预算只会断货，所以先观察、补货后再评估。这个案例说明评分卡不是唯分数论，库存是护栏。")

    h2(doc, "（三）退款、停售与尾货")
    body_para(doc, "退款原因中物流损坏排第一（件数 24.14%、金额 21.60%），不喜欢 21.41%、重复下单 19.43%、质量 17.90%、尺码 17.13%。物流损坏和尺码合计超过 41%，说明包装、尺寸表和末端配送比“降价”更值得先改。质量类不是第一，但金额占比 17.98%，不能忽视。")
    body_para(doc, "5 个停售 SKU 在基础期仍有 108.08 万元 GMV（8.07%）、51.89 万元贡献（7.79%），贡献率 48.0%，并没有亏损。P011、P022、P033 分别还有 47、76、69 天库存；P044、P055 没有库存快照。全期口径下这 5 个 SKU 仍贡献 7.84% 的 GMV 和 7.62% 的贡献，说明“停售”只是停止上新/补货，不是需求瞬间消失。")
    body_para(doc, "对这类尾货，建议停止补货但保留 listing，卖到库存≤15 天再下架；P011/P022/P033 先卖穿，P044/P055 补库存快照后再定价。一次性折价清仓会把 51.9 万元贡献打成损失，不如用时间换价格。")

    h2(doc, "（四）五条洞察与建议")
    body_para(doc, "三条假设的检验结果先说清楚。H1“低价带退款率高导致贡献低”被推翻：50 元以下退款率 3.00%、200 元以上 3.55%，差异只有 0.55 个百分点；真正差距在广告占比 30.18% 对 4.13%。H2“TikTok 贡献低是因为品类结构差”被推翻：结构反事实只有 ±0.02 个百分点，统一广告后差距 0.03 个百分点。H3“成长组都是低基数反弹”被部分推翻：3/15 是恢复，12/15 是真增长，但恢复型不能直接加码。")
    body_para(doc, "平台差距是广告强度，不是品类结构。Shopee 53.21%、Amazon 51.68%、TikTok 50.08%，最大差 3.13 个百分点；品类结构只能解释 0.02 个百分点；统一广告占比 6.19% 后差距缩到 0.03 个百分点。建议把 TikTok 广告占比上限设为 6.2%，预算按 SKU 边际贡献分配，不按平台 GMV 排名分配。若统一广告后差距仍大于 1 个百分点，这条结论失效。", lead="I1　")
    body_para(doc, "50—100 元价格带是广告效率黑洞。该组 GMV 占 7.31%、广告占 16.77%、贡献率 40.84%；200 元以上组广告 4.13%、贡献率 55.49%；50 元以下组广告 30.18%、贡献率 19.09%。建议 50—100 元组广告上限 8%，50 元以下停投或改捆绑，预算转向 200 元以上高贡献 SKU；静态测算可省 8.24 万元，贡献率 +0.64 个百分点。若压降后 GMV 下滑超过广告节省，应回撤。", lead="I2　")
    body_para(doc, "停售不等于清仓。5 个停售 SKU 基础期 GMV 108.08 万元（8.07%）、贡献 51.89 万元（7.79%），贡献率 48.0%；P011/P022/P033 还有 47/76/69 天库存，P044/P055 无快照。建议停止补货、保留 listing 至库存≤15 天，先卖穿再下架，不做一次性折价。若停售后 3 个月销量下降超过 70%，再加速清仓。", lead="I3　")
    body_para(doc, "成长组 15 个，只有 12 个真增长；可加码的成长 SKU-平台只有 3 个（P019/Shopee、P057/Amazon、P057/TikTok）。加码组 14 个中 11 个是成熟现金牛，3 个是成长；加码组 GMV 162.22 万元（12.12%）、贡献 93.44 万元（14.02%）。P022/P035/P045 先放观察；P034 因库存 8.7 天从加码降为观察。若 P035/P045 连续 3 个月高于首 6 月均值，再重新评估。", lead="I4　")
    body_para(doc, "延展期不是业务加速，是覆盖不对称。延展期 953 行全部是 TikTokShop-UK，GMV 344.05 万元、贡献 176.84 万元、贡献率 51.40%、广告占比 9.58%；全期 naive 份额 TikTok 47.13%，基础期只有 33.54%；退款率从 3.77% 降到 3.03%，因为延展期没有退货。若直接把延展期并入重算生命周期，43/60 个商品阶段变化、成长变为 38 个，这是覆盖不对称造成的伪翻转。对外只用 18 个月同口径份额；全期 GMV 只做规模，不做效率排名；2027-01 用固定汇率做经营考核；等三平台同期数据齐了再更新生命周期。若补齐另两平台后 TikTok 份额仍 >40% 且退款率不降，再讨论加速。", lead="I5　")

    h2(doc, "（五）变更响应与结论稳定性")
    body_para(doc, "全期 v2 的 GMV 为 1,682.68 万元、净 GMV 1,634.25 万元、贡献 843.30 万元、贡献率 51.60%、广告占比 6.88%、退款率 3.03%（延展期无退货，3.03% 是下限）；销量 92,668 件。延展期单独看：GMV 344.05 万元、销量 18,330 件、贡献 176.84 万元、贡献率 51.40%、广告占比 9.58%。这些数字只能说明“规模变大”，不能说明“效率变好”。")
    body_para(doc, "平台层面，全期实际贡献率最大差 2.54 个百分点；统一广告占比 6.88% 后差 1.39 个百分点，TikTok 反而最高（52.33%）——这不是 TikTok 效率突然变好，而是延展期只补 TikTok、广告和规模同时变大。18 个月同口径的结论仍是“差距主要来自广告强度”，所以 I1 在稳定性表里标记为“减弱”，不是反转。")
    body_para(doc, "汇率变更单独做情景：2027-01 GBP 从 9.1000 升到 10.1010，升值 11.0%；TikTok 1 月实际 GMV 1,149,819.49 元，固定 9.1 汇率 1,091,202.93 元，汇率贡献 +58,616.56 元（+5.37%）；月末汇率 1,211,235.25 元，比实际高 61,415.76 元。全期订单日法与月末法差 −40,571.99 元（−0.30%）。所以 1 月经营考核应固定汇率，否则会把汇率升值当成经营增长。")
    body_para(doc, "结论稳定性表 5 条：I1 减弱、I2 加强、I3 加强、I4 减弱、I5 加强；没有完全反转。I4 最危险：若直接把延展期并入重算，43/60 个商品阶段变化，成长从 15 个变 38 个，看起来“全线复苏”，实际是覆盖不对称。评分权重做 200 次 ±20% 扰动，Top10 平均重合 9.59/10、最低 9 个、118 次完全一致，说明头部名单稳，8—12 名会摆动。")

    h2(doc, "（六）局限与后续")
    bullet_para(doc, "延展期只有 TikTok，且没有退货；全期退款率 3.03% 是下限，不能与 18 个月的 3.77% 直接比。", lead="数据覆盖：")
    bullet_para(doc, "20 个 SKU 没有库存快照，占基础期 GMV 32.23%；周转分给中性 50，排名在这部分有不确定性。", lead="库存缺失：")
    bullet_para(doc, "成本按发货件计，未含仓储、尾程、退货处理；贡献不是净利润，不能直接当财务口径。", lead="成本边界：")
    bullet_para(doc, "平台广告强度与未观测的投放策略、素材质量相关；报告给的是预算上限和优先级，不是因果 uplift。", lead="识别边界：")
    body_para(doc, "后续四件事：补齐 Amazon/Shopee 2026-12—2027-02 的销售与退货，重算全期生命周期；补齐 P041—P060 库存快照；对 TikTok 6.2% 上限、50—100 元组 8% 上限做 4 周小流量 A/B，观测增量贡献而不是只看 GMV；把退货处理成本和尾程费用纳入贡献，得到更接近财务的利润口径。")

    # 五、感想
    h1(doc, "五、感想及体会")
    body_para(doc, "这次最大的收获不是把六张图做出来，而是接受“先定口径、再算数”。一开始我也想过用最新汇率一次性折算，图会更快出来；但手算 P003 的 9 笔订单后才发现，汇率时点差 117.74 元，放大到全期就是 4 万多元，平台排序虽然没变，预算会的讨论却会被带偏。口径不是形式，是结论的一部分。")
    body_para(doc, "第二个体会是“平台×SKU”比“商品”更接近业务。同一商品在 Amazon 可能维持、在 Shopee 可能加码、在 TikTok 可能因广告超限被清仓；只按商品汇总，这些动作会被平均掉。第三个体会是稳定性检验比结论本身更重要：延展期一并入，43/60 个生命周期标签翻转，看起来像“全线复苏”，实际只是补了一个平台。能明确写“这条不能比”，比多写一条漂亮结论更有价值。贡献不是净利润，库存缺失让 32.23% 的 GMV 排名存在不确定性；把边界写清楚，结论才敢用。")

    h2(doc, "附：交付物与复现索引")
    bullet_para(doc, "本报告 DOCX/PDF；图表 1—6 的 PNG 原图；一页纸摘要 PDF/PNG；演讲稿 DOCX/PDF。", lead="报告与演示：")
    bullet_para(doc, "03_应用/选品看板.html，单文件离线，支持版本、平台、品类、生命周期、起止月筛选，6 图 1 表联动。", lead="看板：")
    bullet_para(doc, "01_prepare → 02_hand_baseline → 03_metrics → 04_process → 05_charts → 06_hand_image → 07_dashboard → 08_report；脚本使用相对路径，按顺序可重跑。", lead="复现：")
    bullet_para(doc, "8 张口径卡、7 行对账表、180 行评分卡、5 条稳定性、5 条 AI 纠错、5 条平台采集、3 条假设、5 条洞察、12 条决策日志、清洗规则说明。", lead="过程材料：")
    bullet_para(doc, "01_数据/清洗后数据 5 张 CSV 与 1 份质量汇总；02_分析/中间结果 22 个 CSV/JSON；04_报告/图表 6 张 PNG。", lead="数据与中间结果：")
    bullet_para(doc, "报告中的关键数字均可回到 sales_clean.csv、returns_clean.csv 或对应中间结果；看板与报告共用同一套数据，不手工改 HTML 内 JSON。", lead="核对口径：")


def setup_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.20)
    sec.bottom_margin = Cm(2.20)
    sec.left_margin = Cm(2.50)
    sec.right_margin = Cm(2.50)
    sec.header_distance = Cm(1.15)
    sec.footer_distance = Cm(1.10)

    style = doc.styles["Normal"]
    style.font.name = BODY_FONT
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    style.paragraph_format.line_spacing = 1.35
    style.paragraph_format.space_after = Pt(3)

    cp = doc.core_properties
    cp.title = "题目G 跨境电商选品与商品生命周期分析助手"
    cp.author = "孙思怡"
    cp.subject = "202471023 孙思怡 题目G 分析报告"
    cp.comments = "数据来源：期末大作业交付包（修订版，20261207）"
    return doc


def set_header_footer(section, numbered=True):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(16.3), WD_TAB_ALIGNMENT.RIGHT)
    r = hp.add_run("题目G｜跨境电商选品与商品生命周期分析助手")
    set_run_font(r, HEAD_FONT, 8.2, False, LIGHT)
    r = hp.add_run("\t202471023　孙思怡")
    set_run_font(r, HEAD_FONT, 8.2, False, LIGHT)
    para_border_bottom(hp, "D5DEDE", 4)

    fp = section.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if numbered:
        r = fp.add_run("第 ")
        set_run_font(r, BODY_FONT, 9, False, LIGHT)
        add_page_field(fp)
        r = fp.add_run(" 页")
        set_run_font(r, BODY_FONT, 9, False, LIGHT)


def clear_header_footer(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    for p in section.header.paragraphs:
        p.text = ""
    for p in section.footer.paragraphs:
        p.text = ""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--toc", default="")
    ap.add_argument("--out", default=str(OUT / "202471023-孙思怡-题目G-分析报告.docx"))
    args = ap.parse_args()
    page_map = {}
    toc_path = Path(args.toc) if args.toc else (OUT / "_toc.json")
    if toc_path.exists():
        page_map = json.loads(toc_path.read_text(encoding="utf-8"))

    doc = setup_doc()
    kpi = json.loads((BASE / "02_分析" / "中间结果" / "kpi_summary.json").read_text(encoding="utf-8"))

    # 封面
    cover(doc)
    clear_header_footer(doc.sections[0])

    # 目录（新节，不编号）
    toc_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    toc_sec.page_width = Cm(21.0); toc_sec.page_height = Cm(29.7)
    toc_sec.top_margin = Cm(2.35); toc_sec.bottom_margin = Cm(2.15)
    toc_sec.left_margin = Cm(2.40); toc_sec.right_margin = Cm(2.20)
    toc(doc, page_map)
    clear_header_footer(toc_sec)

    # 正文（新节，页码从 1 开始）
    body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    body_sec.page_width = Cm(21.0); body_sec.page_height = Cm(29.7)
    body_sec.top_margin = Cm(2.35); body_sec.bottom_margin = Cm(2.15)
    body_sec.left_margin = Cm(2.40); body_sec.right_margin = Cm(2.20)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:start"), "1")
    body_sec._sectPr.append(pgNumType)
    set_header_footer(body_sec, numbered=True)
    body(doc, kpi)

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
    print("saved", out)
    print("paragraphs", len(doc.paragraphs), "tables", len(doc.tables), "images", len(doc.inline_shapes))


if __name__ == "__main__":
    main()
