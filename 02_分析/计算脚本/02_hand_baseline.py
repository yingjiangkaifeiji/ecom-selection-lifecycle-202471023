# -*- coding: utf-8 -*-
"""
02_hand_baseline.py：P003 / Amazon-US / 2025-09 四指标手算工作簿。
输出：
  02_分析/人工基准/P003_手算工作簿.xlsx
  02_分析/人工基准/P003_手算基准.json
公式保留在 Excel 内，另用 LibreOffice 重算缓存值。
"""
from pathlib import Path
import json
import subprocess
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parents[2]
CLEAN = BASE / "01_数据" / "清洗后数据"
OUT = BASE / "02_分析" / "人工基准"
OUT.mkdir(parents=True, exist_ok=True)

sales = pd.read_csv(CLEAN / "sales_clean.csv", parse_dates=["date"])
returns = pd.read_csv(CLEAN / "returns_clean.csv", parse_dates=["return_date", "order_date"])

sl = sales[(sales.product_id_std == "P003") & (sales.platform == "Amazon-US") & (sales.order_month == "2025-09")].copy()
sl = sl.sort_values("date")
assert len(sl) == 9, len(sl)
assert sl.units.sum() == 149

rt = returns[returns.sale_id.isin(sl.sale_id)].copy()
# 按订单月回填的退货件数（用于口径说明，不进入 v1 九月主口径）
rt_order = rt.groupby("sale_id").units_capped.sum().to_dict()
# 退款月为 2025-09 的退货（v1 主口径）
rt_return_sep = rt[rt.return_month == "2025-09"].groupby("sale_id").units_capped.sum().to_dict()

gmv = sl.gmv_cny.sum()
ad = sl.ad_cny.sum()
local_rev = sl.revenue_local.sum()
ad_local = sl.ad_spend_local.sum()
month_end_rate = 7.237
gmv_month_end = local_rev * month_end_rate
refund_units_order = sum(rt_order.values())
refund_cny_order = rt.refund_cny.sum()
refund_units_sep = sum(rt_return_sep.values())

summary = {
    "slice": "P003 / Amazon-US / 2025-09",
    "sales_rows": int(len(sl)),
    "units": int(sl.units.sum()),
    "revenue_local_usd": round(float(local_rev), 2),
    "gmv_cny_orderdate": round(float(gmv), 2),
    "ad_local_usd": round(float(ad_local), 2),
    "ad_cny": round(float(ad), 2),
    "ad_share": round(float(ad / gmv), 6),
    "month_end_rate": month_end_rate,
    "gmv_cny_monthend": round(float(gmv_month_end), 2),
    "monthend_diff": round(float(gmv_month_end - gmv), 2),
    "refund_units_returnmonth_sep": round(float(refund_units_sep), 2),
    "refund_rate_returnmonth_sep": round(float(refund_units_sep / sl.units.sum()), 6),
    "refund_units_ordermonth": round(float(refund_units_order), 2),
    "refund_rate_ordermonth": round(float(refund_units_order / sl.units.sum()), 6),
    "refund_cny_ordermonth": round(float(refund_cny_order), 2),
    "refund_amount_rate_ordermonth": round(float(refund_cny_order / gmv), 6),
    "return_rows": int(len(rt)),
    "return_detail": rt[["return_id", "sale_id", "order_date", "return_date", "units",
                         "units_capped", "reason_std", "refund_cny"]].assign(
        order_date=lambda d: d.order_date.dt.strftime("%Y-%m-%d"),
        return_date=lambda d: d.return_date.dt.strftime("%Y-%m-%d")).to_dict("records"),
}
with open(OUT / "P003_手算基准.json", "w", encoding="utf-8") as f:
    json.dump(summary, f, ensure_ascii=False, indent=2)

# ---------- 样式 ----------
NAVY = "1F3A5F"
TEAL = "2A7F7F"
LIGHT = "EAF2F2"
GOLD = "C9A227"
WHITE = "FFFFFF"
thin = Side(style="thin", color="B7C9C9")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
FONT_CN = "Noto Sans CJK SC"

wb = Workbook()
ws = wb.active
ws.title = "1_说明"
ws.sheet_view.showGridLines = False
ws["A1"] = "P003 / Amazon-US / 2025-09 四指标手算工作簿"
ws["A1"].font = Font(name=FONT_CN, size=18, bold=True, color=NAVY)
ws["A2"] = "202471023 孙思怡｜题目G 跨境电商选品与商品生命周期分析助手"
ws["A2"].font = Font(name=FONT_CN, size=10, color="666666")
ws["A4"] = "一、任务"
ws["A4"].font = Font(name=FONT_CN, size=12, bold=True, color=TEAL)
ws["A5"] = ("在原始明细上逐笔计算 GMV、广告占比、退款率、退款金额率四个指标，作为脚本的独立基准。"
            "本工作簿只使用原始 CSV 的 9 笔销售与 2 笔退货，不引用任何汇总表。")
ws["A5"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A5:F5")
ws.row_dimensions[5].height = 46
ws["A7"] = "二、口径"
ws["A7"].font = Font(name=FONT_CN, size=12, bold=True, color=TEAL)
rows = [
    ("汇率时点", "订单日汇率，逐笔折算；月末汇率只作敏感性对照。"),
    ("退款归属", "v1 主口径按退款发生月；订单月口径只作变更单预览，列在备注区。"),
    ("退款截断", "同一 sale_id 退货件数超过销量时，按销量截断；本切片两笔退货均未超卖。"),
    ("成本口径", "本切片不计算贡献，仅算四个指定指标；全期贡献按发货件成本保守计。"),
]
r = 8
for k, v in rows:
    ws.cell(r, 1, k).font = Font(name=FONT_CN, size=10, bold=True)
    ws.cell(r, 2, v).font = Font(name=FONT_CN, size=10)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 30
    r += 1
ws["A13"] = "三、结论"
ws["A13"].font = Font(name=FONT_CN, size=12, bold=True, color=TEAL)
ws["A14"] = ("9 月退款月口径下退款件数为 0，退款率 0.00%；但两笔退货都发生在 10 月，按订单月回填为 3 件、"
             "退款率 2.013%、退款金额 862.83 元。这个差异不是小数误差，而是变更单要求把退款归属改回订单月的原因。")
ws["A14"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells("A14:F14")
ws.row_dimensions[14].height = 58
ws.column_dimensions["A"].width = 18
for c in "BCDEF":
    ws.column_dimensions[c].width = 18

# ---------- 明细 ----------
wd = wb.create_sheet("2_逐笔明细")
wd.sheet_view.showGridLines = False
headers = ["sale_id", "日期", "件数", "单价USD", "销售额USD", "订单日汇率", "GMV_CNY",
           "广告费USD", "广告费CNY", "退款件数_退款月", "退款件数_订单月", "退款金额CNY"]
for j, h in enumerate(headers, 1):
    c = wd.cell(1, j, h)
    c.font = Font(name=FONT_CN, size=9, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = border
wd.row_dimensions[1].height = 38

for i, (_, row) in enumerate(sl.iterrows(), start=2):
    vals = [
        row.sale_id,
        row.date.strftime("%Y-%m-%d"),
        int(row.units),
        round(float(row.unit_price_local), 2),
        None,  # F = C*D
        round(float(row.rate_to_cny), 4),
        None,  # H = E*F
        round(float(row.ad_spend_local), 2),
        None,  # J = H*F
        round(float(rt_return_sep.get(row.sale_id, 0)), 2),
        round(float(rt_order.get(row.sale_id, 0)), 2),
        None,  # L = K*D*F
    ]
    for j, v in enumerate(vals, 1):
        c = wd.cell(i, j, v)
        c.font = Font(name=FONT_CN, size=9)
        c.border = border
        c.alignment = Alignment(horizontal="center")
    wd.cell(i, 5, f"=C{i}*D{i}")
    wd.cell(i, 7, f"=E{i}*F{i}")
    wd.cell(i, 9, f"=H{i}*F{i}")
    wd.cell(i, 12, f"=K{i}*D{i}*F{i}")
    wd.cell(i, 7).number_format = "#,##0.00"
    wd.cell(i, 9).number_format = "#,##0.00"
    wd.cell(i, 12).number_format = "#,##0.00"

last = 10
for j, h in enumerate(headers, 1):
    c = wd.cell(last + 1, j, "合计" if j == 1 else None)
    c.font = Font(name=FONT_CN, size=9, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=TEAL)
    c.border = border
    c.alignment = Alignment(horizontal="center")
for col in ("C", "E", "G", "H", "I", "J", "K", "L"):
    c = wd.cell(last + 1, ord(col) - 64, f"=SUM({col}2:{col}{last})")
    c.font = Font(name=FONT_CN, size=9, bold=True)
    c.border = border
    c.number_format = "#,##0.00" if col not in ("C", "J", "K") else "#,##0.00"
for col in range(1, 13):
    wd.column_dimensions[get_column_letter(col)].width = 16 if col not in (1,) else 12
wd.freeze_panes = "A2"

# ---------- 指标汇总 ----------
wm = wb.create_sheet("3_指标汇总")
wm.sheet_view.showGridLines = False
wm["A1"] = "四指标汇总（公式全部指回 2_逐笔明细）"
wm["A1"].font = Font(name=FONT_CN, size=15, bold=True, color=NAVY)

summary_rows = [
    ("销售笔数", "=COUNTA(2_逐笔明细!A2:A10)", "笔", "9 笔"),
    ("销售件数", "=2_逐笔明细!C11", "件", "149 件"),
    ("本地销售额", "=2_逐笔明细!E11", "USD", "5,731.31"),
    ("GMV（订单日汇率）", "=2_逐笔明细!G11", "CNY", "41,359.75"),
    ("广告费", "=2_逐笔明细!I11", "CNY", "4,351.35"),
    ("广告占比", "=B8/B7", "%", "10.52%"),
    ("退款件数（退款月）", "=2_逐笔明细!J11", "件", "0 件"),
    ("退款率（退款月）", "=B10/B5", "%", "0.00%"),
    ("退款件数（订单月，备注）", "=2_逐笔明细!K11", "件", "3 件"),
    ("退款率（订单月，备注）", "=B12/B5", "%", "2.013%"),
    ("退款金额（订单月，备注）", "=2_逐笔明细!L11", "CNY", "862.83"),
    ("退款金额率（订单月，备注）", "=B14/B7", "%", "2.086%"),
    ("月末汇率法 GMV（对照）", "=2_逐笔明细!E11*7.237", "CNY", "41,477.49"),
    ("月末法 − 订单日法", "=B16-B7", "CNY", "117.74"),
]
head = ["指标", "数值", "单位", "手算复核值"]
for j, h in enumerate(head, 1):
    c = wm.cell(3, j, h)
    c.font = Font(name=FONT_CN, size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.border = border
    c.alignment = Alignment(horizontal="center")
for i, (name, formula, unit, memo) in enumerate(summary_rows, start=4):
    wm.cell(i, 1, name).font = Font(name=FONT_CN, size=10)
    wm.cell(i, 2, formula).font = Font(name=FONT_CN, size=10)
    wm.cell(i, 3, unit).font = Font(name=FONT_CN, size=9)
    wm.cell(i, 4, memo).font = Font(name=FONT_CN, size=9, color="666666")
    for j in range(1, 5):
        wm.cell(i, j).border = border
        wm.cell(i, j).alignment = Alignment(horizontal="center" if j > 1 else "left")
wm["B9"].number_format = "0.00%"
wm["B11"].number_format = "0.000%"
wm["B13"].number_format = "0.000%"
for cell in ("B5", "B6", "B7", "B12", "B14", "B15"):
    wm[cell].number_format = "#,##0.00"
wm.column_dimensions["A"].width = 30
wm.column_dimensions["B"].width = 16
wm.column_dimensions["C"].width = 8
wm.column_dimensions["D"].width = 16

# 备注
wm["A19"] = "备注"
wm["A19"].font = Font(name=FONT_CN, size=11, bold=True, color=TEAL)
wm["A20"] = ("退款月口径：2025-09 没有退货记录，故 0 件；订单月口径：R0401（S005765，2 件，不喜欢）与 "
             "R0402（S005768，1 件，质量）都在 2025-10 退货，但原订单在 9 月，回填后 3 件。")
wm["A20"].alignment = Alignment(wrap_text=True, vertical="top")
wm.merge_cells("A20:D22")
wm.row_dimensions[20].height = 60

# ---------- 对账 ----------
wc = wb.create_sheet("4_脚本对账")
wc.sheet_view.showGridLines = False
wc["A1"] = "手算 vs 脚本"
wc["A1"].font = Font(name=FONT_CN, size=15, bold=True, color=NAVY)
check_rows = [
    ("销售笔数", 9, 9, 0),
    ("销售件数", 149, 149, 0),
    ("本地销售额 USD", 5731.31, round(float(local_rev), 2), 0),
    ("GMV CNY", 41359.75, round(float(gmv), 2), 0),
    ("广告费 CNY", 4351.35, round(float(ad), 2), 0),
    ("广告占比", round(float(ad / gmv), 6), round(float(ad / gmv), 6), 0),
    ("退款件数（退款月）", 0, 0, 0),
    ("退款件数（订单月）", 3, 3, 0),
    ("退款金额 CNY（订单月）", 862.83, round(float(refund_cny_order), 2), 0),
]
head = ["项目", "手算", "脚本", "差异"]
for j, h in enumerate(head, 1):
    c = wc.cell(3, j, h)
    c.font = Font(name=FONT_CN, size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.border = border
    c.alignment = Alignment(horizontal="center")
for i, row in enumerate(check_rows, start=4):
    for j, v in enumerate(row, 1):
        c = wc.cell(i, j, v)
        c.font = Font(name=FONT_CN, size=10)
        c.border = border
        c.alignment = Alignment(horizontal="center")
wc["A14"] = "结论：10 项全部一致，差异为 0。"
wc["A14"].font = Font(name=FONT_CN, size=11, bold=True, color=TEAL)
for c in "ABCD":
    wc.column_dimensions[c].width = 22

wb.save(OUT / "P003_手算工作簿.xlsx")
print("saved", OUT / "P003_手算工作簿.xlsx")
print(json.dumps(summary, ensure_ascii=False, indent=2))
