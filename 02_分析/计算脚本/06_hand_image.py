# -*- coding: utf-8 -*-
"""06_hand_image.py：把 P003 手算明细渲染成可读的过程截图（数据与 Excel 同源）。"""
from pathlib import Path
import json
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm

BASE = Path(__file__).resolve().parents[2]
OUT = BASE / "02_分析" / "人工基准"
FONT = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
fm.fontManager.addfont(FONT)
plt.rcParams["font.family"] = "Noto Sans CJK SC"
plt.rcParams["axes.unicode_minus"] = False

s = pd.read_csv(BASE / "01_数据" / "清洗后数据" / "sales_clean.csv", parse_dates=["date"])
sl = s[(s.product_id_std == "P003") & (s.platform == "Amazon-US") & (s.order_month == "2025-09")].sort_values("date")
base = json.load(open(OUT / "P003_手算基准.json", encoding="utf-8"))

fig = plt.figure(figsize=(12.6, 6.6))
fig.patch.set_facecolor("white")

ax_title = fig.add_axes([0.03, 0.90, 0.94, 0.08])
ax_title.axis("off")
ax_title.text(0, 0.72, "P003 / Amazon-US / 2025-09 四指标手算过程", fontsize=18, color="#1F3A5F", fontweight="bold")
ax_title.text(0, 0.18, "202471023 孙思怡｜题目G｜数据源：原始 sales_daily.csv 与 returns.csv；金额单位：USD / CNY",
              fontsize=9, color="#666666")

# 左表：逐笔明细
ax1 = fig.add_axes([0.03, 0.34, 0.66, 0.52])
ax1.axis("off")
cols = ["sale_id", "日期", "件数", "单价", "销售额", "汇率", "GMV", "广告USD", "广告CNY"]
rows = []
for _, r in sl.iterrows():
    rows.append([r.sale_id, r.date.strftime("%Y-%m-%d"), f"{int(r.units)}", f"{r.unit_price_local:.2f}",
                 f"{r.revenue_local:.2f}", f"{r.rate_to_cny:.4f}", f"{r.gmv_cny:.2f}",
                 f"{r.ad_spend_local:.2f}", f"{r.ad_cny:.2f}"])
rows.append(["合计", "", f"{int(sl.units.sum())}", "", f"{sl.revenue_local.sum():,.2f}", "",
             f"{sl.gmv_cny.sum():,.2f}", f"{sl.ad_spend_local.sum():,.2f}", f"{sl.ad_cny.sum():,.2f}"])
t = ax1.table(cellText=rows, colLabels=cols, loc="upper left", cellLoc="center", colLoc="center")
t.auto_set_font_size(False)
t.set_fontsize(7.3)
t.scale(1, 1.45)
for j in range(len(cols)):
    c = t[(0, j)]
    c.set_facecolor("#1F3A5F")
    c.set_text_props(color="white", fontweight="bold")
for j in range(len(cols)):
    c = t[(len(rows), j)]
    c.set_facecolor("#2A7F7F")
    c.set_text_props(color="white", fontweight="bold")
for i in range(1, len(rows) + 1):
    for j in range(len(cols)):
        t[(i, j)].set_edgecolor("#D5E0E0")
ax1.set_title("逐笔明细（9 笔）", loc="left", fontsize=10, color="#2A7F7F", pad=4)

# 右表：汇总
ax2 = fig.add_axes([0.72, 0.34, 0.26, 0.52])
ax2.axis("off")
summary = [
    ["销售笔数", "9 笔"],
    ["销售件数", "149 件"],
    ["本地销售额", "USD 5,731.31"],
    ["GMV（订单日）", "CNY 41,359.75"],
    ["广告费", "CNY 4,351.35"],
    ["广告占比", "10.52%"],
    ["退款件数（退款月）", "0 件"],
    ["退款率（退款月）", "0.00%"],
    ["退款件数（订单月）", "3 件"],
    ["退款率（订单月）", "2.013%"],
    ["退款金额（订单月）", "CNY 862.83"],
    ["退款金额率", "2.086%"],
    ["月末汇率法 GMV", "CNY 41,477.49"],
    ["月末 − 订单日", "CNY +117.74"],
]
t2 = ax2.table(cellText=summary, colLabels=["指标", "数值"], loc="upper left", cellLoc="left", colLoc="center")
t2.auto_set_font_size(False)
t2.set_fontsize(7.8)
t2.scale(1, 1.45)
for j in range(2):
    c = t2[(0, j)]
    c.set_facecolor("#1F3A5F")
    c.set_text_props(color="white", fontweight="bold")
for i in range(1, len(summary) + 1):
    for j in range(2):
        t2[(i, j)].set_edgecolor("#D5E0E0")
        if i in (7, 9, 11):
            t2[(i, j)].set_facecolor("#F4EBD0")
ax2.set_title("四指标汇总", loc="left", fontsize=10, color="#2A7F7F", pad=4)

# 底部说明
ax3 = fig.add_axes([0.03, 0.04, 0.94, 0.22])
ax3.axis("off")
text = (
    "计算式：GMV = Σ(销售额 × 订单日汇率) = 41,359.75；广告占比 = 广告费(CNY) ÷ GMV = 4,351.35 ÷ 41,359.75 = 10.52%。\n"
    "退款：2025-09 退款月口径 0 件；R0401（S005765，2 件，不喜欢）与 R0402（S005768，1 件，质量）都在 2025-10 退货，按订单月回填 3 件，退款率 3/149 = 2.013%，退款金额 862.83 元。\n"
    "月末对照：本地销售额 5,731.31 × 2025-09-30 汇率 7.237 = 41,477.49 元，比订单日口径高 117.74 元；仅作敏感性对照，不进入主口径。"
)
ax3.text(0, 0.95, text, va="top", fontsize=8.4, color="#333333", linespacing=1.6)
ax3.text(0, -0.02, "注：黄色底纹为订单月口径的备注项；v1 看板默认退款月口径，变更后 v2 切换到订单月口径。",
         fontsize=7.5, color="#8A6D1D")

fig.savefig(OUT / "P003_手算过程截图.png", dpi=220, bbox_inches="tight", facecolor="white")
print("saved", OUT / "P003_手算过程截图.png")
