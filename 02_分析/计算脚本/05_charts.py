# -*- coding: utf-8 -*-
"""05_charts.py：报告与看板共用的 6 张图。"""
from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.ticker import FuncFormatter

BASE = Path(__file__).resolve().parents[2]
MID = BASE / "02_分析" / "中间结果"
FIG = BASE / "04_报告" / "图表"
FIG.mkdir(parents=True, exist_ok=True)

FONT = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
fm.fontManager.addfont(FONT)
plt.rcParams["font.family"] = "Noto Sans CJK SC"
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 200
plt.rcParams["savefig.dpi"] = 200

C = {"Amazon-US": "#2F5D8A", "Shopee-SG": "#2A9D8F", "TikTokShop-UK": "#E76F51",
     "navy": "#1F3A5F", "teal": "#2A7F7F", "gold": "#C9A227", "gray": "#8A9A9A",
     "light": "#EAF2F2", "coral": "#D95F4B"}
PLAT_CN = {"Amazon-US": "Amazon-US", "Shopee-SG": "Shopee-SG", "TikTokShop-UK": "TikTokShop-UK"}

platform = pd.read_csv(MID / "metrics_platform.csv")
category = pd.read_csv(MID / "metrics_category.csv")
band = pd.read_csv(MID / "metrics_price_band.csv")
life = pd.read_csv(MID / "lifecycle.csv")
prod = pd.read_csv(MID / "metrics_product.csv")
sku = pd.read_csv(MID / "sku_score.csv")
monthly = pd.read_csv(MID / "metrics_monthly_v1.csv")
reason = pd.read_csv(MID / "refund_reason.csv")
attr = pd.read_csv(MID / "refund_attribution_compare.csv")
change = json.load(open(MID / "change_summary.json", encoding="utf-8"))

def save(fig, name):
    fig.savefig(FIG / name, bbox_inches="tight", facecolor="white")
    plt.close(fig)

def pct(x, _):
    return f"{x:.0%}"

# ---------- 图1 平台：GMV / 贡献率 / 广告占比 ----------
fig, axes = plt.subplots(1, 3, figsize=(10.6, 3.3))
order = ["Shopee-SG", "Amazon-US", "TikTokShop-UK"]
d = platform.set_index("platform").loc[order]
ax = axes[0]
bars = ax.bar([PLAT_CN[x] for x in order], d.gmv / 1e4, color=[C[x] for x in order], width=.62)
ax.set_title("GMV（万元）", fontsize=11, color=C["navy"], loc="left")
ax.bar_label(bars, fmt="%.1f", fontsize=8, padding=2)
ax.set_ylim(0, d.gmv.max() / 1e4 * 1.18)
ax.tick_params(axis="x", labelsize=8, rotation=0)
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)

ax = axes[1]
bars = ax.bar([PLAT_CN[x] for x in order], d.margin, color=[C[x] for x in order], width=.62)
ax.set_title("净贡献率", fontsize=11, color=C["navy"], loc="left")
ax.bar_label(bars, labels=[f"{v:.1%}" for v in d.margin], fontsize=8, padding=2)
ax.set_ylim(0.44, 0.56)
ax.yaxis.set_major_formatter(FuncFormatter(pct))
ax.tick_params(axis="x", labelsize=8)
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)

ax = axes[2]
bars = ax.bar([PLAT_CN[x] for x in order], d.ad_share, color=[C[x] for x in order], width=.62)
ax.set_title("广告占 GMV 比例", fontsize=11, color=C["navy"], loc="left")
ax.bar_label(bars, labels=[f"{v:.1%}" for v in d.ad_share], fontsize=8, padding=2)
ax.set_ylim(0, 0.095)
ax.yaxis.set_major_formatter(FuncFormatter(pct))
ax.tick_params(axis="x", labelsize=8)
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
fig.suptitle("三平台规模几乎相同，差距在广告强度（2025-06—2026-11）", x=.02, y=.99, ha="left", fontsize=12, color=C["navy"], fontweight="bold")
fig.subplots_adjust(top=.76)
save(fig, "fig1_platform.png")

# ---------- 图2 价格带：贡献率 vs 广告占比 ----------
fig, ax1 = plt.subplots(figsize=(7.6, 3.4))
x = np.arange(len(band))
w = .36
b1 = ax1.bar(x - w/2, band.margin, width=w, color=C["teal"], label="净贡献率")
b2 = ax1.bar(x + w/2, band.ad_share, width=w, color=C["gold"], label="广告占比")
ax1.set_xticks(x)
ax1.set_xticklabels(band.price_band, fontsize=9)
ax1.yaxis.set_major_formatter(FuncFormatter(pct))
ax1.set_ylim(0, .65)
ax1.set_ylabel("比例", fontsize=9)
ax1.bar_label(b1, labels=[f"{v:.1%}" for v in band.margin], fontsize=8, padding=2)
ax1.bar_label(b2, labels=[f"{v:.1%}" for v in band.ad_share], fontsize=8, padding=2)
ax1.grid(axis="y", alpha=.2)
ax1.spines[["top", "right"]].set_visible(False)
ax1.legend(loc="upper right", frameon=False, fontsize=8)
ax1.set_title("价格带越低价，广告占比越高、贡献率越低（基础期）", loc="left", fontsize=12, color=C["navy"], fontweight="bold")
ax1.text(0, -.16, "注：价格带按订单成交单价（人民币）划分；<50 元组 GMV 仅占 0.73%，广告却占全盘 3.58%。",
         transform=ax1.transAxes, fontsize=7.5, color="#666666")
save(fig, "fig2_price_band.png")

# ---------- 图3 生命周期 ----------
stage_order = ["成长", "成熟", "衰退"]
life_counts = life.stage.value_counts().reindex(stage_order).fillna(0)
life_gmv = prod.groupby("stage").gmv.sum().reindex(stage_order).fillna(0) / prod.gmv.sum()
fig, ax = plt.subplots(figsize=(6.8, 3.2))
x = np.arange(len(stage_order))
bars = ax.bar(x, life_counts.values, color=[C["teal"], C["navy"], C["coral"]], width=.55)
ax.set_xticks(x)
ax.set_xticklabels([f"{s}（{int(n)}个）" for s, n in zip(stage_order, life_counts.values)], fontsize=9)
ax.set_ylabel("商品数", fontsize=9)
ax.set_ylim(0, max(life_counts.values) * 1.35)
for i, (n, s) in enumerate(zip(life_counts.values, stage_order)):
    ax.text(i, n + .6, f"GMV 占 {life_gmv[s]:.1%}", ha="center", fontsize=8, color="#555555")
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.set_title("60 个标准 SKU 的生命周期分布：导入期为 0（基础期）", loc="left", fontsize=12, color=C["navy"], fontweight="bold")
save(fig, "fig3_lifecycle.png")

# ---------- 图4 SKU 评分 vs 广告占比 ----------
fig, ax = plt.subplots(figsize=(7.6, 3.8))
colors = {"加码": C["teal"], "维持": C["navy"], "观察": C["gold"], "清仓": C["coral"]}
for act in ["清仓", "观察", "维持", "加码"]:
    d = sku[sku.action == act]
    ax.scatter(d.ad_share, d.score, s=np.clip(d.gmv / 8000, 12, 150), alpha=.65,
               color=colors[act], label=f"{act}（{len(d)}）", edgecolor="white", linewidth=.4)
ax.set_xlabel("广告占 GMV 比例", fontsize=9)
ax.set_ylabel("选品评分", fontsize=9)
ax.xaxis.set_major_formatter(FuncFormatter(pct))
ax.set_xlim(-.01, .46)
ax.set_ylim(0, 100)
ax.grid(alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=7.5, loc="upper right", ncol=2)
for _, r in sku.nlargest(3, "score").iterrows():
    ax.annotate(f"{r.product_id_std}/{r.platform.split('-')[0]}", (r.ad_share, r.score),
                textcoords="offset points", xytext=(5, 2), fontsize=7, color="#333333")
for _, r in sku.nsmallest(3, "score").iterrows():
    ax.annotate(f"{r.product_id_std}/{r.platform.split('-')[0]}", (r.ad_share, r.score),
                textcoords="offset points", xytext=(5, -8), fontsize=7, color=C["coral"])
ax.set_title("评分—广告强度地图：右下角是“高投放、低评分”的清仓区", loc="left", fontsize=12, color=C["navy"], fontweight="bold")
save(fig, "fig4_sku_score.png")

# ---------- 图5 月度 GMV + 份额对照 ----------
fig, axes = plt.subplots(1, 2, figsize=(10.2, 3.4), gridspec_kw={"width_ratios": [2.2, 1]})
ax = axes[0]
piv = monthly.pivot_table(index="month", columns="platform", values="gmv", aggfunc="sum").fillna(0)
for pl in ["Amazon-US", "Shopee-SG", "TikTokShop-UK"]:
    ax.plot(piv.index, piv[pl] / 1e4, marker="o", markersize=2.2, linewidth=1.4, color=C[pl], label=pl)
ax.set_ylabel("GMV（万元）", fontsize=9)
ax.tick_params(axis="x", rotation=45, labelsize=7)
ax.grid(alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=7.5, ncol=3, loc="upper left")
ax.set_title("基础期月度 GMV", fontsize=10, color=C["navy"], loc="left")

ax = axes[1]
share_v1 = change["share_v1"]
share_v2 = change["share_v2"]
x = np.arange(3)
w = .36
v1 = [share_v1.get(p, 0) for p in ["Amazon-US", "Shopee-SG", "TikTokShop-UK"]]
v2 = [share_v2.get(p, 0) for p in ["Amazon-US", "Shopee-SG", "TikTokShop-UK"]]
ax.bar(x - w/2, v1, width=w, color="#B7C9C9", label="基础期 18 个月")
ax.bar(x + w/2, v2, width=w, color=[C[p] for p in ["Amazon-US", "Shopee-SG", "TikTokShop-UK"]], label="全期 21 个月")
ax.set_xticks(x)
ax.set_xticklabels(["Amazon", "Shopee", "TikTok"], fontsize=8)
ax.yaxis.set_major_formatter(FuncFormatter(pct))
ax.set_ylim(0, .55)
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=7, loc="upper left")
ax.set_title("份额对照（全期不可比）", fontsize=10, color=C["navy"], loc="left")
ax.text(2, share_v2.get("TikTokShop-UK", 0) + .015, "覆盖假象", ha="center", fontsize=8, color=C["coral"])
fig.suptitle("延展期只补 TikTok，份额从 33.5% 跳到 47.1% 不是抢来的", x=.02, y=.99, ha="left", fontsize=12, color=C["navy"], fontweight="bold")
fig.subplots_adjust(top=.76)
save(fig, "fig5_coverage.png")

# ---------- 图6 退款原因 + 归属差异 ----------
fig, axes = plt.subplots(1, 2, figsize=(10.2, 3.4), gridspec_kw={"width_ratios": [1, 1.15]})
ax = axes[0]
r = reason.sort_values("units_share")
y = np.arange(len(r))
ax.barh(y - .18, r.units_share, height=.34, color=C["teal"], label="件数占比")
ax.barh(y + .18, r.amount_share, height=.34, color=C["gold"], label="金额占比")
ax.set_yticks(y)
ax.set_yticklabels(r.reason_std, fontsize=8)
ax.xaxis.set_major_formatter(FuncFormatter(pct))
ax.set_xlim(0, .30)
ax.grid(axis="x", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=7, loc="lower right")
ax.set_title("退款原因结构", fontsize=10, color=C["navy"], loc="left")

ax = axes[1]
a = attr[(attr.month >= "2025-06") & (attr.month <= "2026-12")].copy()
x = np.arange(len(a))
w = .4
ax.bar(x - w/2, a.ret_units, width=w, color="#B7C9C9", label="退款月口径")
ax.bar(x + w/2, a.ord_units, width=w, color=C["navy"], label="订单月口径")
ax.set_xticks(x)
ax.set_xticklabels(a.month, rotation=60, fontsize=6.5)
ax.set_ylabel("退款件数", fontsize=9)
ax.grid(axis="y", alpha=.2)
ax.spines[["top", "right"]].set_visible(False)
ax.legend(frameon=False, fontsize=7, loc="upper left")
ax.set_title("同一批退货，落在不同月份", fontsize=10, color=C["navy"], loc="left")
for idx in [a.index[a.month == "2026-10"][0], a.index[a.month == "2026-12"][0]]:
    i = list(a.index).index(idx)
    ax.annotate("", xy=(i + w/2, a.loc[idx, "ord_units"]), xytext=(i - w/2, a.loc[idx, "ret_units"]),
                arrowprops=dict(arrowstyle="->", color=C["coral"], lw=1))
fig.suptitle("退款原因与跨月归属：10 月、12 月被退款月口径高估", x=.02, y=.99, ha="left", fontsize=12, color=C["navy"], fontweight="bold")
fig.subplots_adjust(top=.76)
save(fig, "fig6_refund.png")

print("charts saved", list(FIG.glob("*.png")))
