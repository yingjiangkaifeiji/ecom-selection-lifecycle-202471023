# -*- coding: utf-8 -*-
"""
03_metrics.py：题目G 的指标层、生命周期、评分卡与变更对照。
主口径：基础期 2025-06-01—2026-11-30；退款回订单月；商品成本按发货件计（退货不冲减成本）。
输出均为 CSV/JSON，供看板、报告和验收脚本复用。
"""
from pathlib import Path
import json
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parents[2]
CLEAN = BASE / "01_数据" / "清洗后数据"
OUT = BASE / "02_分析" / "中间结果"
OUT.mkdir(parents=True, exist_ok=True)

sales = pd.read_csv(CLEAN / "sales_clean.csv", parse_dates=["date"])
returns = pd.read_csv(CLEAN / "returns_clean.csv", parse_dates=["return_date", "order_date"])
products = pd.read_csv(CLEAN / "products_clean.csv", parse_dates=["launch_date"])
inv = pd.read_csv(CLEAN / "inventory_clean.csv")
fx = pd.read_csv(CLEAN / "fx_clean.csv", parse_dates=["date"])

BASE_END = pd.Timestamp("2026-11-30")
base = sales[sales["date"] <= BASE_END].copy()
base_ret = returns[returns["order_date"] <= BASE_END].copy()
full = sales.copy()
full_ret = returns.copy()

# ---------- 通用聚合 ----------
def agg(df, ret, keys):
    g = df.groupby(keys, dropna=False, observed=True).agg(
        gmv=("gmv_cny", "sum"),
        net_gmv=("net_gmv_cny", "sum"),
        ad=("ad_cny", "sum"),
        cogs=("cogs_cny", "sum"),
        contrib=("contrib_cny", "sum"),
        units=("units", "sum"),
        refund_units=("refund_units", "sum"),
        refund_cny=("refund_cny", "sum"),
    ).reset_index()
    g["margin"] = np.where(g["net_gmv"] > 0, g["contrib"] / g["net_gmv"], np.nan)
    g["ad_share"] = np.where(g["gmv"] > 0, g["ad"] / g["gmv"], np.nan)
    g["refund_rate_units"] = np.where(g["units"] > 0, g["refund_units"] / g["units"], np.nan)
    g["refund_rate_amount"] = np.where(g["gmv"] > 0, g["refund_cny"] / g["gmv"], np.nan)
    return g

platform = agg(base, base_ret, ["platform"]).sort_values("contrib", ascending=False)
category = agg(base, base_ret, ["category"]).sort_values("contrib", ascending=False)
platform_category = agg(base, base_ret, ["platform", "category"])
platform_category["margin"] = platform_category["contrib"] / platform_category["net_gmv"]
platform_category.to_csv(OUT / "metrics_platform_category.csv", index=False, encoding="utf-8-sig")

# 价格带（按订单成交单价）
base["price_cny"] = base["price_cny"].astype(float)
base["price_band"] = pd.cut(base["price_cny"], bins=[-0.01, 50, 100, 200, 1e9],
                            labels=["<50元", "50—100元", "100—200元", "200元以上"])
price_band = agg(base, base_ret, ["price_band"]).sort_values("price_band")
price_band.to_csv(OUT / "metrics_price_band.csv", index=False, encoding="utf-8-sig")

# 平台 × 价格带（供报告拆解）
platform_band = agg(base, base_ret, ["platform", "price_band"])
platform_band.to_csv(OUT / "metrics_platform_band.csv", index=False, encoding="utf-8-sig")

# ---------- 月度：v1 基础期 / v2 全期（主口径均为退款回订单月） ----------
def monthly(df, ret, label):
    s = df.copy()
    s["month"] = s["order_month"]
    sm = s.groupby(["month", "platform"], dropna=False).agg(
        gmv=("gmv_cny", "sum"), ad=("ad_cny", "sum"), cogs=("cogs_cny", "sum"),
        units=("units", "sum"), refund_units=("refund_units", "sum"), refund_cny=("refund_cny", "sum")
    ).reset_index()
    rm = ret.groupby(["order_month", "platform"], dropna=False).agg(
        ret_units=("units_capped", "sum"), ret_cny=("refund_cny", "sum")
    ).reset_index().rename(columns={"order_month": "month"})
    m = sm.merge(rm, on=["month", "platform"], how="outer")
    for c in ("gmv", "ad", "cogs", "units", "refund_units", "refund_cny", "ret_units", "ret_cny"):
        m[c] = m[c].fillna(0.0)
    m["net_gmv"] = m["gmv"] - m["ret_cny"]
    m["contrib"] = m["net_gmv"] - m["cogs"] - m["ad"]
    m["margin"] = np.where(m["net_gmv"] > 0, m["contrib"] / m["net_gmv"], np.nan)
    m["ad_share"] = np.where(m["gmv"] > 0, m["ad"] / m["gmv"], np.nan)
    m["refund_rate_units"] = np.where(m["units"] > 0, m["ret_units"] / m["units"], np.nan)
    m["version"] = label
    return m.sort_values(["month", "platform"])

monthly_v1 = monthly(base, base_ret, "v1")
monthly_v2 = monthly(full, full_ret, "v2")
monthly_v1.to_csv(OUT / "metrics_monthly_v1.csv", index=False, encoding="utf-8-sig")
monthly_v2.to_csv(OUT / "metrics_monthly_v2.csv", index=False, encoding="utf-8-sig")

# ---------- 生命周期（商品级） ----------
base["month"] = base["order_month"]
mat = base.groupby(["product_id_std", "month"]).units.sum().unstack(fill_value=0)
months = [f"2025-{m:02d}" for m in range(6, 13)] + [f"2026-{m:02d}" for m in range(1, 12)]
mat = mat.reindex(columns=months, fill_value=0)

life_rows = []
for pid, row in mat.iterrows():
    y = row.values.astype(float)
    peak3 = max(y[i:i + 3].sum() for i in range(len(y) - 2)) / 3.0
    last3 = y[-3:].mean()
    prev3 = y[-6:-3].mean()
    first6 = y[:6].mean()
    ratio = last3 / prev3 if prev3 > 0 else (3.0 if last3 > 0 else 1.0)
    peak_ratio = last3 / peak3 if peak3 > 0 else 0.0
    if last3 < 10:
        stage = "衰退"
        reason = "近3月月均销量低于10件"
    elif ratio >= 1.15 and peak_ratio >= 0.70:
        stage = "成长"
        reason = "近3月/前3月≥1.15，且达到峰值3月均值的70%"
    elif ratio < 0.70 or peak_ratio < 0.45:
        stage = "衰退"
        reason = "近3月/前3月<0.70，或不足峰值3月均值的45%"
    else:
        stage = "成熟"
        reason = "未达到成长或衰退阈值"
    life_rows.append({
        "product_id_std": pid, "last3_units": round(last3, 2), "prev3_units": round(prev3, 2),
        "first6_units": round(first6, 2), "peak3_units": round(peak3, 2),
        "growth_ratio": round(ratio, 4), "peak_ratio": round(peak_ratio, 4),
        "last3_vs_first6": round(last3 / first6, 4) if first6 > 0 else np.nan,
        "stage": stage, "stage_reason": reason,
        "is_recovery": bool(last3 < first6 * 0.95),
    })
life = pd.DataFrame(life_rows).merge(
    products[["pid", "raw_codes", "product_name", "category", "launch_date", "cost_cny", "list_price_cny", "status"]],
    left_on="product_id_std", right_on="pid", how="left"
)
life["launch_date"] = pd.to_datetime(life["launch_date"]).dt.strftime("%Y-%m-%d")
life.to_csv(OUT / "lifecycle.csv", index=False, encoding="utf-8-sig")

# ---------- 商品与平台×商品指标 ----------
prod_metrics = agg(base, base_ret, ["product_id_std"]).merge(
    life[["product_id_std", "stage", "growth_ratio", "peak_ratio", "last3_vs_first6", "is_recovery",
          "product_name", "category", "status", "cost_cny", "list_price_cny", "raw_codes"]],
    on="product_id_std", how="left"
).sort_values("contrib", ascending=False)
prod_metrics.to_csv(OUT / "metrics_product.csv", index=False, encoding="utf-8-sig")

# 平台 × 商品：180 行
sku = agg(base, base_ret, ["platform", "product_id_std"]).merge(
    life[["product_id_std", "stage", "product_name", "category", "status", "is_recovery"]],
    on="product_id_std", how="left"
)

# 近3月/前3月销量增长（平台×商品）
base["month"] = base["order_month"]
pmat = base.groupby(["platform", "product_id_std", "month"]).units.sum().unstack(fill_value=0)
pmat = pmat.reindex(columns=months, fill_value=0)
growth_map = {}
for (pl, pid), row in pmat.iterrows():
    y = row.values.astype(float)
    l3, p3 = y[-3:].mean(), y[-6:-3].mean()
    growth_map[(pl, pid)] = l3 / p3 if p3 > 0 else (3.0 if l3 > 0 else 1.0)
sku["growth3"] = [growth_map.get((r.platform, r.product_id_std), 1.0) for r in sku.itertuples()]

sku = sku.merge(inv[["pid", "days_cover_onhand", "days_cover_available", "inv_missing"]],
                left_on="product_id_std", right_on="pid", how="left")

# 评分：固定阈值 + 排名，避免“拍脑袋权重”无法解释
def lin(x, a, b):
    return np.clip((x - a) / (b - a) * 100, 0, 100)

sku["s_margin"] = lin(sku["margin"], 0.20, 0.60)
sku["s_net"] = sku["net_gmv"].rank(pct=True) * 100
sku["s_growth"] = lin(sku["growth3"], 0.50, 2.00)
sku["s_refund"] = lin(sku["refund_rate_units"], 0.10, 0.00)
sku["s_ad"] = lin(sku["ad_share"], 0.20, 0.00)

def inv_score(x, missing):
    if missing or pd.isna(x):
        return 50.0
    if x < 15:
        return 40 + x / 15 * 20
    if x < 30:
        return 60 + (x - 15) / 15 * 40
    if x <= 90:
        return 100.0
    if x <= 180:
        return 100 - (x - 90) / 90 * 40
    if x <= 365:
        return 60 - (x - 180) / 185 * 40
    return 20.0

sku["s_inv"] = [inv_score(r.days_cover_onhand, r.inv_missing) for r in sku.itertuples()]
sku["score"] = (0.30 * sku.s_margin + 0.20 * sku.s_net + 0.20 * sku.s_growth +
                0.15 * sku.s_refund + 0.10 * sku.s_ad + 0.05 * sku.s_inv).round(1)

def action(r):
    if r.status != "在售":
        return "清仓"
    if r.score < 40:
        return "清仓"
    if r.stage == "衰退" and r.score < 50:
        return "清仓"
    if r.stage in ("成长", "成熟") and r.score >= 78 and r.margin >= 0.50 and r.ad_share <= 0.08:
        if (not r.inv_missing) and pd.notna(r.days_cover_onhand) and r.days_cover_onhand < 15:
            return "观察"  # 库存不足 15 天，先补货，不直接加预算
        return "加码"
    if r.score >= 55:
        return "维持"
    return "观察"

sku["action"] = sku.apply(action, axis=1)
sku["rank"] = sku["score"].rank(ascending=False, method="min").astype(int)
sku.to_csv(OUT / "sku_score.csv", index=False, encoding="utf-8-sig")

# ---------- 平台汇总 ----------
platform.to_csv(OUT / "metrics_platform.csv", index=False, encoding="utf-8-sig")
category.to_csv(OUT / "metrics_category.csv", index=False, encoding="utf-8-sig")

# ---------- 退款原因 ----------
reason = base_ret.groupby("reason_std").agg(
    units=("units_capped", "sum"), refund_cny=("refund_cny", "sum"), rows=("return_id", "count")
).reset_index()
reason["units_share"] = reason["units"] / reason["units"].sum()
reason["amount_share"] = reason["refund_cny"] / reason["refund_cny"].sum()
reason = reason.sort_values("units", ascending=False)
reason.to_csv(OUT / "refund_reason.csv", index=False, encoding="utf-8-sig")

reason_platform = base_ret.groupby(["platform", "reason_std"]).agg(
    units=("units_capped", "sum"), refund_cny=("refund_cny", "sum")
).reset_index()
reason_platform.to_csv(OUT / "refund_reason_platform.csv", index=False, encoding="utf-8-sig")

# ---------- 退款归属对照（退款月 vs 订单月） ----------
rm = base_ret.groupby("return_month").agg(ret_units=("units_capped", "sum"), ret_cny=("refund_cny", "sum")).rename_axis("month").reset_index()
om = base_ret.groupby("order_month").agg(ord_units=("units_capped", "sum"), ord_cny=("refund_cny", "sum")).rename_axis("month").reset_index()
attr = rm.merge(om, on="month", how="outer").fillna(0.0)
attr["diff_units"] = attr["ret_units"] - attr["ord_units"]
attr["diff_cny"] = attr["ret_cny"] - attr["ord_cny"]
attr.to_csv(OUT / "refund_attribution_compare.csv", index=False, encoding="utf-8-sig")

# ---------- 汇率对照 ----------
# 月末汇率
fx["month"] = fx["date"].dt.to_period("M").astype(str)
fx_month_end = fx.sort_values("date").groupby(["month", "currency"]).tail(1)[["month", "currency", "rate_to_cny"]].rename(columns={"rate_to_cny": "month_end_rate", "month": "order_month"})
base_fx = base.merge(fx_month_end, on=["order_month", "currency"], how="left", validate="many_to_one")
base_fx["gmv_monthend"] = base_fx["revenue_local"] * base_fx["month_end_rate"]
fx_compare = pd.DataFrame([{
    "gmv_orderdate": base_fx["gmv_cny"].sum(),
    "gmv_monthend": base_fx["gmv_monthend"].sum(),
    "diff": base_fx["gmv_monthend"].sum() - base_fx["gmv_cny"].sum(),
    "diff_pct": base_fx["gmv_monthend"].sum() / base_fx["gmv_cny"].sum() - 1,
}])
fx_compare.to_csv(OUT / "fx_compare.csv", index=False, encoding="utf-8-sig")

# 2027-01 TikTok 情景
jan = full[(full["date"] >= "2027-01-01") & (full["date"] <= "2027-01-31") & (full["platform"] == "TikTokShop-UK")].copy()
dec_rate = float(fx[(fx["currency"] == "GBP") & (fx["date"] <= "2026-12-31")].sort_values("date").iloc[-1]["rate_to_cny"])
jan_end_rate = float(fx[(fx["currency"] == "GBP") & (fx["date"] <= "2027-01-31")].sort_values("date").iloc[-1]["rate_to_cny"])
jan["gmv_fixed_dec"] = jan["revenue_local"] * dec_rate
jan["gmv_monthend"] = jan["revenue_local"] * jan_end_rate
fx_scenario = pd.DataFrame([{
    "month": "2027-01", "platform": "TikTokShop-UK", "units": int(jan.units.sum()),
    "gmv_actual": jan.gmv_cny.sum(), "gmv_fixed_dec_rate": jan.gmv_fixed_dec.sum(),
    "gmv_monthend_rate": jan.gmv_monthend.sum(),
    "dec_rate": dec_rate, "jan_end_rate": jan_end_rate,
    "fx_effect_vs_fixed": jan.gmv_cny.sum() - jan.gmv_fixed_dec.sum(),
    "fx_effect_vs_fixed_pct": jan.gmv_cny.sum() / jan.gmv_fixed_dec.sum() - 1,
    "monthend_effect": jan.gmv_monthend.sum() - jan.gmv_cny.sum(),
}])
fx_scenario.to_csv(OUT / "fx_scenario_2027_01.csv", index=False, encoding="utf-8-sig")

# ---------- 变更对照：v1 vs v2 ----------
def total(df):
    return {
        "gmv": float(df.gmv_cny.sum()), "net_gmv": float(df.net_gmv_cny.sum()),
        "ad": float(df.ad_cny.sum()), "cogs": float(df.cogs_cny.sum()),
        "contrib": float(df.contrib_cny.sum()), "units": int(df.units.sum()),
        "refund_units": float(df.refund_units.sum()), "refund_cny": float(df.refund_cny.sum()),
        "margin": float(df.contrib_cny.sum() / df.net_gmv_cny.sum()),
        "ad_share": float(df.ad_cny.sum() / df.gmv_cny.sum()),
        "refund_rate_units": float(df.refund_units.sum() / df.units.sum()),
    }

v1_total = total(base)
v2_total = total(full)
ext = full[full["period"] == "ext"]
ext_total = total(ext)
share_v1 = (base.groupby("platform").gmv_cny.sum() / base.gmv_cny.sum()).to_dict()
share_v2 = (full.groupby("platform").gmv_cny.sum() / full.gmv_cny.sum()).to_dict()
# ---------- 全期生命周期（仅用于稳定性检验，不作为主结论） ----------
full["month"] = full["order_month"]
months_v2 = [f"2025-{m:02d}" for m in range(6, 13)] + [f"2026-{m:02d}" for m in range(1, 13)] + [f"2027-{m:02d}" for m in range(1, 3)]
mat_v2 = full.groupby(["product_id_std", "month"]).units.sum().unstack(fill_value=0).reindex(columns=months_v2, fill_value=0)
v2_rows = []
for pid, row in mat_v2.iterrows():
    y = row.values.astype(float)
    peak3 = max(y[i:i + 3].sum() for i in range(len(y) - 2)) / 3.0
    last3, prev3 = y[-3:].mean(), y[-6:-3].mean()
    ratio = last3 / prev3 if prev3 > 0 else (3.0 if last3 > 0 else 1.0)
    peak_ratio = last3 / peak3 if peak3 > 0 else 0.0
    if last3 < 10:
        stage = "衰退"
    elif ratio >= 1.15 and peak_ratio >= 0.70:
        stage = "成长"
    elif ratio < 0.70 or peak_ratio < 0.45:
        stage = "衰退"
    else:
        stage = "成熟"
    v2_rows.append({"product_id_std": pid, "stage_v2": stage, "growth_ratio_v2": round(ratio, 4),
                    "peak_ratio_v2": round(peak_ratio, 4), "last3_units_v2": round(last3, 2)})
life_v2 = pd.DataFrame(v2_rows)
life_v2 = life.merge(life_v2, on="product_id_std", how="left")
life_v2.to_csv(OUT / "lifecycle_v2.csv", index=False, encoding="utf-8-sig")
stage_changes = int((life_v2["stage"] != life_v2["stage_v2"]).sum())

# 全期平台/价格带/停售（用于稳定性表）
full_platform = agg(full, full_ret, ["platform"]).sort_values("contrib", ascending=False)
full_common_ad = float(full.ad_cny.sum() / full.gmv_cny.sum())
full_platform["ad_common"] = full_platform["gmv"] * full_common_ad
full_platform["contrib_common"] = full_platform["net_gmv"] - full_platform["cogs"] - full_platform["ad_common"]
full_platform["margin_common"] = full_platform["contrib_common"] / full_platform["net_gmv"]
full_platform.to_csv(OUT / "platform_common_ad_v2.csv", index=False, encoding="utf-8-sig")

full_band = full.copy()
full_band["price_band"] = pd.cut(full_band["price_cny"], bins=[-0.01, 50, 100, 200, 1e9],
                                 labels=["<50元", "50—100元", "100—200元", "200元以上"])
full_band = agg(full_band, full_ret, ["price_band"]).sort_values("price_band")
full_band.to_csv(OUT / "metrics_price_band_v2.csv", index=False, encoding="utf-8-sig")

full_stopped = full[full["product_id_std"].isin(products.loc[products.status != "在售", "pid"])]
stopped_v2 = {
    "gmv": float(full_stopped.gmv_cny.sum()),
    "contrib": float(full_stopped.contrib_cny.sum()),
    "gmv_share": float(full_stopped.gmv_cny.sum() / full.gmv_cny.sum()),
    "contrib_share": float(full_stopped.contrib_cny.sum() / full.contrib_cny.sum()),
}

change = {
    "v1": v1_total, "v2": v2_total, "ext": ext_total,
    "share_v1": {k: float(v) for k, v in share_v1.items()},
    "share_v2": {k: float(v) for k, v in share_v2.items()},
    "ext_rows": int(len(ext)),
    "ext_platforms": ext.platform.value_counts().to_dict(),
    "ext_date_min": str(ext.date.min().date()), "ext_date_max": str(ext.date.max().date()),
    "naive_tiktok_share": float(share_v2.get("TikTokShop-UK", 0)),
    "base_tiktok_share": float(share_v1.get("TikTokShop-UK", 0)),
    "stage_changes_v2": stage_changes,
    "stopped_v2": stopped_v2,
    "full_common_gap_pp": float((full_platform["margin_common"].max() - full_platform["margin_common"].min()) * 100),
    "full_original_gap_pp": float((full_platform["margin"].max() - full_platform["margin"].min()) * 100),
}

with open(OUT / "change_summary.json", "w", encoding="utf-8") as f:
    json.dump(change, f, ensure_ascii=False, indent=2)



# ---------- 洞察证据 ----------
common_ad = float(base.ad_cny.sum() / base.gmv_cny.sum())
plat_common = platform.copy()
plat_common["ad_common"] = plat_common["gmv"] * common_ad
plat_common["contrib_common"] = plat_common["net_gmv"] - plat_common["cogs"] - plat_common["ad_common"]
plat_common["margin_common"] = plat_common["contrib_common"] / plat_common["net_gmv"]
plat_common["margin_gap_vs_best"] = plat_common["margin_common"].max() - plat_common["margin_common"]
plat_common["margin_gap_original"] = plat_common["margin"].max() - plat_common["margin"]
plat_common.to_csv(OUT / "platform_common_ad.csv", index=False, encoding="utf-8-sig")

# 停售商品
stopped = prod_metrics[prod_metrics.status != "在售"].copy()
stopped_summary = {
    "n": int(len(stopped)),
    "gmv": float(stopped.gmv.sum()),
    "contrib": float(stopped.contrib.sum()),
    "gmv_share": float(stopped.gmv.sum() / prod_metrics.gmv.sum()),
    "contrib_share": float(stopped.contrib.sum() / prod_metrics.contrib.sum()),
    "items": stopped[["product_id_std", "product_name", "category", "gmv", "contrib", "margin", "stage"]].to_dict("records"),
}

# 成长组恢复比例
growth = life[life.stage == "成长"].copy()
recovery = {
    "growth_n": int(len(growth)),
    "recovery_n": int(growth.is_recovery.sum()),
    "recovery_share": float(growth.is_recovery.mean()) if len(growth) else 0,
    "true_growth_n": int((~growth.is_recovery).sum()),
    "growth_list": growth[["product_id_std", "growth_ratio", "last3_vs_first6", "is_recovery"]].to_dict("records"),
}

# 头部/长尾集中度
prod_sorted = prod_metrics.sort_values("contrib", ascending=False)
top10 = prod_sorted.head(10)
bottom20 = prod_sorted.tail(20)
concentration = {
    "top10_contrib_share": float(top10.contrib.sum() / prod_sorted.contrib.sum()),
    "top10_gmv_share": float(top10.gmv.sum() / prod_sorted.gmv.sum()),
    "bottom20_contrib_share": float(bottom20.contrib.sum() / prod_sorted.contrib.sum()),
    "bottom20_gmv_share": float(bottom20.gmv.sum() / prod_sorted.gmv.sum()),
    "negative_contrib_skus": int((prod_sorted.contrib < 0).sum()),
}

insight_evidence = {
    "common_ad_share": common_ad,
    "platform_original_margin": platform.set_index("platform")["margin"].to_dict(),
    "platform_common_margin": plat_common.set_index("platform")["margin_common"].to_dict(),
    "original_gap_pp": float((platform["margin"].max() - platform["margin"].min()) * 100),
    "common_gap_pp": float((plat_common["margin_common"].max() - plat_common["margin_common"].min()) * 100),
    "price_band": price_band.to_dict("records"),
    "stopped": stopped_summary,
    "growth_recovery": recovery,
    "concentration": concentration,
    "reason": reason.to_dict("records"),
    "full_platform": full_platform.to_dict("records"),
    "full_price_band": full_band.to_dict("records"),
    "stage_changes_v2": stage_changes,
    "full_common_gap_pp": float((full_platform["margin_common"].max() - full_platform["margin_common"].min()) * 100),
    "full_original_gap_pp": float((full_platform["margin"].max() - full_platform["margin"].min()) * 100),
    "stopped_v2": stopped_v2,
}
with open(OUT / "insight_evidence.json", "w", encoding="utf-8") as f:
    json.dump(insight_evidence, f, ensure_ascii=False, indent=2)

# ---------- KPI 汇总 ----------
kpi = {
    "period": "2025-06-01—2026-11-30",
    "raw_products": int(len(products)),
    "std_products": int(products.pid.nunique()),
    "platforms": platform.to_dict("records"),
    "category": category.to_dict("records"),
    "v1": v1_total,
    "v2": v2_total,
    "ext": ext_total,
    "lifecycle_counts": life.stage.value_counts().to_dict(),
    "action_counts": sku.action.value_counts().to_dict(),
    "action_summary": sku.groupby("action").agg(n=("score", "size"), gmv=("gmv", "sum"), contrib=("contrib", "sum")).reset_index().to_dict("records"),
    "sku_rows": int(len(sku)),
    "inventory_missing": int(inv.inv_missing.sum()),
    "inventory_missing_gmv_share": float(base[base.product_id_std.isin(inv.loc[inv.inv_missing, "pid"])].gmv_cny.sum() / base.gmv_cny.sum()),
    "zero_unit_rows": int((base.units == 0).sum()),
    "capped_returns": int((returns.return_units_raw > returns.units).sum()) if "return_units_raw" in returns.columns else None,
}
with open(OUT / "kpi_summary.json", "w", encoding="utf-8") as f:
    json.dump(kpi, f, ensure_ascii=False, indent=2, default=str)

print(json.dumps({
    "v1": v1_total, "v2": v2_total, "ext": ext_total,
    "share_v1": change["share_v1"], "share_v2": change["share_v2"],
    "lifecycle": kpi["lifecycle_counts"], "actions": kpi["action_counts"],
    "common_gap_pp": insight_evidence["common_gap_pp"],
    "original_gap_pp": insight_evidence["original_gap_pp"],
    "recovery": recovery,
    "concentration": concentration,
    "stopped": {k: stopped_summary[k] for k in ("n", "gmv", "contrib", "gmv_share", "contrib_share")},
}, ensure_ascii=False, indent=2, default=str))
