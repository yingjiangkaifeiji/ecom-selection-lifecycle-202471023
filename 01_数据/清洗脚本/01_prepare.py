# -*- coding: utf-8 -*-
"""
202471023 孙思怡 / 题目G
01_prepare.py：原始表 -> 可复核的清洗层。
只使用项目内相对路径；不覆盖 01_数据/原始数据。
"""
from pathlib import Path
import json
import pandas as pd
import numpy as np

BASE = Path(__file__).resolve().parents[2]
RAW = BASE / "01_数据" / "原始数据"
OUT = BASE / "01_数据" / "清洗后数据"
OUT.mkdir(parents=True, exist_ok=True)

AUDIT = {}

def read_csv(name):
    return pd.read_csv(RAW / name, encoding="utf-8-sig")

# ---------- 1. 读入 ----------
products = read_csv("products.csv")
sales = read_csv("sales_daily.csv")
fx = read_csv("fx_rates.csv")
inventory = read_csv("inventory.csv")
returns = read_csv("returns.csv")
sales_ext = read_csv("sales_daily_tiktok_ext.csv")
fx_ext = read_csv("fx_rates_ext.csv")

for df in (products, sales, fx, inventory, returns, sales_ext, fx_ext):
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"])
    for c in ("order_date", "return_date", "snapshot_date", "launch_date"):
        if c in df.columns:
            df[c] = pd.to_datetime(df[c])

AUDIT["raw_rows"] = {
    "products": int(len(products)),
    "sales_daily": int(len(sales)),
    "fx_rates": int(len(fx)),
    "inventory": int(len(inventory)),
    "returns": int(len(returns)),
    "sales_daily_tiktok_ext": int(len(sales_ext)),
    "fx_rates_ext": int(len(fx_ext)),
}

# ---------- 2. 主键与关联审计 ----------
AUDIT["keys"] = {
    "products_unique": int(products.product_id.nunique()),
    "sales_unique": int(sales.sale_id.nunique()),
    "returns_unique": int(returns.return_id.nunique()),
    "fx_unique_date_currency": int(fx[["date", "currency"]].drop_duplicates().shape[0]),
    "inventory_unique_sku_date": int(inventory[["product_id", "snapshot_date"]].drop_duplicates().shape[0]),
}
AUDIT["returns_linkable"] = int(returns.sale_id.isin(sales.sale_id).sum())

# ---------- 3. 同款异码 ----------
alias_map = {"P005B": "P005"}
products["product_id_std"] = products["product_id"].replace(alias_map)
sales["product_id_std"] = sales["product_id"].replace(alias_map)
returns["product_id_std"] = returns["product_id"].replace(alias_map)
inventory["product_id_std"] = inventory["product_id"].replace(alias_map)
sales_ext["product_id_std"] = sales_ext["product_id"].replace(alias_map)
AUDIT["alias"] = {
    "rule": "名称、成本、标准售价、品类四项一致，且编码仅差 B 后缀",
    "raw_skus": int(products.product_id.nunique()),
    "std_skus": int(products.product_id_std.nunique()),
    "mapping": alias_map,
}

# 商品维表（标准 SKU）
prod_cols = ["product_id_std", "product_name", "category", "launch_date", "cost_cny", "list_price_cny", "status"]
prod_std = products[prod_cols].drop_duplicates("product_id_std").rename(columns={"product_id_std": "pid"})
# 保留一个原始编码示例
prod_std = prod_std.merge(
    products.groupby("product_id_std")["product_id"].agg(lambda s: "/".join(sorted(s))).rename("raw_codes"),
    left_on="pid", right_index=True, how="left"
)

# ---------- 4. 汇率 ----------
fx_all = pd.concat([fx, fx_ext], ignore_index=True).drop_duplicates(["date", "currency"], keep="last")
fx_all = fx_all.sort_values(["date", "currency"])

# ---------- 5. 销售明细 ----------
def enrich_sales(df, period):
    df = df.copy()
    df["period"] = period
    df = df.merge(prod_std[["pid", "category", "cost_cny", "list_price_cny", "status", "launch_date"]],
                  left_on="product_id_std", right_on="pid", how="left", validate="many_to_one")
    df = df.merge(fx_all, on=["date", "currency"], how="left", validate="many_to_one")
    df["gmv_cny"] = df["revenue_local"] * df["rate_to_cny"]
    df["ad_cny"] = df["ad_spend_local"] * df["rate_to_cny"]
    df["price_cny"] = df["unit_price_local"] * df["rate_to_cny"]
    df["order_month"] = df["date"].dt.to_period("M").astype(str)
    return df

sales_all = enrich_sales(pd.concat([sales, sales_ext], ignore_index=True), "ext")
sales_all["period"] = np.where(sales_all["date"] <= pd.Timestamp("2026-11-30"), "base", "ext")

AUDIT["fx_missing_sales"] = int(sales_all["rate_to_cny"].isna().sum())
AUDIT["revenue_formula_diff"] = float((sales_all["revenue_local"] - sales_all["units"] * sales_all["unit_price_local"]).abs().max())
AUDIT["zero_unit_rows"] = int((sales_all["units"] == 0).sum())
AUDIT["negative_unit_rows"] = int((sales_all["units"] < 0).sum())

# ---------- 6. 退货清洗与截断 ----------
# 原因归并：七天无理由 -> 不喜欢；质量问题 -> 质量
reason_map = {"七天无理由": "不喜欢", "质量问题": "质量"}
returns["reason_std"] = returns["reason"].replace(reason_map)

# 每个 sale 的退货总量；超过销量的按比例截断，保留原因结构
rsum = returns.groupby("sale_id").agg(
    return_units_raw=("units", "sum"),
    return_rows=("return_id", "count"),
).reset_index()
sales_key = sales_all[["sale_id", "units"]].drop_duplicates("sale_id")
rsum = rsum.merge(sales_key, on="sale_id", how="left", validate="one_to_one")
rsum["cap_factor"] = np.where(rsum["return_units_raw"] > rsum["units"],
                              rsum["units"] / rsum["return_units_raw"], 1.0)
rsum["return_units_capped"] = rsum["return_units_raw"] * rsum["cap_factor"]
rsum["is_capped"] = rsum["return_units_raw"] > rsum["units"]
AUDIT["returns_cap"] = {
    "raw_units": float(rsum["return_units_raw"].sum()),
    "capped_units": float(rsum["return_units_capped"].sum()),
    "excess_units": float((rsum["return_units_raw"] - rsum["return_units_capped"]).sum()),
    "capped_sale_ids": int(rsum["is_capped"].sum()),
    "capped_examples": rsum.loc[rsum["is_capped"], ["sale_id", "units", "return_units_raw", "return_units_capped"]]
                              .sort_values("return_units_raw", ascending=False).head(8).to_dict("records"),
}

returns_clean = returns.merge(rsum[["sale_id", "cap_factor", "return_units_capped", "is_capped"]], on="sale_id", how="left", validate="many_to_one")
returns_clean["units_capped"] = returns_clean["units"] * returns_clean["cap_factor"]
returns_clean["return_month"] = returns_clean["return_date"].dt.to_period("M").astype(str)
returns_clean["order_month"] = returns_clean["order_date"].dt.to_period("M").astype(str)
returns_clean = returns_clean.merge(
    sales_all[["sale_id", "date", "unit_price_local", "currency", "rate_to_cny", "platform", "product_id_std"]],
    on="sale_id", how="left", validate="many_to_one", suffixes=("", "_sale")
)
returns_clean["refund_cny"] = returns_clean["units_capped"] * returns_clean["unit_price_local"] * returns_clean["rate_to_cny"]
returns_clean["period"] = np.where(returns_clean["order_date"] <= pd.Timestamp("2026-11-30"), "base", "ext")
returns_clean = returns_clean.rename(columns={"product_id_std_sale": "pid"})
if "pid" not in returns_clean.columns:
    returns_clean["pid"] = returns_clean["product_id_std"]

AUDIT["reason_counts_raw"] = returns["reason"].value_counts().to_dict()
AUDIT["reason_counts_std"] = returns["reason_std"].value_counts().to_dict()
AUDIT["return_month_vs_order_month_cross"] = int((returns_clean["return_month"] != returns_clean["order_month"]).sum())
AUDIT["return_date_max"] = str(returns_clean["return_date"].max().date())
AUDIT["order_date_max"] = str(returns_clean["order_date"].max().date())

# ---------- 7. 销售汇总退款 ----------
ref_sale = returns_clean.groupby("sale_id").agg(
    refund_units=("units_capped", "sum"),
    refund_cny=("refund_cny", "sum"),
).reset_index()
sales_clean = sales_all.merge(ref_sale, on="sale_id", how="left", validate="one_to_one")
sales_clean[["refund_units", "refund_cny"]] = sales_clean[["refund_units", "refund_cny"]].fillna(0.0)
sales_clean["net_units"] = sales_clean["units"] - sales_clean["refund_units"]
sales_clean["net_gmv_cny"] = sales_clean["gmv_cny"] - sales_clean["refund_cny"]
sales_clean["cogs_cny"] = sales_clean["units"] * sales_clean["cost_cny"]  # 保守：退货不冲减成本
sales_clean["cogs_net_cny"] = sales_clean["net_units"] * sales_clean["cost_cny"]
sales_clean["contrib_cny"] = sales_clean["net_gmv_cny"] - sales_clean["cogs_cny"] - sales_clean["ad_cny"]
sales_clean["refund_rate_units"] = np.where(sales_clean["units"] > 0, sales_clean["refund_units"] / sales_clean["units"], 0.0)
sales_clean["ad_share"] = np.where(sales_clean["gmv_cny"] > 0, sales_clean["ad_cny"] / sales_clean["gmv_cny"], 0.0)
sales_clean["contrib_margin"] = np.where(sales_clean["net_gmv_cny"] > 0, sales_clean["contrib_cny"] / sales_clean["net_gmv_cny"], np.nan)

# ---------- 8. 库存可用天数 ----------
# 最新快照 + 近 90 天日均销量；缺失快照不强补
inv = inventory.copy()
inv["pid"] = inv["product_id_std"]
inv["snapshot_date"] = pd.to_datetime(inv["snapshot_date"])
latest_date = inv["snapshot_date"].max()
inv_latest = inv[inv["snapshot_date"] == latest_date].copy()
inv_latest = inv_latest.merge(prod_std[["pid", "category", "status"]], on="pid", how="left", validate="one_to_one")

last90_start = pd.Timestamp("2026-09-01")
last90 = sales_all[(sales_all["date"] >= last90_start) & (sales_all["date"] <= pd.Timestamp("2026-11-30"))]
daily = last90.groupby("pid").agg(units90=("units", "sum")).reset_index()
daily["daily_units"] = daily["units90"] / 91.0
inv_latest = inv_latest.merge(daily[["pid", "daily_units"]], on="pid", how="left", validate="one_to_one")
inv_latest["daily_units"] = inv_latest["daily_units"].fillna(0.0)
inv_latest["available_units"] = inv_latest["on_hand"] + inv_latest["in_transit"]
inv_latest["days_cover_onhand"] = np.where(inv_latest["daily_units"] > 0, inv_latest["on_hand"] / inv_latest["daily_units"], np.nan)
inv_latest["days_cover_available"] = np.where(inv_latest["daily_units"] > 0, inv_latest["available_units"] / inv_latest["daily_units"], np.nan)
inv_latest["inv_missing"] = False

# 给所有标准 SKU 补缺失标记
inv_all = prod_std[["pid", "category", "status"]].copy()
inv_all = inv_all.merge(inv_latest[["pid", "snapshot_date", "on_hand", "in_transit", "available_units", "days_cover_onhand", "days_cover_available"]], on="pid", how="left")
inv_all["inv_missing"] = inv_all["snapshot_date"].isna()
AUDIT["inventory_coverage"] = {
    "snapshot_date": str(latest_date.date()),
    "skus_with_snapshot": int(inv_all["inv_missing"].eq(False).sum()),
    "skus_missing": int(inv_all["inv_missing"].sum()),
    "missing_pids": inv_all.loc[inv_all["inv_missing"], "pid"].tolist(),
}

# ---------- 9. 扩展期审计 ----------
AUDIT["ext"] = {
    "rows": int((sales_clean["period"] == "ext").sum()),
    "date_min": str(sales_clean.loc[sales_clean["period"] == "ext", "date"].min().date()),
    "date_max": str(sales_clean.loc[sales_clean["period"] == "ext", "date"].max().date()),
    "platforms": sales_clean.loc[sales_clean["period"] == "ext", "platform"].value_counts().to_dict(),
    "gmv_cny": float(sales_clean.loc[sales_clean["period"] == "ext", "gmv_cny"].sum()),
}
gbp = fx_ext[fx_ext["currency"] == "GBP"].sort_values("date")
gbp_jan = gbp[(gbp["date"] >= "2027-01-01") & (gbp["date"] <= "2027-01-31")]
AUDIT["gbp_2027_01"] = {
    "min": float(gbp_jan["rate_to_cny"].min()),
    "max": float(gbp_jan["rate_to_cny"].max()),
    "first": float(gbp_jan.iloc[0]["rate_to_cny"]),
    "last": float(gbp_jan.iloc[-1]["rate_to_cny"]),
    "change_pct": float(gbp_jan.iloc[-1]["rate_to_cny"] / gbp_jan.iloc[0]["rate_to_cny"] - 1),
}
AUDIT["gbp_dec_2026_last"] = float(gbp[gbp["date"] <= "2026-12-31"].iloc[-1]["rate_to_cny"])

# ---------- 10. 写出 ----------
sales_clean.to_csv(OUT / "sales_clean.csv", index=False, encoding="utf-8-sig")
returns_clean.to_csv(OUT / "returns_clean.csv", index=False, encoding="utf-8-sig")
prod_std.to_csv(OUT / "products_clean.csv", index=False, encoding="utf-8-sig")
inv_all.to_csv(OUT / "inventory_clean.csv", index=False, encoding="utf-8-sig")
fx_all.to_csv(OUT / "fx_clean.csv", index=False, encoding="utf-8-sig")
with open(OUT / "quality_summary.json", "w", encoding="utf-8") as f:
    json.dump(AUDIT, f, ensure_ascii=False, indent=2, default=str)

print(json.dumps({k: AUDIT[k] for k in ("raw_rows", "keys", "alias", "returns_cap", "inventory_coverage", "gbp_2027_01")}, ensure_ascii=False, indent=2))
