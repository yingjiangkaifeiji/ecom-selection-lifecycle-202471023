# -*- coding: utf-8 -*-
"""07_dashboard.py：生成离线单文件选品看板（4 类筛选联动、6 图 1 表）。"""
from pathlib import Path
import json
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parents[2]
CLEAN = BASE / "01_数据" / "清洗后数据"
MID = BASE / "02_分析" / "中间结果"
OUT = BASE / "03_应用"
OUT.mkdir(parents=True, exist_ok=True)

sales = pd.read_csv(CLEAN / "sales_clean.csv", parse_dates=["date"])
returns = pd.read_csv(CLEAN / "returns_clean.csv", parse_dates=["order_date", "return_date"])
life = pd.read_csv(MID / "lifecycle.csv")
sku_static = pd.read_csv(MID / "sku_score.csv")
kpi = json.load(open(MID / "kpi_summary.json", encoding="utf-8"))
change = json.load(open(MID / "change_summary.json", encoding="utf-8"))

sales["price_band"] = pd.cut(sales["price_cny"], bins=[-0.01, 50, 100, 200, 1e9],
                             labels=["<50元", "50—100元", "100—200元", "200元以上"]).astype(str)
stage_map = life.set_index("product_id_std")["stage"].to_dict()
sales["stage"] = sales["product_id_std"].map(stage_map).fillna("未知")
sales["month"] = sales["order_month"]

# 月度 × 平台 × SKU：看板最小事实粒度
monthly = sales.groupby(["month", "platform", "product_id_std", "category", "stage", "status", "price_band"], observed=True).agg(
    gmv=("gmv_cny", "sum"), net=("net_gmv_cny", "sum"), ad=("ad_cny", "sum"),
    cogs=("cogs_cny", "sum"), contrib=("contrib_cny", "sum"),
    units=("units", "sum"), refund_units=("refund_units", "sum"), refund_cny=("refund_cny", "sum")
).reset_index()
monthly = monthly.round({"gmv": 2, "net": 2, "ad": 2, "cogs": 2, "contrib": 2,
                         "units": 2, "refund_units": 2, "refund_cny": 2})

# 退款原因：按订单月归属
returns["month"] = returns["order_month"]
r = returns.merge(sales[["sale_id", "category"]].drop_duplicates("sale_id"), on="sale_id", how="left")
reason = r.groupby(["month", "platform", "category", "reason_std"], observed=True).agg(
    units=("units_capped", "sum"), refund_cny=("refund_cny", "sum")
).reset_index().round({"units": 2, "refund_cny": 2})

# SKU 静态评分（基础期）
static = sku_static[["product_id_std", "platform", "category", "stage", "score", "action",
                     "margin", "ad_share", "refund_rate_units", "gmv", "inv_missing", "days_cover_onhand"]].copy()
static = static.rename(columns={"product_id_std": "pid"})
static["inv_missing"] = static["inv_missing"].fillna(False).astype(bool)

data = {
    "monthly": monthly.to_dict("records"),
    "reasons": reason.to_dict("records"),
    "sku": static.to_dict("records"),
    "meta": {
        "student": "202471023 孙思怡",
        "topic": "题目G 跨境电商选品与商品生命周期分析助手",
        "v1": change["v1"], "v2": change["v2"], "ext": change["ext"],
        "share_v1": change["share_v1"], "share_v2": change["share_v2"],
        "stage_changes": change.get("stage_changes_v2", 44),
        "inventory_missing": kpi.get("inventory_missing", 20),
    }
}
DATA_JSON = json.dumps(data, ensure_ascii=False, separators=(",", ":"))

HTML = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>澜途出海 · 选品决策台（202471023 孙思怡）</title>
<style>
:root{
  --navy:#1F3A5F; --ink:#1F2933; --teal:#2A7F7F; --teal2:#3FA7A0; --gold:#C9A227;
  --coral:#D95F4B; --cream:#F7F4EC; --paper:#FFFDF8; --line:#D9E2E2; --muted:#6B7B7B;
}
*{box-sizing:border-box}
body{margin:0;background:var(--cream);color:var(--ink);font-family:"Noto Sans CJK SC","Microsoft YaHei",system-ui,sans-serif}
.wrap{max-width:1440px;margin:0 auto;padding:22px 26px 48px}
header{background:linear-gradient(120deg,#162B47 0%,#1F3A5F 55%,#2A5A6A 100%);color:#fff;border-radius:18px;padding:22px 26px 18px;position:relative;overflow:hidden}
header:after{content:"";position:absolute;right:-40px;top:-70px;width:300px;height:300px;border-radius:50%;background:rgba(255,255,255,.05)}
.kicker{font-size:12px;letter-spacing:.18em;opacity:.75;text-transform:uppercase}
h1{font-size:26px;margin:7px 0 4px;font-weight:700}
.sub{font-size:13px;opacity:.8;line-height:1.7}
.badge{display:inline-block;border:1px solid rgba(255,255,255,.25);border-radius:999px;padding:3px 10px;font-size:11px;margin:6px 6px 0 0;background:rgba(255,255,255,.07)}
.controls{background:var(--paper);border:1px solid var(--line);border-radius:16px;padding:14px 16px;margin:16px 0 14px;display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:12px;box-shadow:0 6px 18px rgba(31,58,95,.05);position:sticky;top:8px;z-index:10}
.field label{display:block;font-size:11px;color:var(--muted);margin-bottom:5px;font-weight:600}
.field select,.field input{width:100%;border:1px solid #CBD8D8;background:#fff;border-radius:9px;padding:8px 9px;font-size:12px;color:var(--ink);outline:none}
.field select:focus,.field input:focus{border-color:var(--teal);box-shadow:0 0 0 3px rgba(42,127,127,.10)}
.hint{font-size:11px;color:var(--muted);margin:-2px 0 14px;line-height:1.7}
.kpis{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:12px;margin:6px 0 16px}
.kpi{background:var(--paper);border:1px solid var(--line);border-radius:14px;padding:13px 14px;position:relative;overflow:hidden}
.kpi:before{content:"";position:absolute;left:0;top:0;bottom:0;width:4px;background:var(--teal)}
.kpi:nth-child(2):before{background:var(--navy)} .kpi:nth-child(3):before{background:var(--gold)}
.kpi:nth-child(4):before{background:var(--coral)} .kpi:nth-child(5):before{background:var(--teal2)}
.kpi:nth-child(6):before{background:#7A8FA6}
.kpi .lab{font-size:11px;color:var(--muted)}
.kpi .val{font-size:22px;font-weight:700;color:var(--navy);margin-top:2px;letter-spacing:-.02em}
.kpi .note{font-size:10px;color:var(--muted);margin-top:3px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}
.card{background:var(--paper);border:1px solid var(--line);border-radius:16px;padding:14px 14px 8px;box-shadow:0 6px 18px rgba(31,58,95,.04);min-width:0}
.card h2{font-size:13px;color:var(--navy);margin:0 0 2px;font-weight:700}
.card .cap{font-size:10.5px;color:var(--muted);margin:0 0 6px;line-height:1.5}
.chart{width:100%;height:auto;display:block}
.legend{display:flex;gap:12px;flex-wrap:wrap;font-size:10.5px;color:var(--muted);margin:2px 0 0 4px}
.dot{width:8px;height:8px;border-radius:50%;display:inline-block;margin-right:4px;vertical-align:1px}
.tablecard{margin-top:14px}
.tablehead{display:flex;justify-content:space-between;align-items:flex-end;gap:10px;margin-bottom:8px}
.tablehead .cap{margin:0}
.tablescroll{max-height:510px;overflow:auto;border:1px solid var(--line);border-radius:12px}
table{width:100%;border-collapse:collapse;font-size:11px}
thead th{position:sticky;top:0;background:var(--navy);color:#fff;text-align:left;padding:9px 8px;font-weight:600;white-space:nowrap;z-index:2}
tbody td{padding:7px 8px;border-bottom:1px solid #E8EFEF;white-space:nowrap}
tbody tr:nth-child(even){background:#FBFCFA}
tbody tr:hover{background:#F0F7F6}
.pill{display:inline-block;padding:2px 7px;border-radius:999px;font-size:10px;font-weight:600}
.p-add{background:#E3F3EF;color:#1F6B5E}.p-keep{background:#E8EEF7;color:#2F5D8A}
.p-watch{background:#FBF0D2;color:#8A6D1D}.p-clear{background:#FBE6E2;color:#A83E2E}
.empty{padding:24px;text-align:center;color:var(--muted);font-size:12px}
footer{margin-top:18px;color:var(--muted);font-size:10.5px;line-height:1.8;border-top:1px solid var(--line);padding-top:12px}
footer b{color:var(--navy)}
@media(max-width:1100px){.controls{grid-template-columns:repeat(3,1fr)}.kpis{grid-template-columns:repeat(3,1fr)}.grid{grid-template-columns:1fr}}
@media(max-width:680px){.wrap{padding:12px}.controls{grid-template-columns:repeat(2,1fr)}.kpis{grid-template-columns:repeat(2,1fr)}h1{font-size:20px}}
</style>
</head>
<body>
<div class="wrap">
<header>
  <div class="kicker">LANTU EXPORT / SELECTION DESK</div>
  <h1>澜途出海 · 选品决策台</h1>
  <div class="sub">202471023 孙思怡｜题目G 跨境电商选品与商品生命周期分析助手<br>
  基础期 2025-06—2026-11；延展期 2026-12—2027-02（仅 TikTokShop-UK）。离线单文件，无外部依赖。</div>
  <div>
    <span class="badge">订单日汇率</span><span class="badge">退款回订单月</span><span class="badge">P005B→P005</span><span class="badge">库存缺失不插值</span>
  </div>
</header>

<div class="controls">
  <div class="field"><label>版本 / 口径</label>
    <select id="version" onchange="versionChanged()">
      <option value="v1">基础期 18 个月（v1）</option>
      <option value="v2">全期 21 个月（v2）</option>
    </select></div>
  <div class="field"><label>平台</label><select id="platform" onchange="render()"><option value="all">全部平台</option><option>Amazon-US</option><option>Shopee-SG</option><option>TikTokShop-UK</option></select></div>
  <div class="field"><label>品类</label><select id="category" onchange="render()"><option value="all">全部品类</option><option>户外露营</option><option>家居收纳</option><option>厨房小电</option><option>宠物用品</option><option>健身器材</option></select></div>
  <div class="field"><label>生命周期</label><select id="life" onchange="render()"><option value="all">全部阶段</option><option>成长</option><option>成熟</option><option>衰退</option><option>导入</option></select></div>
  <div class="field"><label>起始月</label><input id="from" type="month" value="2025-06" onchange="render()"></div>
  <div class="field"><label>结束月</label><input id="to" type="month" value="2026-11" onchange="render()"></div>
</div>
<div class="hint" id="hint"></div>

<div class="kpis">
  <div class="kpi"><div class="lab">GMV</div><div class="val" id="k-gmv">—</div><div class="note">订单日汇率折算</div></div>
  <div class="kpi"><div class="lab">净 GMV</div><div class="val" id="k-net">—</div><div class="note">GMV − 退款</div></div>
  <div class="kpi"><div class="lab">贡献</div><div class="val" id="k-contrib">—</div><div class="note">净 GMV − 发货成本 − 广告</div></div>
  <div class="kpi"><div class="lab">贡献率</div><div class="val" id="k-margin">—</div><div class="note">贡献 ÷ 净 GMV</div></div>
  <div class="kpi"><div class="lab">广告占比</div><div class="val" id="k-ad">—</div><div class="note">广告 ÷ GMV</div></div>
  <div class="kpi"><div class="lab">退款率（件数）</div><div class="val" id="k-refund">—</div><div class="note">退款件数 ÷ 销量</div></div>
</div>

<div class="grid">
  <div class="card"><h2>1｜月度 GMV：三平台都在 19—31 万元区间波动</h2><div class="cap">按订单月汇总；线断点表示该月该平台无销售。延展期只有 TikTok，不能与另两平台直接比。</div><div id="c1"></div><div class="legend" id="l1"></div></div>
  <div class="card"><h2>2｜平台：规模几乎相同，差距在广告强度</h2><div class="cap">柱为净贡献率，折线为广告占比；基础期三平台 GMV 份额 33.1%—33.5%。</div><div id="c2"></div><div class="legend"><span><i class="dot" style="background:#2A7F7F"></i>净贡献率</span><span><i class="dot" style="background:#C9A227"></i>广告占比</span></div></div>
  <div class="card"><h2>3｜价格带：越低价，广告越重、贡献越薄</h2><div class="cap">按订单成交单价分箱；50—100 元组 GMV 占 7.3%，广告占 16.8%，是主要漏损带。</div><div id="c3"></div><div class="legend"><span><i class="dot" style="background:#2A7F7F"></i>净贡献率</span><span><i class="dot" style="background:#C9A227"></i>广告占比</span></div></div>
  <div class="card"><h2>4｜生命周期：60 个标准 SKU，导入期为 0</h2><div class="cap">近 3 月/前 3 月环比 + 峰值 3 月比 + 最低 10 件；阶段为商品级，平台筛选下复用。</div><div id="c4"></div><div class="cap" id="c4note"></div></div>
  <div class="card"><h2>5｜评分—广告强度地图：右下角是清仓区</h2><div class="cap">点大小为 GMV；评分为基础期固定分，避免延展期覆盖改变排序。</div><div id="c5"></div><div class="legend"><span><i class="dot" style="background:#2A7F7F"></i>加码</span><span><i class="dot" style="background:#2F5D8A"></i>维持</span><span><i class="dot" style="background:#C9A227"></i>观察</span><span><i class="dot" style="background:#D95F4B"></i>清仓</span></div></div>
  <div class="card"><h2>6｜退款原因：物流损坏第一，质量只占 17.9%</h2><div class="cap">按订单月归属；浅色为件数占比，深色为金额占比。跨月退货会在 10 月/12 月形成错位。</div><div id="c6"></div><div class="legend"><span><i class="dot" style="background:#9FC3BE"></i>件数占比</span><span><i class="dot" style="background:#1F3A5F"></i>金额占比</span></div></div>
</div>

<div class="card tablecard">
  <div class="tablehead"><div><h2>明细表｜按评分排序的平台 × SKU</h2><div class="cap" id="tcap"></div></div><div class="cap">显示前 30 行；评分与动作为基础期固定值。</div></div>
  <div class="tablescroll"><table><thead><tr><th>SKU</th><th>平台</th><th>品类</th><th>阶段</th><th>GMV（万）</th><th>贡献率</th><th>广告占比</th><th>退款率</th><th>评分</th><th>动作</th></tr></thead><tbody id="tbody"></tbody></table></div>
  <div class="empty" id="empty" style="display:none">当前筛选无数据；请放宽时间或筛选条件。</div>
</div>

<footer>
<b>读法：</b>先选平台+品类（现场答辩切片），再看 KPI 与 6 图；时间与生命周期是联动过滤器。v1 为基础期 18 个月，v2 为全期 21 个月。<br>
<b>口径：</b>GMV 按订单日汇率逐笔折算；退款按原订单月回填；P005B 已并入 P005；商品成本按发货件计，退货不冲减；库存只有 40/60 个 SKU 有快照，缺失标中性 50 分。<br>
<b>限制：</b>延展期只有 TikTokShop-UK，且没有新退货；全期份额、退款率、生命周期均不可与基础期直接比较。看板中的“全期”只用于规模与汇率响应，不用于平台效率排名。
</footer>
</div>

<script>
const DATA = __DATA__;
const MONTHLY = DATA.monthly, REASONS = DATA.reasons, SKU = DATA.sku, META = DATA.meta;
const PLAT = ["Amazon-US","Shopee-SG","TikTokShop-UK"];
const PCOL = {"Amazon-US":"#2F5D8A","Shopee-SG":"#2A9D8F","TikTokShop-UK":"#E76F51"};
const ACTCOL = {"加码":"#2A7F7F","维持":"#2F5D8A","观察":"#C9A227","清仓":"#D95F4B"};
const STAGES = ["成长","成熟","衰退","导入"];
const BANDS = ["<50元","50—100元","100—200元","200元以上"];
const REASONS_ORDER = ["物流损坏","不喜欢","重复下单","质量","尺码"];

const fmtInt = v => new Intl.NumberFormat("zh-CN",{maximumFractionDigits:0}).format(v||0);
const fmtW = v => (v/10000).toFixed(1);
const pct = v => (isFinite(v)? (v*100).toFixed(1)+"%" : "—");
const esc = s => String(s==null?"":s).replace(/[&<>"]/g, c=>({"&":"&amp;","<":"&lt;",">":"&gt;","\"":"&quot;"}[c]));

function state(){
  return {v:document.getElementById("version").value,
          platform:document.getElementById("platform").value,
          category:document.getElementById("category").value,
          life:document.getElementById("life").value,
          from:document.getElementById("from").value,
          to:document.getElementById("to").value};
}
function versionChanged(){
  const v=document.getElementById("version").value;
  document.getElementById("from").value="2025-06";
  document.getElementById("to").value = v==="v1" ? "2026-11" : "2027-02";
  render();
}
function filterRows(){
  const s=state();
  return MONTHLY.filter(r=> r.month>=s.from && r.month<=s.to &&
    (s.platform==="all"||r.platform===s.platform) &&
    (s.category==="all"||r.category===s.category) &&
    (s.life==="all"||r.stage===s.life));
}
function agg(rows, keys){
  const m=new Map();
  for(const r of rows){
    const k=keys.map(x=>r[x]).join("||");
    if(!m.has(k)) m.set(k,{key:k, vals:keys.map(x=>r[x]), gmv:0,net:0,ad:0,cogs:0,contrib:0,units:0,refund_units:0,refund_cny:0});
    const o=m.get(k);
    o.gmv+=r.gmv; o.net+=r.net; o.ad+=r.ad; o.cogs+=r.cogs; o.contrib+=r.contrib;
    o.units+=r.units; o.refund_units+=r.refund_units; o.refund_cny+=r.refund_cny;
  }
  return [...m.values()];
}
function kpis(rows){
  let g=0,n=0,a=0,c=0,u=0,ru=0;
  for(const r of rows){g+=r.gmv;n+=r.net;a+=r.ad;c+=r.contrib;u+=r.units;ru+=r.refund_units;}
  return {g,n,a,c,u,ru,margin:n?c/n:0,adshare:g?a/g:0,refund:u?ru/u:0};
}
function svgOpen(w,h){return `<svg class="chart" viewBox="0 0 ${w} ${h}" role="img">`}
function txt(x,y,s,size=10,fill="#6B7B7B",anchor="start",weight="400"){
  return `<text x="${x}" y="${y}" font-size="${size}" fill="${fill}" text-anchor="${anchor}" font-weight="${weight}">${esc(s)}</text>`;
}
function line(x1,y1,x2,y2,color="#D9E2E2",w=1){return `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${color}" stroke-width="${w}"/>`}
function rect(x,y,w,h,fill,title=""){return `<rect x="${x}" y="${y}" width="${Math.max(0,w)}" height="${Math.max(0,h)}" fill="${fill}" rx="2"><title>${esc(title)}</title></rect>`}
function circ(x,y,r,fill,title=""){return `<circle cx="${x}" cy="${y}" r="${r}" fill="${fill}" stroke="#fff" stroke-width=".8"><title>${esc(title)}</title></circle>`}

function drawLine(rows){
  const W=620,H=260,L=46,R=12,T=16,B=44;
  const s=state();
  const months=[...new Set(rows.map(r=>r.month))].sort();
  if(!months.length){document.getElementById("c1").innerHTML=`<div class="empty">当前筛选无数据</div>`;document.getElementById("l1").innerHTML="";return;}
  const platforms = s.platform==="all" ? PLAT : [s.platform];
  const data={}; platforms.forEach(p=>data[p]={}); 
  for(const r of rows){ if(!data[r.platform]) data[r.platform]={}; data[r.platform][r.month]=(data[r.platform][r.month]||0)+r.gmv; }
  const vals=[]; Object.values(data).forEach(o=>Object.values(o).forEach(v=>vals.push(v)));
  const max=Math.max(...vals,1);
  const ymax=Math.ceil(max/50000)*50000;
  const x=i=> L + i*(W-L-R)/Math.max(1,months.length-1);
  const y=v=> H-B - v/ymax*(H-T-B);
  let out=svgOpen(W,H);
  for(let k=0;k<=4;k++){const v=ymax*k/4;out+=line(L,y(v),W-R,y(v));out+=txt(L-6,y(v)+3,(v/10000).toFixed(0)+"万",9,"#8A9A9A","end");}
  months.forEach((m,i)=>{if(i%3===0||i===months.length-1) out+=txt(x(i),H-B+15,m.slice(2),8.5,"#8A9A9A","middle");});
  platforms.forEach(p=>{
    const pts=months.map((m,i)=>[x(i),y(data[p][m]||0)]);
    const path=pts.map((q,i)=>(i?"L":"M")+q[0]+" "+q[1]).join(" ");
    out+=`<path d="${path}" fill="none" stroke="${PCOL[p]}" stroke-width="1.8"/>`;
    pts.forEach((q,i)=>{const v=data[p][months[i]]||0;out+=circ(q[0],q[1],2.3,PCOL[p],`${p} ${months[i]}：${fmtW(v)} 万`)});
  });
  out+=txt(L,H-8,s.platform==="all"?"三平台月度 GMV（万元）":s.platform+" 月度 GMV（万元）",9,"#6B7B7B");
  out+=`</svg>`;
  document.getElementById("c1").innerHTML=out;
  document.getElementById("l1").innerHTML=platforms.map(p=>`<span><i class="dot" style="background:${PCOL[p]}"></i>${p}</span>`).join("");
}

function drawBarsPlatform(rows){
  const W=620,H=260,L=92,R=38,T=28,B=38;
  const d=agg(rows,["platform"]).sort((a,b)=>PLAT.indexOf(a.vals[0])-PLAT.indexOf(b.vals[0]));
  if(!d.length){document.getElementById("c2").innerHTML=`<div class="empty">当前筛选无数据</div>`;return;}
  const xmax=.60, ypos=i=>T+(H-T-B)*(i+.5)/Math.max(1,d.length);
  const x=v=>L+v/xmax*(W-L-R);
  let out=svgOpen(W,H);
  for(const v of [0,.1,.2,.3,.4]){out+=line(x(v),T,x(v),H-B);out+=txt(x(v),H-B+15,(v*100).toFixed(0)+"%",8.5,"#8A9A9A","middle");}
  d.forEach((r,i)=>{
    const p=r.vals[0], margin=r.net?r.contrib/r.net:0, ad=r.gmv?r.ad/r.gmv:0, y=ypos(i);
    out+=line(x(0),y,x(margin),y,"#D9E2E2",2);
    out+=circ(x(margin),y,6,"#2A7F7F",`${p} 贡献率 ${pct(margin)}`);
    out+=circ(x(ad),y,5,"#C9A227",`${p} 广告占比 ${pct(ad)}`);
    const nearRight=margin>.48;
    out+=txt(x(margin)+(nearRight?-9:10),y+3,pct(margin),8.5,"#2A7F7F",nearRight?"end":"start","700");
    out+=txt(x(ad)+9,y+3,pct(ad),8.5,"#8A6D1D","start");
    out+=txt(L-10,y+3,p.replace("TikTokShop-UK","TikTok-UK"),9,"#4A5A5A","end");
  });
  out+=txt((L+W-R)/2,H-6,"净贡献率 / 广告占比",9,"#6B7B7B","middle");
  out+=`</svg>`;document.getElementById("c2").innerHTML=out;
}

function drawBarsBand(rows){
  const W=620,H=260,L=46,R=12,T=18,B=50;
  const d=agg(rows,["price_band"]);
  const arr=BANDS.map(b=>d.find(x=>x.vals[0]===b)||{vals:[b],gmv:0,net:0,ad:0,contrib:0});
  const ymax=.65, xw=(W-L-R)/4, bw=Math.min(34,xw*.24);
  const y=v=>H-B-v/ymax*(H-T-B);
  let out=svgOpen(W,H);
  for(let k=0;k<=4;k++){const v=ymax*k/4;out+=line(L,y(v),W-R,y(v));out+=txt(L-6,y(v)+3,(v*100).toFixed(0)+"%",9,"#8A9A9A","end");}
  arr.forEach((r,i)=>{
    const cx=L+xw*(i+.5), margin=r.net?r.contrib/r.net:0, ad=r.gmv?r.ad/r.gmv:0;
    out+=rect(cx-bw-2,y(margin),bw,H-B-y(margin),"#2A7F7F",`${r.vals[0]} 贡献率 ${pct(margin)}`);
    out+=rect(cx+2,y(ad),bw,H-B-y(ad),"#C9A227",`${r.vals[0]} 广告占比 ${pct(ad)}`);
    out+=txt(cx-bw/2-2,y(margin)-5,pct(margin),8,"#2A7F7F","middle");
    out+=txt(cx+bw/2+2,y(ad)-5,pct(ad),8,"#8A6D1D","middle");
    out+=txt(cx,H-B+16,r.vals[0],8.5,"#4A5A5A","middle");
  });
  out+=`</svg>`;document.getElementById("c3").innerHTML=out;
}

function drawLife(rows){
  const W=620,H=250,L=40,R=12,T=18,B=46;
  const productSet=new Map();
  rows.forEach(r=>{if(!productSet.has(r.product_id_std))productSet.set(r.product_id_std,{stage:r.stage,gmv:0});productSet.get(r.product_id_std).gmv+=r.gmv;});
  const counts=STAGES.map(s=>[...productSet.values()].filter(x=>x.stage===s).length);
  const ymax=Math.max(...counts,1)*1.35;
  const xw=(W-L-R)/4, bw=Math.min(48,xw*.45), y=v=>H-B-v/ymax*(H-T-B);
  let out=svgOpen(W,H);
  for(let k=0;k<=4;k++){const v=ymax*k/4;out+=line(L,y(v),W-R,y(v));out+=txt(L-6,y(v)+3,Math.round(v),9,"#8A9A9A","end");}
  STAGES.forEach((s,i)=>{
    const cx=L+xw*(i+.5), n=counts[i];
    out+=rect(cx-bw/2,y(n),bw,H-B-y(n),s==="成长"?"#2A9D8F":s==="成熟"?"#1F3A5F":s==="衰退"?"#D95F4B":"#C9A227",`${s}：${n} 个`);
    out+=txt(cx,y(n)-6,String(n),9,"#1F3A5F","middle","700");
    out+=txt(cx,H-B+16,s,9,"#4A5A5A","middle");
  });
  out+=`</svg>`;document.getElementById("c4").innerHTML=out;
  document.getElementById("c4note").textContent = `当前筛选覆盖 ${productSet.size} 个商品；导入期 ${counts[3]} 个（基础期内没有新上市商品）。`;
}

function drawScatter(rows){
  const W=620,H=290,L=46,R=14,T=18,B=44;
  const by=new Map();
  rows.forEach(r=>{
    const k=r.platform+"||"+r.product_id_std;
    if(!by.has(k))by.set(k,{platform:r.platform,pid:r.product_id_std,gmv:0,ad:0});
    const o=by.get(k);o.gmv+=r.gmv;o.ad+=r.ad;
  });
  const pts=[...by.values()].map(o=>{
    const st=SKU.find(s=>s.platform===o.platform&&s.pid===o.pid)||{score:50,action:"观察",stage:"未知"};
    return {...o,score:st.score,action:st.action,stage:st.stage,adshare:o.gmv?o.ad/o.gmv:0};
  });
  if(!pts.length){document.getElementById("c5").innerHTML=`<div class="empty">当前筛选无数据</div>`;return;}
  const xmax=.46, ymax=100, x=v=>L+v/xmax*(W-L-R), y=v=>H-B-v/ymax*(H-T-B);
  let out=svgOpen(W,H);
  for(const v of [0,.1,.2,.3,.4]){out+=line(x(v),T,x(v),H-B);out+=txt(x(v),H-B+15,(v*100).toFixed(0)+"%",8.5,"#8A9A9A","middle");}
  for(let k=0;k<=4;k++){const v=ymax*k/4;out+=line(L,y(v),W-R,y(v));out+=txt(L-6,y(v)+3,v,9,"#8A9A9A","end");}
  pts.sort((a,b)=>b.gmv-a.gmv).forEach(o=>{
    const r=Math.max(3,Math.min(13,Math.sqrt(o.gmv)/28));
    out+=circ(x(o.adshare),y(o.score),r,ACTCOL[o.action]||"#8A9A9A",`${o.pid}/${o.platform}｜${o.stage}｜评分 ${o.score}｜广告 ${pct(o.adshare)}｜GMV ${fmtW(o.gmv)}万`);
  });
  out+=txt((L+W-R)/2,H-6,"广告占 GMV 比例",9,"#6B7B7B","middle");
  out+=`<text x="12" y="${(T+H-B)/2}" font-size="9" fill="#6B7B7B" transform="rotate(-90 12 ${(T+H-B)/2})" text-anchor="middle">选品评分</text>`;
  out+=`</svg>`;document.getElementById("c5").innerHTML=out;
}

function drawReason(rows){
  const W=620,H=260,L=74,R=14,T=18,B=38;
  const s=state();
  let rr=REASONS.filter(r=>r.month>=s.from&&r.month<=s.to&&(s.platform==="all"||r.platform===s.platform)&&(s.category==="all"||r.category===s.category));
  const d=REASONS_ORDER.map(k=>{
    const x=rr.filter(r=>r.reason_std===k);
    return {reason:k,units:x.reduce((a,b)=>a+b.units,0),cny:x.reduce((a,b)=>a+b.refund_cny,0)};
  });
  const totU=d.reduce((a,b)=>a+b.units,0), totC=d.reduce((a,b)=>a+b.cny,0);
  if(!totU){document.getElementById("c6").innerHTML=`<div class="empty">当前筛选无退货</div>`;return;}
  const ymax=Math.max(...d.map(x=>x.units/totU),...d.map(x=>x.cny/totC))*1.25;
  const xw=(W-L-R)/5, bw=Math.min(28,xw*.28), y=v=>H-B-v/ymax*(H-T-B);
  let out=svgOpen(W,H);
  for(let k=0;k<=4;k++){const v=ymax*k/4;out+=line(L,y(v),W-R,y(v));out+=txt(L-6,y(v)+3,(v*100).toFixed(0)+"%",9,"#8A9A9A","end");}
  d.forEach((r,i)=>{
    const cx=L+xw*(i+.5), u=r.units/totU, c=r.cny/totC;
    out+=rect(cx-bw-2,y(u),bw,H-B-y(u),"#9FC3BE",`${r.reason} 件数 ${pct(u)}`);
    out+=rect(cx+2,y(c),bw,H-B-y(c),"#1F3A5F",`${r.reason} 金额 ${pct(c)}`);
    out+=txt(cx-bw/2-2,y(u)-5,pct(u),7.5,"#2A7F7F","middle");
    out+=txt(cx+bw/2+2,y(c)-5,pct(c),7.5,"#1F3A5F","middle");
    out+=txt(cx,H-B+14,r.reason,8,"#4A5A5A","middle");
  });
  out+=`</svg>`;document.getElementById("c6").innerHTML=out;
}

function drawTable(rows){
  const by=new Map();
  rows.forEach(r=>{
    const k=r.platform+"||"+r.product_id_std;
    if(!by.has(k))by.set(k,{platform:r.platform,pid:r.product_id_std,category:r.category,stage:r.stage,gmv:0,net:0,ad:0,contrib:0,units:0,refund_units:0});
    const o=by.get(k);o.gmv+=r.gmv;o.net+=r.net;o.ad+=r.ad;o.contrib+=r.contrib;o.units+=r.units;o.refund_units+=r.refund_units;
  });
  const arr=[...by.values()].map(o=>{
    const st=SKU.find(s=>s.platform===o.platform&&s.pid===o.pid)||{score:50,action:"观察"};
    return {...o,score:st.score,action:st.action};
  }).sort((a,b)=>b.score-a.score);
  const tbody=document.getElementById("tbody"), empty=document.getElementById("empty");
  if(!arr.length){tbody.innerHTML="";empty.style.display="block";document.getElementById("tcap").textContent="当前筛选无数据";return;}
  empty.style.display="none";
  tbody.innerHTML=arr.slice(0,30).map(o=>{
    const cls={"加码":"p-add","维持":"p-keep","观察":"p-watch","清仓":"p-clear"}[o.action]||"p-watch";
    return `<tr><td><b>${esc(o.pid)}</b></td><td>${esc(o.platform)}</td><td>${esc(o.category)}</td><td>${esc(o.stage)}</td>
    <td>${fmtW(o.gmv)}</td><td>${pct(o.net?o.contrib/o.net:0)}</td><td>${pct(o.gmv?o.ad/o.gmv:0)}</td>
    <td>${pct(o.units?o.refund_units/o.units:0)}</td><td><b>${o.score}</b></td><td><span class="pill ${cls}">${o.action}</span></td></tr>`;
  }).join("");
  document.getElementById("tcap").textContent=`当前筛选 ${arr.length} 个平台×SKU；按评分降序显示前 30 行。`;
}

function render(){
  const s=state();
  const rows=filterRows();
  const k=kpis(rows);
  document.getElementById("k-gmv").textContent=fmtW(k.g)+" 万";
  document.getElementById("k-net").textContent=fmtW(k.n)+" 万";
  document.getElementById("k-contrib").textContent=fmtW(k.c)+" 万";
  document.getElementById("k-margin").textContent=pct(k.margin);
  document.getElementById("k-ad").textContent=pct(k.adshare);
  document.getElementById("k-refund").textContent=pct(k.refund);
  const scope = s.platform==="all"?"全部平台":s.platform;
  document.getElementById("hint").textContent=`当前切片：${scope} × ${s.category==="all"?"全部品类":s.category} × ${s.life==="all"?"全部阶段":s.life} × ${s.from}—${s.to}；共 ${rows.length} 条商品×平台×月记录。v2 的延展期只有 TikTok，退款率会被低估。`;
  drawLine(rows); drawBarsPlatform(rows); drawBarsBand(rows); drawLife(rows); drawScatter(rows); drawReason(rows); drawTable(rows);
}
render();
</script>
</body>
</html>
'''

html = HTML.replace("__DATA__", DATA_JSON)
(OUT / "选品看板.html").write_text(html, encoding="utf-8")
print("dashboard saved", OUT / "选品看板.html", len(html))
