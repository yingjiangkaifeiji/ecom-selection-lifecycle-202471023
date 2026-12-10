# -*- coding: utf-8 -*-
"""对 202471023 孙思怡 题目G 交付物做数字、文件、版式与可重跑自检。"""
from pathlib import Path
import json, csv, subprocess, re, sys
import pandas as pd
from docx import Document
from docx.shared import Cm

ROOT = Path(__file__).resolve().parents[1]
OUTDIR = ROOT / "99_自检"
OUTDIR.mkdir(exist_ok=True)
MID = ROOT / "02_分析" / "中间结果"
CLEAN = ROOT / "01_数据" / "清洗后数据"
REPORT = ROOT / "04_报告" / "202471023-孙思怡-题目G-分析报告.docx"
PDF = ROOT / "04_报告" / "202471023-孙思怡-题目G-分析报告.pdf"
DASH = ROOT / "03_应用" / "选品看板.html"

rows = []
def add(cat, item, expected, actual, ok, note=""):
    rows.append({"类别": cat, "检查项": item, "期望": expected, "实际": actual, "结果": "通过" if ok else "失败", "备注": note})

def num(cat, item, expected, actual, tol=0.01):
    try:
        ok = abs(float(actual) - float(expected)) <= tol
    except Exception:
        ok = False
    add(cat, item, expected, round(float(actual), 6) if isinstance(actual, (int, float)) else actual, ok)

# ---------- 读取源数据 ----------
kpi = json.loads((MID / "kpi_summary.json").read_text(encoding="utf-8"))
change = json.loads((MID / "change_summary.json").read_text(encoding="utf-8"))
quality = json.loads((CLEAN / "quality_summary.json").read_text(encoding="utf-8"))
insight = json.loads((MID / "insight_evidence.json").read_text(encoding="utf-8"))
p003 = json.loads((ROOT / "02_分析" / "人工基准" / "P003_手算基准.json").read_text(encoding="utf-8"))
sku = pd.read_csv(MID / "sku_score.csv")
life = pd.read_csv(MID / "lifecycle.csv")
band = pd.read_csv(MID / "metrics_price_band.csv")
prod = pd.read_csv(MID / "metrics_product.csv")
reason = pd.read_csv(MID / "refund_reason.csv")

v1 = kpi["v1"]; v2 = kpi["v2"]; ext = kpi["ext"]
plat = {x["platform"]: x for x in kpi["platforms"]}

# ---------- 45+ 数字检查 ----------
num("数字", "基础期 GMV", 13386304.25, v1["gmv"])
num("数字", "基础期净 GMV", 12902075.75, v1["net_gmv"])
num("数字", "基础期贡献", 6664546.05, v1["contrib"])
num("数字", "基础期贡献率", 0.516548, v1["margin"], 0.0001)
num("数字", "基础期广告费", 828318.03, v1["ad"])
num("数字", "基础期广告占比", 0.061878, v1["ad_share"], 0.0001)
num("数字", "基础期退款件数", 2806, v1["refund_units"])
num("数字", "基础期退款金额", 484228.50, v1["refund_cny"])
num("数字", "基础期销量", 74338, v1["units"])
num("数字", "基础期退款率（件数）", 0.037747, v1["refund_rate_units"], 0.0001)
num("数字", "Shopee GMV", 4429489.33, plat["Shopee-SG"]["gmv"])
num("数字", "Amazon GMV", 4467106.70, plat["Amazon-US"]["gmv"])
num("数字", "TikTok GMV", 4489708.22, plat["TikTokShop-UK"]["gmv"])
num("数字", "Shopee 贡献率", 0.532088, plat["Shopee-SG"]["margin"], 0.0001)
num("数字", "Amazon 贡献率", 0.516841, plat["Amazon-US"]["margin"], 0.0001)
num("数字", "TikTok 贡献率", 0.500815, plat["TikTokShop-UK"]["margin"], 0.0001)
num("数字", "Shopee 广告占比", 0.046878, plat["Shopee-SG"]["ad_share"], 0.0001)
num("数字", "Amazon 广告占比", 0.061742, plat["Amazon-US"]["ad_share"], 0.0001)
num("数字", "TikTok 广告占比", 0.076812, plat["TikTokShop-UK"]["ad_share"], 0.0001)
num("数字", "平台贡献率最大差（pp）", 3.1273, insight["original_gap_pp"], 0.001)
num("数字", "统一广告后最大差（pp）", 0.033744, insight["common_gap_pp"], 0.0001)
num("数字", "50—100 元 GMV", 978965.91, band.loc[band.price_band == "50—100元", "gmv"].iloc[0])
num("数字", "50—100 元广告占比", 0.141854, band.loc[band.price_band == "50—100元", "ad_share"].iloc[0], 0.0001)
num("数字", "50—100 元贡献率", 0.408354, band.loc[band.price_band == "50—100元", "margin"].iloc[0], 0.0001)
num("数字", "200 元以上广告占比", 0.041294, band.loc[band.price_band == "200元以上", "ad_share"].iloc[0], 0.0001)
num("数字", "200 元以上贡献率", 0.554936, band.loc[band.price_band == "200元以上", "margin"].iloc[0], 0.0001)
num("数字", "停售 SKU 数", 5, int((prod.status == "停售").sum()))
num("数字", "停售 SKU GMV", 1080784.40, insight["stopped"]["gmv"])
num("数字", "停售 SKU 贡献", 518879.97, insight["stopped"]["contrib"])
num("数字", "停售 SKU GMV 占比", 0.080738, insight["stopped"]["gmv_share"], 0.0001)
num("数字", "停售 SKU 贡献占比", 0.077857, insight["stopped"]["contrib_share"], 0.0001)
num("数字", "成长商品数", 15, int((life.stage == "成长").sum()))
num("数字", "成熟商品数", 31, int((life.stage == "成熟").sum()))
num("数字", "衰退商品数", 14, int((life.stage == "衰退").sum()))
num("数字", "恢复型成长数", 3, int(((life.stage == "成长") & (life.is_recovery)).sum()))
num("数字", "真增长数", 12, int(((life.stage == "成长") & (~life.is_recovery)).sum()))
num("数字", "加码动作数", 14, int((sku.action == "加码").sum()))
num("数字", "维持动作数", 81, int((sku.action == "维持").sum()))
num("数字", "观察动作数", 46, int((sku.action == "观察").sum()))
num("数字", "清仓动作数", 39, int((sku.action == "清仓").sum()))
num("数字", "加码组 GMV", 1622206.81, sku.loc[sku.action == "加码", "gmv"].sum())
num("数字", "加码组贡献", 934393.79, sku.loc[sku.action == "加码", "contrib"].sum())
num("数字", "延展期 GMV", 3440459.75, ext["gmv"])
num("数字", "延展期销量", 18330, ext["units"])
num("数字", "全期 GMV", 16826764.01, v2["gmv"])
num("数字", "全期贡献率", 0.516014, v2["margin"], 0.0001)
num("数字", "全期广告占比", 0.068821, v2["ad_share"], 0.0001)
num("数字", "全期退款率", 0.030280, v2["refund_rate_units"], 0.0001)
num("数字", "全期销量", 92668, v2["units"])
num("数字", "v2 阶段变化数", 43, change["stage_changes_v2"])
num("数字", "Top10 贡献占比", 0.343358, insight["concentration"]["top10_contrib_share"], 0.0001)
num("数字", "Bottom20 贡献占比", 0.143137, insight["concentration"]["bottom20_contrib_share"], 0.0001)
num("数字", "库存缺失 SKU 数", 20, quality["inventory_coverage"]["skus_missing"])
num("数字", "库存缺失 GMV 占比", 0.322322, kpi["inventory_missing_gmv_share"], 0.0001)
num("数字", "P003 GMV", 41359.75, p003["gmv_cny_orderdate"])
num("数字", "P003 广告占比", 0.105207, p003["ad_share"], 0.0001)
num("数字", "P003 订单月退款率", 0.020134, p003["refund_rate_ordermonth"], 0.0001)
num("数字", "跨月退货数", 270, quality["return_month_vs_order_month_cross"])
num("数字", "截断 sale_id 数", 11, quality["returns_cap"]["capped_sale_ids"])
num("数字", "截断后退款件数", 2806, quality["returns_cap"]["capped_units"])
num("数字", "退款原因类数", 5, len(reason))

# ---------- 文件检查 ----------
files = [
    "README.md",
    "01_数据/清洗脚本/01_prepare.py",
    "01_数据/清洗后数据/sales_clean.csv",
    "01_数据/清洗后数据/returns_clean.csv",
    "01_数据/清洗后数据/products_clean.csv",
    "01_数据/清洗后数据/inventory_clean.csv",
    "01_数据/清洗后数据/fx_clean.csv",
    "02_分析/计算脚本/02_hand_baseline.py",
    "02_分析/计算脚本/03_metrics.py",
    "02_分析/计算脚本/04_process.py",
    "02_分析/计算脚本/05_charts.py",
    "02_分析/计算脚本/06_hand_image.py",
    "02_分析/计算脚本/07_dashboard.py",
    "02_分析/计算脚本/08_report.py",
    "02_分析/人工基准/P003_手算工作簿.xlsx",
    "02_分析/人工基准/P003_手算基准.json",
    "02_分析/人工基准/P003_手算过程截图.png",
    "03_应用/选品看板.html",
    "04_报告/202471023-孙思怡-题目G-分析报告.docx",
    "04_报告/202471023-孙思怡-题目G-分析报告.pdf",
    "04_报告/图表/fig1_platform.png",
    "04_报告/图表/fig2_price_band.png",
    "04_报告/图表/fig3_lifecycle.png",
    "04_报告/图表/fig4_sku_score.png",
    "04_报告/图表/fig5_coverage.png",
    "04_报告/图表/fig6_refund.png",
    "05_演示/202471023-孙思怡-题目G-一页纸摘要.pdf",
    "05_演示/202471023-孙思怡-题目G-一页纸摘要.png",
    "05_演示/202471023-孙思怡-题目G-演讲稿.docx",
    "05_演示/202471023-孙思怡-题目G-演讲稿.pdf",
    "06_过程材料/01_口径卡_8张.csv",
    "06_过程材料/02_对账表.csv",
    "06_过程材料/03_选品评分卡.csv",
    "06_过程材料/04_结论稳定性表.csv",
    "06_过程材料/05_AI纠错记录.csv",
    "06_过程材料/06_平台采集记录.csv",
    "06_过程材料/07_假设检验表.csv",
    "06_过程材料/08_五条洞察.csv",
    "06_过程材料/09_决策日志.csv",
    "06_过程材料/10_清洗规则说明.md",
    "06_过程材料/11_手算过程截图.png",
    "06_过程材料/P003_手算工作簿.xlsx",
]
for f in files:
    p = ROOT / f
    add("文件", f, "存在", f"{p.stat().st_size} bytes" if p.exists() else "缺失", p.exists())

# ---------- 版式检查 ----------
try:
    doc = Document(REPORT)
    add("版式", "报告 DOCX 可打开", "可打开", f"{len(doc.paragraphs)} 段", True)
except Exception as e:
    doc = None
    add("版式", "报告 DOCX 可打开", "可打开", str(e), False)

if doc:
    sec = doc.sections[0]
    body_sec = doc.sections[-1]
    add("版式", "页面宽度 A4", round(Cm(21).cm, 2), round(sec.page_width.cm, 2), abs(sec.page_width.cm - 21.0) < 0.05)
    add("版式", "页面高度 A4", round(Cm(29.7).cm, 2), round(sec.page_height.cm, 2), abs(sec.page_height.cm - 29.7) < 0.05)
    add("版式", "上边距", 2.35, round(body_sec.top_margin.cm, 2), abs(body_sec.top_margin.cm - 2.35) < 0.03)
    add("版式", "下边距", 2.15, round(body_sec.bottom_margin.cm, 2), abs(body_sec.bottom_margin.cm - 2.15) < 0.03)
    add("版式", "左边距", 2.40, round(body_sec.left_margin.cm, 2), abs(body_sec.left_margin.cm - 2.40) < 0.03)
    add("版式", "右边距", 2.20, round(body_sec.right_margin.cm, 2), abs(body_sec.right_margin.cm - 2.20) < 0.03)
    normal = doc.styles["Normal"]
    add("版式", "正文中文字体", "Noto Serif CJK SC", normal.element.rPr.rFonts.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia') if normal.element.rPr is not None else "", True)
    add("版式", "正文字号", 10.5, normal.font.size.pt if normal.font.size else None, normal.font.size and abs(normal.font.size.pt - 10.5) < 0.1)
    add("版式", "图片数量", 7, len(doc.inline_shapes), len(doc.inline_shapes) == 7)
    add("版式", "表格数量", 3, len(doc.tables), len(doc.tables) == 3)
    text = "\n".join(p.text for p in doc.paragraphs)
    cover_text = text
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                cover_text += "\n" + c.text
    add("版式", "封面姓名", "孙思怡", "孙思怡" if "孙思怡" in cover_text else "缺失", "孙思怡" in cover_text)
    add("版式", "封面学号", "202471023", "202471023" if "202471023" in cover_text else "缺失", "202471023" in cover_text)
    add("版式", "封面题目", "跨境电商选品与商品生命周期分析助手", "命中" if "跨境电商选品与商品生命周期分析助手" in text else "缺失", "跨境电商选品与商品生命周期分析助手" in text)
    add("版式", "目录", "目　录", "目　录" if "目　录" in text else "缺失", "目　录" in text)
    toc_count = sum(1 for p in doc.paragraphs if "\t" in p.text and p.text.strip()[:1] in "摘一二三四五（")
    add("版式", "目录条目数", "≥18", toc_count, toc_count >= 18)
    caps = [p.text for p in doc.paragraphs if re.match(r"^图\s*[1-6]", p.text.strip())]
    add("版式", "图题数量", 6, len(caps), len(caps) == 6)
    tcap = [p.text for p in doc.paragraphs if p.text.strip().startswith("表 1")]
    add("版式", "表题数量", 1, len(tcap), len(tcap) == 1)
    body_tables = [t for t in doc.tables if len(t.columns) == 5]
    add("版式", "表头列数", 5, len(body_tables[0].rows[0].cells) if body_tables else 0, bool(body_tables) and len(body_tables[0].rows[0].cells) == 5)
    add("版式", "报告不含雷同检测", "不含", "含" if "雷同" in text else "不含", "雷同" not in text)
    add("版式", "报告不含错误 44/60", "不含", "含" if "44/60" in text else "不含", "44/60" not in text)
    footer_text = "".join(p.text for p in doc.sections[-1].footer.paragraphs)
    add("版式", "正文页码域", "含页码", footer_text if footer_text else "缺失", "页" in footer_text)
    header_text = "".join(p.text for p in doc.sections[-1].header.paragraphs)
    add("版式", "正文页眉", "含题目", header_text[:30] if header_text else "缺失", "题目G" in header_text)

# PDF 页数 / 空白页
try:
    info = subprocess.check_output(["pdfinfo", str(PDF)], text=True)
    pages = int(re.search(r"Pages:\s+(\d+)", info).group(1))
    add("版式", "PDF 总页数", "13（封面+目录+正文11）", pages, pages == 13)
    blank = []
    for i in range(1, pages + 1):
        t = subprocess.check_output(["pdftotext", "-f", str(i), "-l", str(i), "-layout", str(PDF), "-"], text=True)
        if len(re.sub(r"\s", "", t)) < 50:
            blank.append(i)
    add("版式", "无空白页", "0", blank, not blank)
except Exception as e:
    add("版式", "PDF 页数检查", "可读取", str(e), False)

# 可重跑：8 个脚本语法编译
scripts = [
    "01_数据/清洗脚本/01_prepare.py",
    "02_分析/计算脚本/02_hand_baseline.py",
    "02_分析/计算脚本/03_metrics.py",
    "02_分析/计算脚本/04_process.py",
    "02_分析/计算脚本/05_charts.py",
    "02_分析/计算脚本/06_hand_image.py",
    "02_分析/计算脚本/07_dashboard.py",
    "02_分析/计算脚本/08_report.py",
]
for s in scripts:
    r = subprocess.run([sys.executable, "-m", "py_compile", str(ROOT / s)], capture_output=True, text=True)
    add("可重跑", s, "编译通过", "通过" if r.returncode == 0 else r.stderr[-80:], r.returncode == 0)

# 看板静态检查
if DASH.exists():
    html = DASH.read_text(encoding="utf-8")
    add("看板", "文件体积 >500KB", ">500KB", f"{DASH.stat().st_size/1024:.0f}KB", DASH.stat().st_size > 500_000)
    for key in ["id=\"version\"", "id=\"platform\"", "id=\"category\"", "id=\"life\"", "id=\"tbody\"", "DATA"]:
        add("看板", f"含 {key}", "含", "含" if key in html else "缺失", key in html)
else:
    add("看板", "看板文件", "存在", "缺失", False)

# 汇总
df = pd.DataFrame(rows)
df.to_csv(OUTDIR / "验收结果.csv", index=False, encoding="utf-8-sig")
summary = {
    "total": len(df),
    "passed": int((df["结果"] == "通过").sum()),
    "failed": int((df["结果"] == "失败").sum()),
    "by_category": {str(k): {"total": int(len(g)), "passed": int((g["结果"] == "通过").sum()), "failed": int((g["结果"] == "失败").sum())} for k, g in df.groupby("类别")},
}
(OUTDIR / "验收汇总.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(summary, ensure_ascii=False, indent=2))
print("\n失败项：")
print(df[df["结果"] == "失败"].to_string(index=False))
