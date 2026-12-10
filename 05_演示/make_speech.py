# -*- coding: utf-8 -*-
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = Path(__file__).resolve().parents[1]
OUT = BASE / "05_演示"
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
TEAL = RGBColor(0x2A, 0x7F, 0x7F)
GRAY = RGBColor(0x66, 0x6F, 0x6F)
BODY = "Noto Serif CJK SC"
HEAD = "Noto Sans CJK SC"


def font(run, name, size, bold=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color: run.font.color.rgb = color


def p(doc, text, size=12, bold=False, color=None, first=0.74, after=6, line=1.55, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.first_line_indent = Cm(first) if first else Cm(0)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.alignment = align
    r = par.add_run(text)
    font(r, BODY, size, bold, color)
    return par


def h(doc, text):
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(10)
    par.paragraph_format.space_after = Pt(3)
    par.paragraph_format.keep_with_next = True
    r = par.add_run(text)
    font(r, HEAD, 12.2, True, TEAL)


def add_page_field(par):
    run = par.add_run()
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = " PAGE "
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t"); t.text = "1"
    f3 = OxmlElement("w:fldChar"); f3.set(qn("w:fldCharType"), "end")
    run._r.append(f1); run._r.append(it); run._r.append(f2); run._r.append(t); run._r.append(f3)
    font(run, BODY, 9, False, GRAY)


doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.5); sec.bottom_margin = Cm(2.3)
sec.left_margin = Cm(2.7); sec.right_margin = Cm(2.5)

par = doc.add_paragraph(); par.paragraph_format.space_before = Pt(10); par.paragraph_format.space_after = Pt(2)
r = par.add_run("题目 G｜跨境电商选品与商品生命周期分析助手")
font(r, HEAD, 10, False, GRAY)

par = doc.add_paragraph(); par.paragraph_format.space_after = Pt(2)
r = par.add_run("汇报演讲稿")
font(r, HEAD, 22, True, NAVY)

par = doc.add_paragraph(); par.paragraph_format.space_after = Pt(12)
r = par.add_run("202471023　孙思怡｜24 级电商（商务智能方向）班｜约 6 分钟")
font(r, HEAD, 10, False, TEAL)

h(doc, "【0:00—0:30】开场：只讲三件事")
p(doc, "各位老师好，我是 24 级电商商务智能方向的孙思怡，学号 202471023，汇报题目 G：跨境电商选品与商品生命周期分析助手。今天不逐张念图，只讲三件事：口径怎么定、发现了什么、动作怎么落地。")

h(doc, "【0:30—1:40】数据与三条红线")
p(doc, "数据是 2025 年 6 月到 2026 年 11 月、三个平台、18 个月的基础期，共 5,772 条销售、402 条退货、60 个标准 SKU；2026 年 12 月之后还有一段只属于 TikTok 的延展期，我把它单独放在 v2，不混进主口径。")
p(doc, "开工前先守三条红线：第一，不能拿最新汇率把 18 个月一次性折掉；第二，退款不能记在退款发生月；第三，P005B 和 P005 要先判断是不是同一商品，再决定合不合并。这三条分别对应汇率时点、退款归属和同款异码，后面所有数字都受它们影响。")

h(doc, "【1:40—2:40】八张卡与手工基准")
p(doc, "我把有争议的选择写成八张口径卡：汇率用订单日逐笔折算，月末法只做对照；退款回原订单月；P005B 并入 P005，标准 SKU 从 61 降到 60；同一 sale_id 退货超过销量的按销量截断；20 个没有库存快照的 SKU 不插值、评分给中性 50；成本按发货件计、退货不冲减；生命周期锁定 18 个月；评分权重是贡献率 30、净 GMV 20、成长 20、退款 15、广告 10、库存 5。")
p(doc, "为了证明不是“拍数”，我手算了 P003 在 Amazon 2025 年 9 月的 9 笔订单：149 件、GMV 41,359.75 元、广告占比 10.52%；退款月口径 0 件，订单月口径 3 件、2.013%。7 行对账，手算、工具、报告差异全部为 0。")

h(doc, "【2:40—4:20】三条业务结果")
p(doc, "第一，平台差距不在品类，在广告。三平台 GMV 份额 33.37%、33.09%、33.54%，几乎一样；贡献率 51.68%、53.21%、50.08%，最大差 3.13 个百分点。把广告占比统一到 6.19%，差距缩到 0.03 个百分点；品类结构反事实只能解释 0.02 个百分点。TikTok 广告占比 7.68%，比 Shopee 高 2.99 个百分点，所以建议 TikTok 广告上限设 6.2%。")
p(doc, "第二，50 到 100 元价格带是广告效率黑洞。它用 7.31% 的 GMV 消耗 16.77% 的广告，贡献率只有 40.84%；200 元以上组广告 4.13%、贡献率 55.49%；50 元以下组广告 30.18%、贡献率 19.09%。建议 50—100 元组广告上限 8%，50 元以下停投或改捆绑；静态测算可释放 8.24 万元，贡献率约加 0.64 个百分点。")
p(doc, "第三，停售不等于清仓。5 个停售 SKU 基础期还有 108.08 万元 GMV、51.89 万元贡献，贡献率 48%；P011、P022、P033 分别还有 47、76、69 天库存。建议停止补货但保留 listing，卖到库存小于等于 15 天再下架，不要一次性折价清空。")

h(doc, "【4:20—5:20】成长、评分与变更响应")
p(doc, "生命周期是成长 15、成熟 31、衰退 14。15 个成长里只有 12 个是真增长，P022、P035、P045 只是低基数恢复。最终加码 14 个平台×SKU，其中 11 个是成熟现金牛、3 个是成长：P019/Shopee、P057/Amazon、P057/TikTok。加码组 GMV 162.22 万元、贡献 93.44 万元。P034/Shopee 评分 91.7，但库存只有 8.7 天，规则把它从加码降为观察，先补货再加油。")
p(doc, "变更响应要特别小心。延展期 953 行全部是 TikTok，全期 naive 份额从 33.54% 跳到 47.13%，但这不是抢了另外两个平台的份额，是只补了一个平台；如果直接把延展期并入重算，43/60 个商品阶段会翻转，成长变 38 个，这是伪翻转。全期退款率 3.03% 也是下限，因为延展期没有退货。2027 年 1 月英镑升值 11%，汇率贡献 5.37%，经营考核要用固定汇率。")

h(doc, "【5:20—6:00】局限与收尾")
p(doc, "局限我也写清楚：20 个 SKU 没有库存快照，占基础期 GMV 32.23%；贡献不是净利润，没含仓储、尾程和退货处理；平台广告强度与投放策略相关，报告给的是预算上限和优先级，不是因果 uplift。下一步补齐另外两个平台 12 月到 2 月的数据和退货，再做 4 周小流量 A/B。")
p(doc, "一句话总结：先把口径钉死，再把预算从“高投放、低贡献”的价格带和平台，挪到“低投放、高贡献”的 SKU；停售尾货用时间换价格，不用折价换清空。我的汇报到这里，谢谢各位老师。")

# 页脚页码
footer = sec.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = footer.add_run("第 "); font(r, BODY, 9, False, GRAY)
add_page_field(footer)
r = footer.add_run(" 页"); font(r, BODY, 9, False, GRAY)

out = OUT / "202471023-孙思怡-题目G-演讲稿.docx"
doc.save(str(out))
print("saved", out)
