#!/usr/bin/env python3
# PPT深挖第三轮生成器
# 新技巧（小红书AIGC PPT深挖）：大纲与风格提示词分离（见每篇备注页与README）；
# 配色三套轮换：商务蓝#1E3A5F+白+#F5F5F5 / 高级灰#333333+白+#E8E8E8 / 品牌色+白+浅灰；
# 字号：标题32-36、正文18-20、注释14、行距1.5；每页1个观点、bullet≤3行；
# 数据一律占位标注、待人工填真实数，防AI编数；页面只留关键词，完整讲稿进备注。
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

OUT = os.path.dirname(os.path.abspath(__file__))
W, H = 13.333, 7.5
SANS = "Noto Sans CJK SC"
SERIF = "Noto Serif CJK SC"

def C(h): return RGBColor.from_string(h)

# 配色三套
BLUE = dict(bg="FFFFFF", ink="1E3A5F", accent="1E3A5F", muted="5A6B7F", panel="F5F5F5", dark=False, scheme="商务蓝 #1E3A5F+白+#F5F5F5")
GREY = dict(bg="FFFFFF", ink="333333", accent="333333", muted="7A7A7A", panel="E8E8E8", dark=False, scheme="高级灰 #333333+白+#E8E8E8")
BRAND = dict(bg="FFFFFF", ink="22201C", accent="D95D1E", muted="7A7264", panel="F2EFE9", dark=False, scheme="品牌色 #D95D1E+白+浅灰")
BRAND2= dict(bg="FFFFFF", ink="2B2320", accent="9C3B2E", muted="7D6F68", panel="F3EEEA", dark=False, scheme="品牌色 #9C3B2E+白+浅灰")

DECKS = [
dict(file="01-期末复习计划.pptx", label="期末复习计划", **BLUE, kicker="复习计划",
outline="背景1→问题2→数据3→计划2→总结1；先排时间，再排科目，最后留模拟与复盘。",
style="商务蓝、白底、细线分隔、左对齐大留白；禁用圆角卡片/渐变/胶囊标签。",
cover_title="先排时间，\n再排科目", cover_sub="期末复习计划 · 只留关键词",
agenda_title="三件事决定复习成败",
agenda=[("01","时间先锁死","日历先于题海"),("02","弱科先攻坚","分数洼地优先"),("03","模拟留最后","整卷限时复盘")],
problem_title="问题不在题量，在顺序",
problem_body=["弱科拖到最后，越拖越慌","只刷会的题，假装在进步","没留模拟，考场节奏全乱"],
problem_side="顺序\n> 题量",
statement="复习不是熬时间，\n是排顺序。",
data_title="计划先占位，数字自己填",
data=[("【14】","天总周期（占位）"),("【3】","科重点攻坚（占位）"),("【2】","次整卷模拟（占位）"),("【1】","天留给复盘（占位）")],
data_note="注释：【】为占位，填真实天数与科目数后再用，不编数。",
cmp_title="两种复习，只选一种",
cmp_left=("避开","题海乱刷\n会的反复刷\n弱科一直拖"),
cmp_right=("选它","弱科先行\n限时整卷\n错题复盘"),
process_title="三步走完，不贪多",
process=[("排表","时间锁进日历"),("攻坚","弱科专题突破"),("模拟","整卷限时复盘")],
quote="把顺序排对，\n焦虑先少一半。",
close_title="今晚先排表",
close_body="下一步：填【】占位，锁日历。"),
dict(file="02-AI工具对比.pptx", label="AI工具对比", **GREY, kicker="工具对比",
outline="背景1→问题2→数据3→对比1→选型2；先定交付格式，再选工具。",
style="高级灰、白底、超大数字数据页、细线两栏对比；禁用默认蓝紫与图标阵列。",
cover_title="先定交付，\n再选工具", cover_sub="AI工具对比 · 可编辑优先",
agenda_title="选工具只看三件事",
agenda=[("01","交付格式","PPTX还是图片"),("02","可编辑性","改一页要多久"),("03","总成本","订阅加返工")],
problem_title="丑不是工具的错，是没定标准",
problem_body=["一句话生成整套，风格漂移","图片版惊艳，改字全重做","工具装一堆，没一个跑通"],
problem_side="标准\n> 工具",
statement="没有任务单，\n就没有好PPT。",
data_title="成本占位，实测后填",
data=[("【30】","分钟做一套（占位）"),("【3】","个工具入围（占位）"),("【1】","种交付格式（占位）"),("【0】","次整套重做（目标）")],
data_note="注释：【】为占位，用自己实测分钟数替换，不引用营销数字。",
cmp_title="图片版与可编辑版，只选一",
cmp_left=("避开","图片直出\n改字重生成\n数据易编造"),
cmp_right=("选它","可编辑PPTX\n逐页精修\n数字可核对"),
process_title="选型三步，不乱装",
process=[("定格式","先写任务单"),("试一页","样张确认风格"),("再批量","逐页检查溢出")],
quote="工具会过时，\n判断标准不会。",
close_title="先试一页样张",
close_body="下一步：同题试三工具，填【】实测。"),
dict(file="03-创业项目介绍.pptx", label="创业项目介绍", **BRAND, kicker="项目介绍",
outline="背景1→问题2→数据3→方案2→总结1；先讲谁付费，再讲怎么做。",
style="品牌橙点缀、白底、非对称封面、Bento数据页；禁用渐变发光与毛玻璃。",
cover_title="先讲谁付费，\n再讲怎么做", cover_sub="创业项目介绍 · 结论先行",
agenda_title="投资人只问三件事",
agenda=[("01","谁在付费","付费人群是谁"),("02","为什么是你","交付优势在哪"),("03","钱怎么回来","回本路径多长")],
problem_title="痛点要具体到一个人",
problem_body=["人群太泛，等于没人群","功能堆满，没人买单","只讲愿景，不讲订单"],
problem_side="付费\n> 愿景",
statement="没人付费的项目，\n只是爱好。",
data_title="关键数字占位，核实后填",
data=[("【100】","位首批用户（占位）"),("【3】","个付费场景（占位）"),("【2】","条获客渠道（占位）"),("【1】","个最小版本（占位）")],
data_note="注释：【】为占位，填真实调研与订单数，路演不编数。",
cmp_title="两种打法，只选一种",
cmp_left=("避开","先做大而全\n烧钱买流量\n等用户自己来"),
cmp_right=("选它","最小版本先卖\n真实订单验证\n再放大投入"),
process_title="推进三步，先验证",
process=[("访谈","找付费人群聊"),("预售","先收意向订单"),("交付","小步迭代放大")],
quote="订单是最好的\n路演稿。",
close_title="先拿到第一单",
close_body="下一步：访谈【10】人，填真实【】。"),
dict(file="04-读书分享2.pptx", label="读书分享", **BRAND2, kicker="读书分享",
outline="背景1→观点2→证据3→应用2→总结1；一本书只带走一个观点。",
style="品牌赭红、衬线金句页、居中大字与左文右图轮换；克制留白。",
cover_title="一本书，\n只带走一个观点", cover_sub="读书分享 · 关键词版",
agenda_title="分享只讲三件事",
agenda=[("01","核心观点","作者到底说什么"),("02","证据在哪","哪几页最有力"),("03","怎么用上","落到自己生活")],
problem_title="读完没记住，等于没读",
problem_body=["摘抄一堆，观点没有","情节复述，听众走神","感动一晚，第二天忘光"],
problem_side="观点\n> 摘抄",
statement="读书的产出，\n是判断力。",
data_title="阅读记录占位，自己填",
data=[("【7】","天读完一本（占位）"),("【3】","处关键标注（占位）"),("【1】","个核心观点（占位）"),("【1】","次行动改变（占位）")],
data_note="注释：【】为占位，填自己的阅读天数与标注数。",
cmp_title="两种分享，只选一种",
cmp_left=("避开","复述情节\n堆名人名言\n感动式结尾"),
cmp_right=("选它","一个观点讲透\n证据页码齐全\n落到行动改变"),
process_title="分享三步，不贪全",
process=[("提炼","一句话观点"),("举证","三处原文页码"),("应用","一个行动改变")],
quote="合上书还能说清的，\n才是读懂的。",
close_title="今晚写一句话观点",
close_body="下一步：填【】，标三处页码。"),
dict(file="05-社团活动策划.pptx", label="社团活动策划", **BLUE, kicker="活动策划",
outline="背景1→问题2→数据3→流程2→总结1；先定人数与预算，再定形式。",
style="商务蓝、白底、流程横线串联、数据大字；禁用胶囊标签与图标阵列。",
cover_title="先定人数预算，\n再定活动形式", cover_sub="社团活动策划 · 可执行版",
agenda_title="策划先锁三件事",
agenda=[("01","人数场地","容量决定形式"),("02","预算上限","花钱先有顶"),("03","分工到人","每件事有主人")],
problem_title="活动翻车，多半死在细节",
problem_body=["报名超员，现场挤爆","预算没顶，事后补窟窿","分工含糊，没人兜底"],
problem_side="细节\n> 创意",
statement="创意决定上限，\n执行决定下限。",
data_title="规模数字占位，确认后填",
data=[("【50】","人报名上限（占位）"),("【3】","个活动环节（占位）"),("【2】","名现场负责人（占位）"),("【1】","份应急预案（占位）")],
data_note="注释：【】为占位，填场地容量与真实预算后再发布。",
cmp_title="两种策划，只选一种",
cmp_left=("避开","形式先行\n人数随缘\n预算事后算"),
cmp_right=("选它","容量先锁\n预算封顶\n分工到人"),
process_title="落地三步，有兜底",
process=[("招募","限额报名确认"),("执行","流程表到分钟"),("复盘","人数预算对照")],
quote="没人兜底的环节，\n等于没安排。",
close_title="先锁人数与预算",
close_body="下一步：填【】占位，分工到人。"),
]

def slide(prs): return prs.slides.add_slide(prs.slide_layouts[6])
def slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])

def bg_fill(s, color):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(W), Inches(H))
    sh.fill.solid(); sh.fill.fore_color.rgb = C(color); sh.line.fill.background()
    sh.shadow.inherit = False
    return sh

def _no_shadow(sh):
    from pptx.oxml.ns import qn
    from lxml import etree
    spPr = sh._element.spPr
    for tag in ("a:effectLst", "a:effectDag"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    spPr.append(etree.SubElement(spPr, qn("a:effectLst")))
    sh.shadow.inherit = False

def rect(s, x, y, w, h, color):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = C(color); sh.line.fill.background()
    _no_shadow(sh)
    return sh

def hairline(s, x, y, w, color):
    return rect(s, x, y, w, 0.014, color)

def text(s, x, y, w, h, runs, size=19, color="000000", bold=False, font=SANS,
         align=PP_ALIGN.LEFT, leading=1.5, anchor=MSO_ANCHOR.TOP):
    """runs: str or list of paragraphs; each paragraph str or list of (txt,size,color,bold,font)"""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if isinstance(runs, str): runs = runs.split("\n")
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading
        if isinstance(para, str): para = [(para, size, color, bold, font)]
        for t, sz, col, bd, ft in para:
            r = p.add_run(); r.text = t
            r.font.size = Pt(sz); r.font.bold = bd; r.font.name = ft
            r.font.color.rgb = C(col)
    return tb

def footer(s, d, n):
    hairline(s, 0.7, 7.02, 11.93, d["muted"])
    text(s, 0.7, 7.12, 8.5, 0.3, d["label"] + " · " + d["scheme"], size=14, color=d["muted"])
    text(s, 12.0, 7.12, 0.63, 0.3, f"{n:02d}", size=14, color=d["muted"], align=PP_ALIGN.RIGHT)

def kicker(s, d, txt, x=0.7, y=0.62):
    rect(s, x, y + 0.02, 0.34, 0.045, d["accent"])
    text(s, x + 0.48, y - 0.09, 6, 0.35, txt, size=14, color=d["accent"], bold=True)

def title_block(s, d, title, n, kick=None):
    kicker(s, d, kick or d["kicker"])
    text(s, 0.7, 1.02, 11.9, 1.0, title, size=32, color=d["ink"], bold=True, leading=1.5)
    footer(s, d, n)

def build(d):
    prs = Presentation()
    prs.slide_width = Inches(W); prs.slide_height = Inches(H)
    ink, acc, mut, panel = d["ink"], d["accent"], d["muted"], d["panel"]

    # 1 封面：非对称，大字左对齐，右侧细线+竖排信息
    s = slide(prs); bg_fill(s, d["bg"])
    rect(s, 0, 0, 0.16, H, acc)
    kicker(s, d, d["kicker"], x=0.9, y=1.15)
    text(s, 0.9, 1.75, 9.2, 2.6, d["cover_title"], size=36, color=ink, bold=True, leading=1.18)
    hairline(s, 0.9, 4.05, 2.2, acc)
    text(s, 0.9, 4.35, 9.0, 0.6, d["cover_sub"], size=19, color=mut)
    text(s, 11.15, 1.15, 1.5, 5.2, "一页一观点\n关键词上屏\n讲稿进备注",
         size=14, color=mut, leading=1.5, align=PP_ALIGN.RIGHT)
    hairline(s, 10.85, 1.15, 0.014, mut)  # 竖线（窄矩形近似）
    rect(s, 10.85, 1.15, 0.014, 5.2, mut)
    footer(s, d, 1)

    # 2 目录：编号+细线分隔，不用卡片
    s = slide(prs); bg_fill(s, d["bg"]); title_block(s, d, d["agenda_title"], 2)
    y = 2.45
    for num, t, sub in d["agenda"]:
        text(s, 0.7, y, 1.1, 0.6, num, size=20, color=acc, bold=True)
        text(s, 2.0, y + 0.02, 4.6, 0.6, t, size=20, color=ink, bold=True)
        text(s, 6.9, y + 0.12, 5.7, 0.6, sub, size=18, color=mut)
        hairline(s, 0.7, y + 0.92, 11.93, mut)
        y += 1.28

    # 3 问题：左文右大字（苹果风左文右图变体）
    s = slide(prs); bg_fill(s, d["bg"]); title_block(s, d, d["problem_title"], 3)
    y = 2.6
    for line in d["problem_body"]:
        rect(s, 0.7, y + 0.14, 0.22, 0.035, acc)
        text(s, 1.15, y, 6.6, 0.6, line, size=19, color=ink)
        y += 0.95
    rect(s, 8.6, 2.35, 4.03, 3.55, panel)
    text(s, 8.95, 3.05, 3.4, 2.2, d["problem_side"], size=34, color=acc, bold=True, leading=1.3)

    # 4 居中大字陈述
    s = slide(prs); bg_fill(s, d["bg"])
    rect(s, 6.5, 1.55, 0.34, 0.045, acc)
    text(s, 1.7, 2.35, 9.93, 2.6, d["statement"], size=36, color=ink, bold=True,
         leading=1.35, align=PP_ALIGN.CENTER)
    footer(s, d, 4)

    # 5 Bento 数据页：不等分格 + 超大数字
    s = slide(prs); bg_fill(s, d["bg"]); title_block(s, d, d["data_title"], 5)
    (a, al), (b, bl), (c, cl), (e, el) = d["data"]
    # 左大格
    rect(s, 0.7, 2.3, 5.9, 3.15, panel)
    text(s, 1.1, 2.75, 5.2, 1.5, a, size=54, color=acc, bold=True)
    text(s, 1.1, 4.55, 5.2, 0.5, al, size=18, color=mut)
    # 右上两小格
    for i, (v, lab) in enumerate([(b, bl), (c, cl)]):
        x = 6.85 + i * 3.02
        rect(s, x, 2.3, 2.78, 1.95, panel)
        text(s, x + 0.32, 2.55, 2.2, 0.9, v, size=34, color=ink, bold=True)
        text(s, x + 0.32, 3.55, 2.25, 0.6, lab, size=14, color=mut, leading=1.25)
    # 右下宽格
    rect(s, 6.85, 4.5, 5.78, 0.95, acc)
    on_acc = "FFFFFF" if not d["dark"] else "14161A"
    text(s, 7.17, 4.62, 2.4, 0.6, e, size=28, color=on_acc, bold=True, leading=1.0)
    text(s, 8.95, 4.88, 3.5, 0.5, el, size=18, color=on_acc)
    text(s, 0.7, 5.75, 11.9, 0.5, d["data_note"], size=14, color=mut)

    # 6 对比：两栏细线分隔，右栏主色块=推荐
    s = slide(prs); bg_fill(s, d["bg"]); title_block(s, d, d["cmp_title"], 6)
    lt, lb = d["cmp_left"]; rt, rb = d["cmp_right"]
    text(s, 0.7, 2.5, 5.4, 0.5, lt, size=14, color=mut, bold=True)
    text(s, 0.7, 3.15, 5.4, 2.4, lb, size=20, color=mut, leading=1.5)
    rect(s, 6.55, 2.35, 0.014, 3.6, mut)
    rect(s, 7.0, 2.35, 5.63, 3.6, panel)
    text(s, 7.45, 2.62, 4.8, 0.5, rt, size=14, color=acc, bold=True)
    text(s, 7.45, 3.27, 4.8, 2.4, rb, size=20, color=ink, bold=True, leading=1.5)

    # 7 流程：横线串联三步，无胶囊无图标
    s = slide(prs); bg_fill(s, d["bg"]); title_block(s, d, d["process_title"], 7)
    hairline(s, 0.7, 3.3, 11.93, mut)
    step = 11.93 / len(d["process"])
    for i, (t, sub) in enumerate(d["process"]):
        x = 0.7 + i * step
        rect(s, x, 3.22, 0.16, 0.16, acc)
        text(s, x, 2.55, 3.6, 0.5, f"0{i+1}", size=14, color=acc, bold=True)
        text(s, x, 3.75, step - 0.35, 0.6, t, size=20, color=ink, bold=True)
        text(s, x, 4.5, step - 0.4, 0.9, sub, size=18, color=mut, leading=1.5)

    # 8 金句页：衬线居中
    s = slide(prs); bg_fill(s, d["bg"])
    text(s, 1.7, 2.5, 9.93, 2.4, d["quote"], size=34, color=ink, font=SERIF,
         leading=1.5, align=PP_ALIGN.CENTER)
    rect(s, 6.5, 5.15, 0.34, 0.045, acc)
    footer(s, d, 8)

    # 9 结尾：左对齐大结论 + 下一步
    s = slide(prs); bg_fill(s, d["bg"])
    rect(s, 0, 0, 0.16, H, acc)
    kicker(s, d, "下一步", x=0.9, y=1.5)
    text(s, 0.9, 2.1, 11.0, 1.6, d["close_title"], size=36, color=ink, bold=True, leading=1.25)
    hairline(s, 0.9, 4.15, 2.2, acc)
    text(s, 0.9, 4.5, 10.5, 1.0, d["close_body"], size=19, color=mut, leading=1.5)
    footer(s, d, 9)

    script = ("【大纲】" + d["outline"] + "\n【风格提示词】" + d["style"]
              + "\n【配色】" + d["scheme"]
              + "\n页面只留关键词，讲稿在此备注展开；数据" + "【】" + "占位，填真实数后再讲。")
    for _s in prs.slides:
        _s.notes_slide.notes_text_frame.text = script
    path = os.path.join(OUT, d["file"])
    prs.save(path)
    return path

if __name__ == "__main__":
    for d in DECKS:
        print(build(d))
