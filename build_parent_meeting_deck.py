# -*- coding: utf-8 -*-
"""《家庭生活创畅乐故事》——高一家长会发言配图（依据家长发言稿调整）。"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

# ---------- 主题 ----------
CREAM = "FDF8F2"
PAPER = "FFFCF8"
INK = "3A2E2A"
GREY = "6F625B"
LIGHTGREY = "A7968C"
LINE = "E8DCCE"
TERRA = "C4694A"
TERRA_TINT = "E9B79E"
SAGE = "5F8377"
SAGE_TINT = "AFC4BA"
OCHRE = "BF8A3C"
OCHRE_TINT = "E4C58F"

FONT = "微软雅黑"

P = Presentation()
P.slide_width = Inches(13.333)
P.slide_height = Inches(7.5)
BLANK = P.slide_layouts[6]

SW = 13.333
MARGIN = 0.95
CONTENT_W = SW - 2 * MARGIN


# ---------- 工具 ----------
def set_ea(run, font=FONT):
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", font)


def add_text(slide, x, y, w, h, paras, size=18, color=INK, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.3,
             margin=0.0, wrap=True):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = anchor
    if isinstance(paras, str):
        paras = [paras]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        d = p if isinstance(p, dict) else {"text": p}
        para.alignment = d.get("align", align)
        para.line_spacing = d.get("spacing", spacing)
        if "space_before" in d:
            para.space_before = Pt(d["space_before"])
        if "space_after" in d:
            para.space_after = Pt(d["space_after"])
        parts = d.get("runs")
        if parts is None:
            parts = [(d.get("text", ""), {})]
        for text, st in parts:
            r = para.add_run()
            r.text = text
            r.font.size = Pt(st.get("size", d.get("size", size)))
            r.font.bold = st.get("bold", d.get("bold", bold))
            r.font.color.rgb = RGBColor.from_string(st.get("color", d.get("color", color)))
            r.font.name = st.get("font", FONT)
            set_ea(r, st.get("font", FONT))
    return box


def rect(slide, x, y, w, h, fill=None, line=None, radius=0.04,
         shape=MSO_SHAPE.ROUNDED_RECTANGLE, line_w=1.0):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    style = s._element.find(qn("p:style"))
    if style is not None:
        s._element.remove(style)
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = RGBColor.from_string(line)
        s.line.width = Pt(line_w)
    else:
        s.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            s.adjustments[0] = radius
        except Exception:
            pass
    s.text_frame.word_wrap = True
    return s


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color)


def new_slide(bg=CREAM):
    s = P.slides.add_slide(BLANK)
    set_bg(s, bg)
    return s


def header(slide, kicker, title, accent=TERRA, title_size=32):
    add_text(slide, MARGIN, 0.6, 7.0, 0.32, kicker, size=12.5, color=accent, bold=True)
    add_text(slide, MARGIN, 0.94, 10.8, 0.72, title, size=title_size, bold=True,
             color=INK, spacing=1.1)
    rect(slide, MARGIN, 1.78, 0.5, 0.055, fill=accent, radius=0)


def footer(slide, num, dark=False):
    c = "E7BFA9" if dark else LIGHTGREY
    add_text(slide, MARGIN, 6.92, 6.0, 0.28, "家庭生活创畅乐故事", size=9.5, color=c)
    add_text(slide, SW - MARGIN - 1.2, 6.92, 1.2, 0.28, f"{num:02d}",
             size=9.5, color=c, align=PP_ALIGN.RIGHT)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def number_circle(slide, x, y, d, label, color, text_color=CREAM, size=11):
    s = rect(slide, x, y, d, d, fill=color, shape=MSO_SHAPE.OVAL)
    tf = s.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.line_spacing = 1.0
    r = p.add_run()
    r.text = label
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = RGBColor.from_string(text_color)
    r.font.name = FONT
    set_ea(r)
    return s


# =====================================================================
# 01 封面
# =====================================================================
s = new_slide()
rect(s, 9.35, -2.05, 6.5, 6.5, fill="F4E7DA", shape=MSO_SHAPE.OVAL)
rect(s, 10.45, 0.55, 4.15, 4.15, fill=TERRA, shape=MSO_SHAPE.OVAL)
rect(s, 11.55, 3.15, 2.0, 2.0, fill=OCHRE, shape=MSO_SHAPE.OVAL)

add_text(s, MARGIN, 1.36, 8.2, 0.34,
         [{"runs": [("高一家长会", {"bold": True}), ("  ·  家长代表分享", {"bold": False})]}],
         size=14, color=TERRA)
add_text(s, MARGIN - 0.03, 1.86, 9.2, 0.95, "家庭生活", size=58, bold=True, color=INK, spacing=1.0)
add_text(s, MARGIN - 0.03, 2.86, 9.2, 1.0,
         [{"runs": [("创畅乐", {"color": TERRA}), ("故事", {"color": INK})]}],
         size=58, bold=True, spacing=1.0)
rect(s, MARGIN, 4.24, 1.25, 0.05, fill=TERRA, radius=0)
add_text(s, MARGIN, 4.56, 7.9, 1.0,
         "普通人家，柴米油盐里的细碎闪光。",
         size=17.5, color=GREY, spacing=1.5)
add_text(s, MARGIN, 6.35, 8.2, 0.35, "创意 · 顺畅 · 快乐 —— 一个家最好的状态",
         size=12.5, color=LIGHTGREY)
notes(s, "开场：各位老师、各位家长，大家晚上好！"
         "今天能有机会和大家交流孩子的教育问题，我很荣幸。"
         "首先，请允许我代表在座的家长，向辛勤付出的班主任吴老师和各位任课老师道一声：老师们，辛苦了！")

# =====================================================================
# 02 心里话
# =====================================================================
s = new_slide()
header(s, "开 场", "先说两句心里话")
blocks = [
    ("感  谢", "老师们，辛苦了。", "代表在座的各位家长，向班主任吴老师和各位任课老师，道一声最诚挚的感谢。", TERRA, MARGIN),
    ("忐  忑", "我谈不上有什么「育儿经」。", "在座优秀的家长那么多，接到老师邀请时，我心里其实很忐忑。", SAGE, 6.62),
]
for label, big, body, c, x in blocks:
    rect(s, x, 2.14, 5.4, 2.06, fill=PAPER, line=LINE, radius=0.04)
    add_text(s, x + 0.4, 2.34, 4.6, 0.28, label, size=10.5, color=c, bold=True)
    add_text(s, x + 0.4, 2.66, 4.62, 0.55, big, size=21, bold=True, color=INK, spacing=1.2)
    add_text(s, x + 0.4, 3.28, 4.62, 0.8, body, size=12.5, color=GREY, spacing=1.45)
rect(s, MARGIN, 4.55, CONTENT_W, 1.06, fill="F8EBE3", radius=0.04)
add_text(s, MARGIN + 0.42, 4.72, CONTENT_W - 0.9, 0.75,
         "所以今天，我只想讲讲我们普通人家，柴米油盐里的细碎闪光。",
         size=18, color=INK, spacing=1.3, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, MARGIN, 5.92, 8.0, 0.35, "—— 一个高一学生家长", size=12, color=LIGHTGREY)
footer(s, 2)
notes(s, "接到邀请时我很忐忑，在座优秀的家长那么多，我谈不上有什么育儿经。"
         "但听到「家庭生活创畅乐」这几个字，我脑海里没有环游世界的宏大叙事，"
         "全是咱们普通人家柴米油盐里的细碎闪光。")

# =====================================================================
# 03 三个关键词
# =====================================================================
s = new_slide()
header(s, "OVERVIEW", "一个家最好的状态")
add_text(s, MARGIN, 2.02, 10.0, 0.4, "不是永远完美无缺，而是——", size=17, color=GREY)
cards = [
    ("01", "创意", "生活需要包容", "换一个入口，孩子才愿意把门打开。", TERRA),
    ("02", "顺畅", "沟通需要倾听", "先接住情绪，再谈事情，话才走得通。", SAGE),
    ("03", "快乐", "氛围需要笑声", "笑声，是一个家最便宜也最贵的装修。", OCHRE),
]
cw = 3.72
gap = (CONTENT_W - 3 * cw) / 2
for i, (num, kw, sub, desc, c) in enumerate(cards):
    x = MARGIN + i * (cw + gap)
    rect(s, x, 2.6, cw, 2.82, fill=PAPER, line=LINE, radius=0.03)
    rect(s, x, 2.6, cw, 0.07, fill=c, radius=0)
    add_text(s, x + 0.4, 2.8, 1.4, 0.5, num, size=26, bold=True, color=c, spacing=1.0)
    add_text(s, x + 0.4, 3.3, cw - 0.8, 0.5, kw, size=25, bold=True, color=INK, spacing=1.0)
    add_text(s, x + 0.4, 3.86, cw - 0.8, 0.34, sub, size=13.5, color=c, bold=True)
    rect(s, x + 0.4, 4.26, 0.4, 0.03, fill=LINE, radius=0)
    add_text(s, x + 0.4, 4.4, cw - 0.8, 0.8, desc, size=13, color=GREY, spacing=1.45)
add_text(s, 0, 5.92, SW, 0.4, "家不是讲道理的地方，而是把日子过出温度的地方。",
         size=16, color=INK, align=PP_ALIGN.CENTER)
footer(s, 3)
notes(s, "人到中年，都在为生活和孩子的未来奔波。但我越来越觉得，"
         "一个家庭最好的状态，不是永远完美无缺，而是充满创意、沟通顺畅、氛围快乐。")

# =====================================================================
# 04 章节一
# =====================================================================
s = new_slide(TERRA)
add_text(s, 7.55, 0.55, 5.6, 4.4, "01", size=250, bold=True, color="D08A6F", spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 一 部 分", size=13, color="F6DCCF", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "创意", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "生活需要包容", size=26, color="F9E7DC")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="F4CBB6", radius=0)
add_text(s, MARGIN, 4.76, 6.6, 0.9, "换一个入口，孩子就愿意把门打开。",
         size=17, color="FBEADE", spacing=1.5)
footer(s, 4, dark=True)
notes(s, "第一点，创意——生活需要包容。这里的创意不是花多少钱，而是换一种和孩子相处的方式。")

# =====================================================================
# 05 故事一：身高贴
# =====================================================================
s = new_slide()
header(s, "一 · 创意", "一张身高贴，换了一个入口")

rect(s, MARGIN, 2.06, 5.35, 1.7, fill="F2ECE5", radius=0.04)
add_text(s, MARGIN + 0.38, 2.24, 4.5, 0.28, "以 前 · 初 中", size=10.5, color=GREY, bold=True)
add_text(s, MARGIN + 0.38, 2.58, 4.55, 1.0,
         "一回家就关房门、刷题、玩手机。想关心两句，往往变成「查岗」，气氛很紧张。",
         size=13, color=GREY, spacing=1.5)

rect(s, MARGIN, 3.9, 5.35, 1.85, fill="F8EBE3", radius=0.04)
add_text(s, MARGIN + 0.38, 4.06, 4.5, 0.28, "现 在 · 高 中 住 校", size=10.5, color=TERRA, bold=True)
add_text(s, MARGIN + 0.38, 4.4, 4.55, 1.2,
         "墙上贴一张身高贴。进门先量身高、称体重，然后主动来报：「爸，长了两厘米。」",
         size=13, color=INK, spacing=1.5)

rect(s, 6.55, 2.06, 5.83, 3.69, fill=PAPER, line=LINE, radius=0.04)
add_text(s, 6.98, 2.36, 5.0, 1.0,
         "把枯燥的居家生活，变成一场共同参与的「项目」。",
         size=19, bold=True, color=INK, spacing=1.4)
items = [
    "他要的不是监督，是被看见。",
    "父母不是监工，是队友。",
    "门打开了，话才进得来。",
]
for i, t in enumerate(items):
    y = 3.72 + i * 0.56
    rect(s, 6.98, y + 0.09, 0.08, 0.08, fill=TERRA, shape=MSO_SHAPE.OVAL)
    add_text(s, 7.2, y, 4.85, 0.36, t, size=13.5, color=GREY, spacing=1.2)
add_text(s, MARGIN, 6.06, 8.0, 0.35, "小小的创新，把家变成了共同参与的地方。",
         size=14, bold=True, color=TERRA)
footer(s, 5)
notes(s, "孩子读初中时，一回家就关房门、刷题、玩手机。我们想关心两句，往往变成「查岗」，气氛很紧张。"
         "现在他上高中住校，每周回来一次。我换了个思路，买了一张量身高的贴纸贴在墙上。"
         "他回来第一件事就是去量身高、称体重，然后跑来跟我们说长高了多少、重了多少。"
         "这种小小的创新，把枯燥的居家生活变成了一场共同参与的项目。"
         "当孩子感受到的是包容而不是压力，发现父母不是只会盯着成绩单的监工，他反而能更快调整心态。")

# =====================================================================
# 06 创意的三个入口
# =====================================================================
s = new_slide()
header(s, "一 · 创意", "换一个入口，门就开了")
rows = [
    ("换入口", "把「作业写完没」，换成「这周有什么新鲜事」。", "先聊人，再聊事。"),
    ("造项目", "一张身高贴、一台体重秤、一起做顿饭、共同养盆花。", "有共同的事，才有共同的话。"),
    ("当队友", "把「我监督你」，换成「我陪你一起」。", "队友之间，才说真话。"),
]
for i, (t, body, tag) in enumerate(rows):
    y = 2.1 + i * 1.34
    number_circle(s, MARGIN, y + 0.06, 0.46, f"0{i+1}", TERRA)
    add_text(s, MARGIN + 0.68, y, 3.0, 0.4, t, size=18, bold=True, color=INK, spacing=1.1)
    add_text(s, MARGIN + 2.9, y + 0.04, 7.6, 0.4, body, size=14, color=GREY, spacing=1.2)
    add_text(s, MARGIN + 2.9, y + 0.46, 7.6, 0.3, tag, size=11.5, color=TERRA)
    if i < 2:
        rect(s, MARGIN, y + 1.14, CONTENT_W - 0.2, 0.012, fill=LINE, radius=0)
rect(s, MARGIN, 6.16, 7.6, 0.55, fill="F8EBE3", radius=0.06)
add_text(s, MARGIN + 0.3, 6.22, 7.0, 0.45, "包容不是放任，是先给安全感，再谈要求。",
         size=14, bold=True, color=TERRA, anchor=MSO_ANCHOR.MIDDLE)
footer(s, 6)
notes(s, "很多家长问，具体怎么做？我总结成三个入口：换入口、造项目、当队友。"
         "核心只有一句：包容不是放任，是先给安全感，再谈要求。")

# =====================================================================
# 07 章节二
# =====================================================================
s = new_slide(SAGE)
add_text(s, 7.55, 0.55, 5.6, 4.4, "02", size=250, bold=True, color="8DABA0", spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 二 部 分", size=13, color="D8E5DE", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "顺畅", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "沟通需要倾听", size=26, color="E6F0EA")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="BFD6CA", radius=0)
add_text(s, MARGIN, 4.76, 6.6, 0.9, "亲子关系，最怕的是「堵」。",
         size=17, color="EDF5F0", spacing=1.5)
footer(s, 7, dark=True)
notes(s, "第二点，顺畅——沟通需要倾听。咱们平时工作讲究流程顺畅，其实亲子关系最怕「堵」。")

# =====================================================================
# 08 故事二：800米
# =====================================================================
s = new_slide()
header(s, "二 · 顺畅", "800米倒数第三，他说了很久", accent=SAGE)

rect(s, MARGIN, 2.06, 5.62, 3.78, fill="E7EFEA", radius=0.04)
add_text(s, MARGIN + 0.42, 2.26, 4.8, 0.3, "午 饭 桌 上 的 对 话", size=10.5, color=SAGE, bold=True)
dialogue = [
    {"runs": [("孩子：", {"bold": True, "color": SAGE}),
              ("“运动会800米，我小组倒数第三。”", {"color": INK})], "space_before": 12},
    {"runs": [("我：", {"bold": True, "color": SAGE}),
              ("“重在参与，就当锻炼身体。”", {"color": INK})], "space_before": 12},
    {"text": "那天他讲了很多，连学习上的担心，也一并说了。",
     "size": 12, "color": GREY, "space_before": 16},
]
add_text(s, MARGIN + 0.42, 2.72, 4.85, 2.0, dialogue, size=15.5, spacing=1.45)
rect(s, MARGIN + 0.42, 5.02, 4.7, 0.012, fill="CBDCD3", radius=0)
add_text(s, MARGIN + 0.42, 5.16, 4.75, 0.45,
         "这顿饭，我们没谈成绩，只聊了他的比赛。", size=11.5, color=SAGE, spacing=1.3)

add_text(s, 6.85, 2.16, 5.5, 0.9, "他不缺一个教练，\n缺一个听众。",
         size=22, bold=True, color=INK, spacing=1.35)
tips = [
    "情绪有了出口，话才愿意往里走。",
    "先接住人，再谈事情。",
    "不急着评理，他才愿意多说。",
]
for i, t in enumerate(tips):
    y = 3.5 + i * 0.72
    rect(s, 6.85, y + 0.1, 0.08, 0.08, fill=SAGE, shape=MSO_SHAPE.OVAL)
    add_text(s, 7.08, y, 5.3, 0.4, t, size=13.5, color=GREY, spacing=1.2)
add_text(s, MARGIN, 6.12, 11.4, 0.35, "顺畅的沟通，是家庭最好的润滑剂。",
         size=15, bold=True, color=SAGE)
footer(s, 8)
notes(s, "高中孩子压力大，有时候回家会甩脸子。以前我会觉得「这孩子怎么不懂事」，现在我学会了「情绪复盘」。"
         "中午一家人坐在一起吃饭，边吃边聊。上次运动会，他主动说起800米小组赛跑了倒数第三。"
         "我说，活动重在参与，就当锻炼身体。那天他讲了很多，连学习上的困难也主动说了。"
         "沟通的管道打通了，孩子心里的压力有了出口，反而更愿意跟我们聊。")

# =====================================================================
# 09 倾听三件事
# =====================================================================
s = new_slide()
header(s, "二 · 顺畅", "倾听，藏在三件小事里", accent=SAGE)
tools = [
    ("01", "饭桌十分钟", "中午一家人坐下吃饭，先聊今天，不急着聊成绩。",
     "饭桌上的松弛，是最好的开场。"),
    ("02", "先接情绪", "「看你今天有点累」比「你怎么又这样」，更容易让人开口。",
     "情绪被接住，道理才听得进。"),
    ("03", "多问一句", "「后来呢」「你怎么看」，把评判换成好奇。",
     "少给答案，多给空间。"),
]
cw = 3.72
gap = (CONTENT_W - 3 * cw) / 2
for i, (num, t, body, tag) in enumerate(tools):
    x = MARGIN + i * (cw + gap)
    rect(s, x, 2.1, cw, 3.34, fill=PAPER, line=LINE, radius=0.04)
    add_text(s, x + 0.38, 2.3, cw - 0.76, 0.5, num, size=26, bold=True, color=SAGE_TINT, spacing=1.0)
    add_text(s, x + 0.38, 2.86, cw - 0.76, 0.42, t, size=18, bold=True, color=INK, spacing=1.1)
    add_text(s, x + 0.38, 3.36, cw - 0.76, 1.1, body, size=13, color=GREY, spacing=1.5)
    rect(s, x + 0.38, 4.34, cw - 0.76, 0.02, fill=LINE, radius=0)
    add_text(s, x + 0.38, 4.5, cw - 0.76, 0.7, tag, size=12, color=SAGE, spacing=1.4)
add_text(s, MARGIN, 5.96, 11.4, 0.35, "沟通的目标不是赢，是让孩子愿意继续说。",
         size=15, bold=True, color=INK)
footer(s, 9)
notes(s, "倾听不是沉默，是让孩子把话说完。三个动作：饭桌十分钟、先接情绪、多问一句。"
         "特别提醒：孩子说话的时候，别急着给方案。")

# =====================================================================
# 10 章节三
# =====================================================================
s = new_slide(OCHRE)
add_text(s, 7.55, 0.55, 5.6, 4.4, "03", size=250, bold=True, color="D3A25B", spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 三 部 分", size=13, color="F6E4C6", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "快乐", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "氛围需要笑声", size=26, color="FAEBD1")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="EBCB9C", radius=0)
add_text(s, MARGIN, 4.76, 6.8, 0.9, "快乐不需要昂贵的代价。",
         size=17, color="FDF3E1", spacing=1.5)
footer(s, 10, dark=True)
notes(s, "第三点，快乐——氛围需要笑声。到了咱们这个年纪，深知生活不易，"
         "但我觉得，快乐是一种能力，更是一种责任。")

# =====================================================================
# 11 故事三：爷爷的450
# =====================================================================
s = new_slide()
header(s, "三 · 快乐", "爷爷一句话，把低气压吹散了", accent=OCHRE)
add_text(s, MARGIN, 1.98, 6.2, 0.95,
         "期中考语文没考好，家里气氛有点低。我没批评他，只说了句：「没事，咱们看看问题出在哪。」",
         size=13.5, color=GREY, spacing=1.5)

rect(s, MARGIN, 3.16, 6.3, 2.12, fill="FAF0DE", radius=0.04)
add_text(s, MARGIN + 0.42, 3.34, 5.4, 0.3, "爷 爷 的 一 句 话", size=10.5, color=OCHRE, bold=True)
add_text(s, MARGIN + 0.42, 3.66, 5.5, 0.6,
         "“语数英三科，有没有考到450？”", size=22, bold=True, color=INK, spacing=1.1)
add_text(s, MARGIN + 0.42, 4.46, 5.45, 0.65,
         "三科满分450——一桌人全笑了，孩子也跟着笑了。", size=11.5, color=GREY, spacing=1.4)

add_text(s, 7.62, 2.0, 4.8, 0.85,
         ["快乐不需要", {"text": "昂贵的代价。", "space_before": 4}],
         size=21, bold=True, color=OCHRE, spacing=1.3)
add_text(s, 7.62, 3.16, 4.75, 1.0,
         "笑声，是把「没考好」，翻译成「下次再来」的能力。",
         size=14, color=GREY, spacing=1.55)
add_text(s, 7.62, 4.02, 4.75, 1.0,
         "被一起笑过的事，就不那么可怕了。",
         size=14, color=GREY, spacing=1.55)
add_text(s, MARGIN, 5.94, 11.4, 0.35, "这些瞬间，就是支撑我们走过高中三年的力量。",
         size=14, bold=True, color=OCHRE)
footer(s, 11)
notes(s, "上周期中考，孩子语文没考好，家里气氛有点低。我没批评他，先鼓励了他。"
         "这时他爷爷正好坐在旁边，笑着问：「语数英三科，有没有考到450？」"
         "（三科满分450，这明显是句玩笑话。）当时我们一家人全笑出了声，孩子也笑了。"
         "虽然他没发挥到最好，但爷爷这句话让全家都轻松了下来。")

# =====================================================================
# 12 快乐清单
# =====================================================================
s = new_slide()
header(s, "三 · 快乐", "我们家的快乐，都很便宜", accent=OCHRE)
jokes = [
    ("一顿饭", "周末全家坐下来吃顿饭，哪怕只是一碗面。"),
    ("一幅拼图", "一起被同一件难事难住，再一起把它拼完。"),
    ("一道糊了的菜", "妈妈红烧肉做糊了，全家互相调侃着吃完。"),
    ("一个家里的梗", "只有我们懂的笑话，说一次笑一次。"),
]
for i, (t, desc) in enumerate(jokes):
    y = 2.05 + i * 1.12
    add_text(s, MARGIN, y + 0.06, 0.8, 0.4, f"0{i+1}", size=15, bold=True, color=OCHRE_TINT)
    add_text(s, MARGIN + 0.72, y, 3.2, 0.45, t, size=18, bold=True, color=INK, spacing=1.1)
    add_text(s, MARGIN + 4.0, y + 0.05, 7.2, 0.45, desc, size=14, color=GREY, spacing=1.2)
    if i < len(jokes) - 1:
        rect(s, MARGIN, y + 0.94, CONTENT_W - 0.2, 0.012, fill=LINE, radius=0)
add_text(s, MARGIN, 6.5, 11.4, 0.35, "快乐是一种能力，也是一种责任。", size=13.5, bold=True, color=OCHRE)
footer(s, 12)
notes(s, "快乐不需要昂贵的代价。也许是周末全家坐在一起拼完一幅难倒人的拼图，"
         "也许是妈妈做糊了红烧肉时大家互相调侃的哈哈大笑。"
         "这些瞬间，就是支撑我们走过高中三年最坚实的力量。")

# =====================================================================
# 13 收尾
# =====================================================================
s = new_slide()
rect(s, 9.5, 3.85, 5.6, 5.6, fill="F4E7DA", shape=MSO_SHAPE.OVAL)
rect(s, 11.05, 5.35, 3.4, 3.4, fill=TERRA_TINT, shape=MSO_SHAPE.OVAL)
add_text(s, 0, 0.98, SW, 0.35, "写 在 最 后", size=12, color=TERRA, bold=True, align=PP_ALIGN.CENTER)
add_text(s, 0.8, 1.42, SW - 1.6, 1.3,
         ["高中三年，是孩子破茧成蝶的过程，",
          {"text": "也是我们家长自我修行的旅程。", "space_before": 6}],
         size=24, bold=True, color=INK, align=PP_ALIGN.CENTER, spacing=1.5)
rect(s, SW / 2 - 0.62, 2.98, 1.24, 0.045, fill=TERRA, radius=0)
lines = [
    "多一点耐心，少一点抱怨",
    "多一点鼓励，少一点比较",
    "多一点笑声，少一点较劲",
]
for i, t in enumerate(lines):
    y = 3.3 + i * 0.62
    add_text(s, 0, y, SW, 0.42, t, size=17, color=INK, align=PP_ALIGN.CENTER, spacing=1.1)
add_text(s, 0, 5.2, SW, 0.35, "感谢吴老师，感谢各位任课老师。",
         size=13, color=GREY, align=PP_ALIGN.CENTER)
add_text(s, 0.8, 5.6, SW - 1.6, 0.5,
         "愿孩子们顺利度过高一，三年后交出一份满意的答卷。",
         size=18, bold=True, color=INK, align=PP_ALIGN.CENTER)
add_text(s, 0, 6.3, SW, 0.4, "谢 谢 大 家", size=12, color=LIGHTGREY, align=PP_ALIGN.CENTER)
notes(s, "各位家长，高中三年，是孩子破茧成蝶的过程，也是我们自我修行的旅程。"
         "让我们用创意点亮生活，用顺畅的沟通连接彼此，用快乐的心态去包容不完美。"
         "高一这一年，是孩子脱胎换骨的一年。我们也许无法在学业上给他们太多具体指导，"
         "但可以做他们最坚实的后盾：多一点耐心，少一点抱怨；多一点鼓励，少一点比较。"
         "我相信，在吴老师和各位任课老师的带领下，在全体家长的配合下，"
         "孩子们一定能顺利度过高一适应期，三年后交出一份满意的答卷。我的分享就到这里，谢谢大家！")

out = "家庭生活创畅乐故事.pptx"
P.save(out)
print("saved:", out, "slides:", len(P.slides))



