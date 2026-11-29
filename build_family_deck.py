# -*- coding: utf-8 -*-
"""生成《家庭生活创畅乐故事》演示文稿。"""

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
GREY = "7A6C64"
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


def header(slide, kicker, title, accent=TERRA):
    add_text(slide, MARGIN, 0.6, 6.0, 0.32, kicker, size=12.5, color=accent, bold=True)
    add_text(slide, MARGIN, 0.94, 10.6, 0.72, title, size=32, bold=True, color=INK, spacing=1.1)
    rect(slide, MARGIN, 1.76, 0.5, 0.055, fill=accent, radius=0)


def footer(slide, num, dark=False):
    c = TERRA_TINT if dark else LIGHTGREY
    add_text(slide, MARGIN, 6.92, 6.0, 0.28, "家庭生活创畅乐故事", size=9.5, color=c)
    add_text(slide, SW - MARGIN - 1.2, 6.92, 1.2, 0.28, f"{num:02d}",
             size=9.5, color=c, align=PP_ALIGN.RIGHT)


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def number_circle(slide, x, y, d, label, color, text_color=CREAM, size=11.5):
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
# 装饰圆
rect(s, 9.35, -2.05, 6.5, 6.5, fill="F4E7DA", shape=MSO_SHAPE.OVAL)
rect(s, 10.45, 0.55, 4.15, 4.15, fill=TERRA, shape=MSO_SHAPE.OVAL)
rect(s, 11.55, 3.15, 2.0, 2.0, fill=OCHRE, shape=MSO_SHAPE.OVAL)

add_text(s, MARGIN, 1.42, 7.5, 0.34,
         [{"runs": [("家庭叙事", {"bold": True}), ("  ·  三个关键词", {"bold": False})]}],
         size=14, color=TERRA)
add_text(s, MARGIN - 0.03, 1.92, 9.2, 0.95, "家庭生活", size=58, bold=True, color=INK, spacing=1.0)
add_text(s, MARGIN - 0.03, 2.92, 9.2, 1.0,
         [{"runs": [("创畅乐", {"color": TERRA}), ("故事", {"color": INK})]}],
         size=58, bold=True, spacing=1.0)
rect(s, MARGIN, 4.28, 1.25, 0.05, fill=TERRA, radius=0)
add_text(s, MARGIN, 4.6, 7.9, 1.0,
         "创意，让爱有形状；顺畅，让话被听见；松弛，让笑留在家。",
         size=17.5, color=GREY, spacing=1.5)
add_text(s, MARGIN, 6.35, 7.0, 0.35, "一份关于「家如何更好待」的分享", size=12.5, color=LIGHTGREY)
notes(s, "开场：今天想聊的不是「怎么把家管好」，而是「怎么让家更好待」。"
         "用三个字串起来：创、畅、乐——创意、顺畅、松弛。")

# =====================================================================
# 02 三个关键词
# =====================================================================
s = new_slide()
header(s, "OVERVIEW", "三个关键词，一种家的节奏")
cards = [
    ("01", "创意", "生活需要关爱", "把在意变成行动，日常就有了新意。", TERRA),
    ("02", "顺畅", "沟通需要倾听", "先接住情绪，再谈事情，话才走得通。", SAGE),
    ("03", "松弛", "氛围需要调侃", "允许不完美，家才容得下真实的人。", OCHRE),
]
cw = 3.72
gap = (CONTENT_W - 3 * cw) / 2
for i, (num, kw, sub, desc, c) in enumerate(cards):
    x = MARGIN + i * (cw + gap)
    rect(s, x, 2.18, cw, 3.22, fill=PAPER, line=LINE, radius=0.03)
    rect(s, x, 2.18, cw, 0.075, fill=c, radius=0)
    add_text(s, x + 0.42, 2.44, 1.4, 0.55, num, size=30, bold=True, color=c, spacing=1.0)
    add_text(s, x + 0.42, 3.05, cw - 0.84, 0.6, kw, size=27, bold=True, color=INK, spacing=1.0)
    add_text(s, x + 0.42, 3.68, cw - 0.84, 0.34, sub, size=14, color=c, bold=True)
    rect(s, x + 0.42, 4.12, 0.42, 0.03, fill=LINE, radius=0)
    add_text(s, x + 0.42, 4.28, cw - 0.84, 1.1, desc, size=13.5, color=GREY, spacing=1.45)
add_text(s, 0, 5.95, SW, 0.4, "家不是讲道理的地方，而是把日子过出温度的地方。",
         size=16, color=INK, align=PP_ALIGN.CENTER)
footer(s, 2)
notes(s, "开场：不急着讲方法，先给出三个关键词。创、畅、乐，分别对应关爱、倾听、调侃。"
         "整场分享只回答一个问题：怎样让家更好待。")

# =====================================================================
# 03 章节一
# =====================================================================
s = new_slide(TERRA)
add_text(s, 7.55, 0.55, 5.6, 4.4, "01", size=250, bold=True, color="D08A6F",
         spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 一 部 分", size=13, color="F6DCCF", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "创意", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "生活需要关爱", size=26, color="F9E7DC")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="F4CBB6", radius=0)
add_text(s, MARGIN, 4.76, 6.4, 0.9, "真正的创意，是有人愿意为你多想一步。",
         size=17, color="FBEADE", spacing=1.5)
footer(s, 3, dark=True)
notes(s, "第一部分：创意。这里的创意不是才艺，不是花多少钱，而是关爱的具体形状。")

# =====================================================================
# 04 创意的起点
# =====================================================================
s = new_slide()
header(s, "一 · 创意", "关爱，是创意的起点")
add_text(s, MARGIN, 2.12, 5.15, 1.4,
         "创意不是灵光一现的天赋，而是「我在意你」的行动化。当一个人被看见，日常就会自己长出主意。",
         size=16.5, color=GREY, spacing=1.6)
add_text(s, MARGIN, 3.56, 5.15, 1.2,
         "一碗不放葱的面、一把更软的椅子、一句「辛苦了」——它们都很小，却都在说：我在意你。",
         size=16.5, color=GREY, spacing=1.6)
rect(s, MARGIN, 5.18, 5.15, 1.22, fill="F8EBE3", radius=0.05)
add_text(s, MARGIN + 0.38, 5.33, 4.4, 0.3, "创 意 的 公 式", size=10.5, color=TERRA, bold=True)
add_text(s, MARGIN + 0.38, 5.66, 4.5, 0.5,
         [{"runs": [("看见需求", {"bold": True, "color": TERRA}),
                    ("  ×  多做一步  =  惊喜", {"color": INK})]}],
         size=15.5, spacing=1.2)

rows = [
    ("看见", "她总揉肩膀，就换一把更软的椅子。", "不用问，先做。"),
    ("记住", "他不吃葱，点菜时先说一句。", "被记住，是最轻的偏爱。"),
    ("多做一点", "把「我来吧」说出口，而不是等对方开口。", "主动，能省掉一半委屈。"),
]
rx = 6.55
for i, (t, body, tag) in enumerate(rows):
    y = 2.16 + i * 1.42
    number_circle(s, rx, y + 0.02, 0.46, f"0{i+1}", TERRA, size=11)
    add_text(s, rx + 0.66, y - 0.04, 5.0, 0.36, t, size=17, bold=True, color=INK, spacing=1.1)
    add_text(s, rx + 0.66, y + 0.34, 5.05, 0.34, body, size=13.5, color=GREY, spacing=1.3)
    add_text(s, rx + 0.66, y + 0.7, 5.05, 0.3, tag, size=11.5, color=TERRA)
footer(s, 4)
notes(s, "讲三件小事：看见、记住、多做一点。创意不是想出来的，是被在意逼出来的。"
         "可以现场问听众：最近一次被家人「看见」是什么时候？")

# =====================================================================
# 05 可执行的小事
# =====================================================================
s = new_slide()
header(s, "一 · 创意", "把关爱，做成可执行的小事")
items = [
    ("每周一问", "“这周有什么我能替你做的？”", "把关心从心里搬到台面上，别让对方猜。"),
    ("一人一菜", "周末各做一道自己想吃菜。", "参与感比厨艺重要，难吃也是共同记忆。"),
    ("家庭盲盒", "抽一张“今晚一起做的事”。", "把重复的夜晚，变成一点小小的冒险。"),
    ("照片墙", "每月洗出三张照片贴上去。", "让家的记忆看得见，而不是只存在手机里。"),
]
cw, ch = 5.32, 1.9
for i, (t, lead, desc) in enumerate(items):
    x = MARGIN + (i % 2) * (cw + 0.45)
    y = 2.12 + (i // 2) * (ch + 0.3)
    rect(s, x, y, cw, ch, fill=PAPER, line=LINE, radius=0.05)
    rect(s, x, y + 0.32, 0.05, 0.42, fill=TERRA, radius=0)
    add_text(s, x + 0.34, y + 0.28, cw - 0.7, 0.4, t, size=17.5, bold=True, color=INK, spacing=1.0)
    add_text(s, x + 0.34, y + 0.78, cw - 0.7, 0.38, lead, size=13, color=TERRA, spacing=1.2)
    add_text(s, x + 0.34, y + 1.2, cw - 0.7, 0.55, desc, size=12.5, color=GREY, spacing=1.35)
add_text(s, MARGIN, 6.34, 8.0, 0.35, "创意不需要预算，只需要注意力。", size=15, bold=True, color=TERRA)
footer(s, 5)
notes(s, "这四件事都可以这周就做。重点是「可执行」：不追求感动，只追求发生。")

# =====================================================================
# 06 章节二
# =====================================================================
s = new_slide(SAGE)
add_text(s, 7.55, 0.55, 5.6, 4.4, "02", size=250, bold=True, color="8DABA0",
         spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 二 部 分", size=13, color="D8E5DE", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "顺畅", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "沟通需要倾听", size=26, color="E6F0EA")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="BFD6CA", radius=0)
add_text(s, MARGIN, 4.76, 6.4, 0.9, "先听见，再回应——话才走得进心里。",
         size=17, color="EDF5F0", spacing=1.5)
footer(s, 6, dark=True)
notes(s, "第二部分：顺畅。顺畅不是没矛盾，而是有话能说、说了有人听。")

# =====================================================================
# 07 两种开口
# =====================================================================
s = new_slide()
header(s, "二 · 顺畅", "先听见，再回应", accent=SAGE)
panels = [
    (MARGIN, "急 着 解 决", ["“这有什么好哭的？”", "“你应该早点……”", "“我早就说过了。”"],
     "F2ECE5", GREY, "听起来像评判，于是对方闭嘴。"),
    (6.92, "先 接 住 情 绪", ["“你现在很难受吧。”", "“我在听，你慢慢说。”", "“需要我做点什么吗？”"],
     "E7EFEA", SAGE, "听起来像陪伴，于是话就多起来。"),
]
for x, label, quotes, bgc, accent, tail in panels:
    rect(s, x, 2.12, 5.45, 3.62, fill=bgc, radius=0.04)
    add_text(s, x + 0.44, 2.36, 4.6, 0.3, label, size=11, color=accent, bold=True)
    qs = [{"text": q, "size": 16.5, "color": INK, "space_before": 14} for q in quotes]
    add_text(s, x + 0.44, 2.78, 4.6, 1.9, qs, size=16.5, spacing=1.35)
    add_text(s, x + 0.44, 4.94, 4.6, 0.55, tail, size=12, color=accent, spacing=1.3)
add_text(s, MARGIN, 6.06, 11.4, 0.4,
         "同一件事，换一种开口，家里的空气就换了一种味道。", size=16, color=GREY)
footer(s, 7)
notes(s, "左右对比要念出来，让听众感受语气差别。左边不是坏话，只是太快进入解决问题模式。"
         "先处理情绪，再处理事情，顺序反了，事情也办不成。")

# =====================================================================
# 08 倾听工具
# =====================================================================
s = new_slide()
header(s, "二 · 顺畅", "三个小动作，让对话顺起来", accent=SAGE)
tools = [
    ("01", "复述一句", "把听到的说回去，确认自己没听岔。",
     "“你是说，方案在会上被否了？”"),
    ("02", "停三秒", "不抢话，不急着给建议，让沉默留一点空间。",
     "三秒之后，对方常会说出更真实的那句。"),
    ("03", "问开放题", "用“后来呢”代替“你是不是又……”，把评判换成好奇。",
     "“这件事里，你最在意哪一点？”"),
]
cw = 3.72
gap = (CONTENT_W - 3 * cw) / 2
for i, (num, t, body, eg) in enumerate(tools):
    x = MARGIN + i * (cw + gap)
    rect(s, x, 2.1, cw, 3.62, fill=PAPER, line=LINE, radius=0.04)
    add_text(s, x + 0.38, 2.3, cw - 0.76, 0.5, num, size=26, bold=True, color=SAGE_TINT, spacing=1.0)
    add_text(s, x + 0.38, 2.86, cw - 0.76, 0.42, t, size=19, bold=True, color=INK, spacing=1.1)
    add_text(s, x + 0.38, 3.38, cw - 0.76, 1.0, body, size=13, color=GREY, spacing=1.45)
    rect(s, x + 0.38, 4.46, cw - 0.76, 0.02, fill=LINE, radius=0)
    add_text(s, x + 0.38, 4.62, cw - 0.76, 0.95, eg, size=12, color=SAGE, spacing=1.4)
add_text(s, MARGIN, 6.06, 11.4, 0.4, "沟通的目标不是赢，是让彼此被理解。", size=16, bold=True, color=INK)
footer(s, 8)
notes(s, "三个动作都不难，难在忍住不说。特别强调「停三秒」：多数冲突不是意见不同，是速度太快。")

# =====================================================================
# 09 章节三
# =====================================================================
s = new_slide(OCHRE)
add_text(s, 7.55, 0.55, 5.6, 4.4, "03", size=250, bold=True, color="D3A25B",
         spacing=0.9, wrap=False)
add_text(s, MARGIN, 2.28, 5.4, 0.34, "第 三 部 分", size=13, color="F6E4C6", bold=True)
add_text(s, MARGIN, 2.66, 7.0, 0.9, "松弛", size=54, bold=True, color=CREAM, spacing=1.0)
add_text(s, MARGIN, 3.62, 7.2, 0.55, "氛围需要调侃", size=26, color="FAEBD1")
rect(s, MARGIN, 4.42, 1.0, 0.045, fill="EBCB9C", radius=0)
add_text(s, MARGIN, 4.76, 6.6, 0.9, "会笑的家，容得下不完美的人。",
         size=17, color="FDF3E1", spacing=1.5)
footer(s, 9, dark=True)
notes(s, "第三部分：松弛。家里最累的往往不是活多，而是每个人都怕出错。")

# =====================================================================
# 10 调侃的分寸
# =====================================================================
s = new_slide()
header(s, "三 · 松弛", "会开玩笑的家，容错率更高", accent=OCHRE)
add_text(s, MARGIN, 2.12, 5.15, 1.5,
         "调侃，是把「错误」翻译成「故事」的能力。它让紧张落地，也让家人不必时刻正确。",
         size=16.5, color=GREY, spacing=1.6)
add_text(s, MARGIN, 3.78, 5.15, 1.5,
         "但玩笑有边界：拿自己开场，拿事情逗趣，拿脸色收场。分寸感，才是松弛感的底座。",
         size=16.5, color=GREY, spacing=1.6)
rect(s, MARGIN, 5.42, 5.15, 0.92, fill="FAF0DE", radius=0.06)
add_text(s, MARGIN + 0.32, 5.58, 4.55, 0.6,
         "松弛感，是「我可以不完美」的安全感。", size=14, bold=True, color=OCHRE)

rows = [
    ("对事不对人", "笑那个打翻的汤，不笑端汤的人。"),
    ("先自嘲，再开别人", "把自己放进玩笑里，别人才敢放松。"),
    ("看脸色收场", "对方笑了才是玩笑，皱眉了就是冒犯。"),
]
rx = 6.55
for i, (t, body) in enumerate(rows):
    y = 2.16 + i * 1.42
    number_circle(s, rx, y + 0.02, 0.46, f"0{i+1}", OCHRE, size=11)
    add_text(s, rx + 0.66, y - 0.02, 5.0, 0.36, t, size=17, bold=True, color=INK, spacing=1.1)
    add_text(s, rx + 0.66, y + 0.38, 5.05, 0.55, body, size=13.5, color=GREY, spacing=1.4)
add_text(s, MARGIN, 6.55, 11.4, 0.35,
         "家里最珍贵的，不是没有矛盾，而是有矛盾也能笑出来。", size=13, color=OCHRE)
footer(s, 10)
notes(s, "调侃的三条边界，建议逐条念。提醒：亲密关系里的玩笑，永远以对方的感受为准，不以开玩笑者的意图为准。")

# =====================================================================
# 11 玩笑清单
# =====================================================================
s = new_slide()
header(s, "三 · 松弛", "今晚就能用的家庭玩笑", accent=OCHRE)
jokes = [
    ("家务抽签", "抽到「洗碗」的人，获得今晚点歌权。"),
    ("起个外号", "把坏习惯叫得可爱一点：“拖延小怪兽又上线了”。"),
    ("月底颁奖", "“最佳翻车奖”“最暖救场奖”，人人有份，不许落空。"),
    ("家庭暗号", "一句“电量不足”，全家自动降噪十分钟。"),
]
for i, (t, desc) in enumerate(jokes):
    y = 2.05 + i * 1.12
    add_text(s, MARGIN, y + 0.06, 0.8, 0.4, f"0{i+1}", size=15, bold=True, color=OCHRE_TINT)
    add_text(s, MARGIN + 0.72, y, 3.0, 0.45, t, size=19, bold=True, color=INK, spacing=1.1)
    add_text(s, MARGIN + 3.85, y + 0.05, 7.4, 0.45, desc, size=14, color=GREY, spacing=1.2)
    if i < len(jokes) - 1:
        rect(s, MARGIN, y + 0.94, CONTENT_W - 0.2, 0.012, fill=LINE, radius=0)
add_text(s, MARGIN, 6.5, 11.4, 0.35, "笑过之后，问题还在，但人已经靠近了。", size=13.5, bold=True, color=OCHRE)
footer(s, 11)
notes(s, "可以现场征集：你们家有没有只有自己人才懂的梗？梗就是家的暗号。")

# =====================================================================
# 12 收尾
# =====================================================================
s = new_slide()
rect(s, 9.5, 3.85, 5.6, 5.6, fill="F4E7DA", shape=MSO_SHAPE.OVAL)
rect(s, 11.05, 5.35, 3.4, 3.4, fill=TERRA_TINT, shape=MSO_SHAPE.OVAL)
add_text(s, 0, 1.2, SW, 0.4, "写 在 最 后", size=12.5, color=TERRA, bold=True, align=PP_ALIGN.CENTER)
add_text(s, 0, 1.82, SW, 0.9, "创  ·  畅  ·  乐", size=44, bold=True, color=INK,
         align=PP_ALIGN.CENTER, spacing=1.0)
rect(s, SW / 2 - 0.62, 2.9, 1.24, 0.045, fill=TERRA, radius=0)
lines = [
    ("关爱", "让家有创意", TERRA),
    ("倾听", "让家有顺畅", SAGE),
    ("调侃", "让家有松弛", OCHRE),
]
for i, (k, v, c) in enumerate(lines):
    y = 3.28 + i * 0.78
    add_text(s, 0, y, SW, 0.5,
             [{"runs": [(k, {"bold": True, "color": c}), ("，" + v, {"color": INK})]}],
             size=20, align=PP_ALIGN.CENTER, spacing=1.2)
add_text(s, 0, 5.82, SW, 0.55, "愿我们的家，好住，也好待。", size=22, bold=True,
         color=INK, align=PP_ALIGN.CENTER)
add_text(s, 0, 6.62, SW, 0.4, "谢 谢", size=12, color=LIGHTGREY, align=PP_ALIGN.CENTER)
notes(s, "收尾回到三个关键词，用一句话带走：愿我们的家，好住，也好待。")

out = "家庭生活创畅乐故事.pptx"
P.save(out)
print("saved:", out, "slides:", len(P.slides))
