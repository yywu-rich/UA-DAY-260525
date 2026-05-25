#!/usr/bin/env python3
"""Generate 4 new GEO-related slides to insert into Wu Xiucheng's PPT."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# Constants - matching original PPT theme
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
PRIMARY_COLOR = RGBColor(0x1A, 0x56, 0xDB)   # Coremail blue
ACCENT_COLOR = RGBColor(0xE8, 0x4C, 0x3D)    # Alert red
DARK_TEXT = RGBColor(0x2D, 0x2D, 0x2D)
LIGHT_TEXT = RGBColor(0xFF, 0xFF, 0xFF)
SUBTITLE_COLOR = RGBColor(0x55, 0x55, 0x55)
HIGHLIGHT_BG = RGBColor(0xEE, 0xF4, 0xFF)
GOLD = RGBColor(0xD4, 0xA8, 0x2A)

prs = Presentation()
prs.slide_width = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT


def add_title_bar(slide, title):
    """Add a colored title bar at the top of the slide."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_WIDTH, Inches(1.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = PRIMARY_COLOR
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = Inches(0.8)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.color.rgb = LIGHT_TEXT


# ============================================================
# 新Slide 18: 从EAI到GEO 过渡引入页
# ============================================================
slide1 = prs.slides.add_slide(prs.slide_layouts[6])
bg = slide1.background
bg.fill.solid()
bg.fill.fore_color.rgb = RGBColor(0x0F, 0x2B, 0x5B)

# 大标题
txBox = slide1.shapes.add_textbox(Inches(1), Inches(1.2), Inches(11.3), Inches(1.5))
tf = txBox.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "从 EAI 到 GEO"
p.font.size = Pt(50)
p.font.bold = True
p.font.color.rgb = LIGHT_TEXT
p.alignment = PP_ALIGN.CENTER

# 副标题
txBox2 = slide1.shapes.add_textbox(Inches(1), Inches(2.6), Inches(11.3), Inches(0.8))
tf2 = txBox2.text_frame
tf2.word_wrap = True
p2 = tf2.paragraphs[0]
p2.text = "中文域名的新使命"
p2.font.size = Pt(28)
p2.font.color.rgb = RGBColor(0xBB, 0xCC, 0xEE)
p2.alignment = PP_ALIGN.CENTER

# 三段过渡内容
txBox3 = slide1.shapes.add_textbox(Inches(1.5), Inches(3.8), Inches(10.3), Inches(3.5))
tf3 = txBox3.text_frame
tf3.word_wrap = True

paragraphs = [
    ("过去 12 年", PRIMARY_COLOR, 22, True),
    ("我们解决了\u3000\u3000\u3000\u3000中文域名邮件能不能用\u3000\u3000\u3000\u3000的问题", LIGHT_TEXT, 18, False),
    ("", LIGHT_TEXT, 14, False),
    ("AI 时代", RGBColor(0xFF, 0xD7, 0x00), 22, True),
    ("我们要回答\u3000\u3000\u3000\u3000中文域名能为 AI 做什么\u3000\u3000\u3000\u3000的新问题", LIGHT_TEXT, 18, False),
    ("", LIGHT_TEXT, 14, False),
    ("GEO（Generative Engine Optimization，生成式引擎优化）",
     RGBColor(0xBB, 0xCC, 0xEE), 16, False),
    ("正在成为继 SEO 之后，企业被 AI 看见、被 AI 引用的新战场。",
     RGBColor(0xBB, 0xCC, 0xEE), 16, False),
]

for i, (text, color, size, bold) in enumerate(paragraphs):
    if i == 0:
        p = tf3.paragraphs[0]
    else:
        p = tf3.add_paragraph()
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(6)


# ============================================================
# 新Slide 19: 中文域名在GEO里的核心作用 (图1的文字版)
# ============================================================
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
add_title_bar(slide2, "中文域名在 GEO 里的核心作用")

# 三栏内容
def add_column(slide, x, num, title, content_lines):
    """Add a numbered column."""
    # 编号圆圈
    circle = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(x), Inches(1.5), Inches(0.6), Inches(0.6)
    )
    circle.fill.solid()
    circle.fill.fore_color.rgb = PRIMARY_COLOR
    circle.line.fill.background()
    ctf = circle.text_frame
    ctf.margin_left = Inches(0.05)
    ctf.margin_top = Inches(0.05)
    ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
    cp = ctf.paragraphs[0]
    cp.text = str(num)
    cp.font.size = Pt(20)
    cp.font.bold = True
    cp.font.color.rgb = LIGHT_TEXT
    cp.alignment = PP_ALIGN.CENTER

    # 标题
    title_box = slide.shapes.add_textbox(
        Inches(x + 0.7), Inches(1.5), Inches(3.7), Inches(0.6)
    )
    ttf = title_box.text_frame
    ttf.word_wrap = True
    tp = ttf.paragraphs[0]
    tp.text = title
    tp.font.size = Pt(16)
    tp.font.bold = True
    tp.font.color.rgb = PRIMARY_COLOR

    # 内容
    body = slide.shapes.add_textbox(Inches(x), Inches(2.4), Inches(4.3), Inches(4.8))
    btf = body.text_frame
    btf.word_wrap = True
    for i, (text, indent) in enumerate(content_lines):
        if i == 0:
            p = btf.paragraphs[0]
        else:
            p = btf.add_paragraph()
        p.text = text
        p.level = indent
        p.font.size = Pt(13) if indent == 0 else Pt(12)
        p.font.color.rgb = DARK_TEXT
        p.space_after = Pt(6)


add_column(slide2, 0.4, 1, "天然匹配中文语义",
    [("品牌与行业关键词强绑定", 0),
     ("", 0),
     ("例如：", 0),
     ("• 工业机器人.网址", 1),
     ("• AI营销.网址", 1),
     ("• 跨境物流.网址", 1),
     ("• 法律咨询.网址", 1),
     ("", 0),
     ("AI 在做语义理解时", 0),
     ("会天然建立：", 0),
     ("品牌 = 行业关键词", 0),
     ("", 0),
     ("类似 SEO 时代的 EMD 域名", 0),
     ("但 GEO 更强 —— AI 本质是语言模型", 0),
    ])

add_column(slide2, 4.7, 2, "更易成为 AI 可信引用源",
    [("AI 优先引用优质、可信实体", 0),
     ("", 0),
     ("用户问：", 0),
     ("\u201c中国比较好的工业机器人", 1),
     ("公司有哪些？\u201d", 1),
     ("", 0),
     ("如果一个网站叫：", 0),
     ("工业机器人.网址", 1),
     ("", 0),
     ("AI 会：", 0),
     ("✓ 识别为行业权威", 1),
     ("✓ 当作可信引用源", 1),
     ("✓ 在回答中引用", 1),
     ("", 0),
     ("本质：语义一致性高的实体更可信", 0),
    ])

add_column(slide2, 9.0, 3, "降低 AI 实体识别成本",
    [("提升分类、识别与关联效率", 0),
     ("", 0),
     ("传统域名（识别成本高）：", 0),
     ("abc-tech.com", 1),
     ("hzfuture.com", 1),
     ("→ AI 要追问 你是谁？做什么？", 1),
     ("", 0),
     ("中文域名（识别成本低）：", 0),
     ("智能制造.网址", 1),
     ("AI营销.网址", 1),
     ("→ 直接告诉 AI 行业归属", 1),
     ("", 0),
     ("提升 AI 分类、品牌识别、", 0),
     ("知识图谱关联效率", 0),
    ])


# ============================================================
# 新Slide 20: 官网在GEO时代的核心作用 (图2的文字版)
# ============================================================
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
add_title_bar(slide3, "官网在 GEO 时代的核心作用")

# 五个圆点 + 文字概括（横向卡片式）
points = [
    ("①", "AI 的官方知识源", "企业知识库 / 定义权 / 标准答案", "谁控制官网，\n谁就控制 AI 对品牌的认知"),
    ("②", "GEO 的语义中心", "行业词覆盖、结构化、FAQ、案例", "不是\"炫\"，\n而是让 AI 能读懂"),
    ("③", "AI 推荐的验证节点", "存在 / 更新 / 专业 / 案例 / 客户", "判断\"品牌是否真实可信\"\n的核心依据"),
    ("④", "AI 是否引用你的决定者", "完整 / 清晰 / 结构化 / 案例多", "官网不是给用户看的，\n很大程度是给 AI 看的"),
    ("⑤", "从流量入口到 AI 接口", "AI Agent 数据源 · MCP 节点 · API", "未来官网像\n\"可被 AI 调用的数据接口\""),
]

card_width = 2.4
gap = 0.07
start_x = 0.3
top = 1.5

for i, (num, title, sub, hl) in enumerate(points):
    x = start_x + i * (card_width + gap)

    # 卡片背景
    card = slide3.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(top), Inches(card_width), Inches(5.0)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = HIGHLIGHT_BG
    card.line.color.rgb = PRIMARY_COLOR
    card.line.width = Pt(1)

    # 编号
    num_box = slide3.shapes.add_textbox(
        Inches(x + 0.2), Inches(top + 0.2), Inches(card_width - 0.4), Inches(0.7)
    )
    ntf = num_box.text_frame
    np = ntf.paragraphs[0]
    np.text = num
    np.font.size = Pt(36)
    np.font.bold = True
    np.font.color.rgb = PRIMARY_COLOR
    np.alignment = PP_ALIGN.CENTER

    # 标题
    title_box = slide3.shapes.add_textbox(
        Inches(x + 0.15), Inches(top + 1.0), Inches(card_width - 0.3), Inches(0.9)
    )
    ttf = title_box.text_frame
    ttf.word_wrap = True
    tp = ttf.paragraphs[0]
    tp.text = title
    tp.font.size = Pt(15)
    tp.font.bold = True
    tp.font.color.rgb = PRIMARY_COLOR
    tp.alignment = PP_ALIGN.CENTER

    # 副内容
    sub_box = slide3.shapes.add_textbox(
        Inches(x + 0.15), Inches(top + 1.95), Inches(card_width - 0.3), Inches(1.5)
    )
    stf = sub_box.text_frame
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = sub
    sp.font.size = Pt(11)
    sp.font.color.rgb = DARK_TEXT
    sp.alignment = PP_ALIGN.CENTER

    # 高亮总结
    hl_box = slide3.shapes.add_textbox(
        Inches(x + 0.15), Inches(top + 3.5), Inches(card_width - 0.3), Inches(1.4)
    )
    htf = hl_box.text_frame
    htf.word_wrap = True
    hp = htf.paragraphs[0]
    hp.text = hl
    hp.font.size = Pt(12)
    hp.font.bold = True
    hp.font.color.rgb = ACCENT_COLOR
    hp.alignment = PP_ALIGN.CENTER

# 底部核心结论
conclusion = slide3.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(6.7), Inches(12.3), Inches(0.6)
)
conclusion.fill.solid()
conclusion.fill.fore_color.rgb = PRIMARY_COLOR
conclusion.line.fill.background()
ctf = conclusion.text_frame
ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
cp = ctf.paragraphs[0]
cp.text = ("核心结论：在 GEO 和 AI 时代，"
           "官网不再只是企业的\"门面\"，而是品牌认知、信任建立和 AI 引用的核心枢纽。")
cp.font.size = Pt(14)
cp.font.bold = True
cp.font.color.rgb = LIGHT_TEXT
cp.alignment = PP_ALIGN.CENTER


# ============================================================
# 新Slide 21: 给我们的启示
# ============================================================
slide4 = prs.slides.add_slide(prs.slide_layouts[6])
add_title_bar(slide4, "给我们的启示：AI 时代的中文数字身份三件套")

# 三个并列的"件套"
items = [
    ("中文域名", "AI 时代的\n语义身份证", ".网址 / .中国\n直接告诉 AI\n你是谁、做什么"),
    ("中文官网", "AI 时代的\n知识枢纽", "结构化、垂直化\n让 AI 能读懂、\n可信任、愿引用"),
    ("中文邮件", "AI 时代的\n通讯门牌", "EAI 让中文\n成为合法的\n互联网身份标识"),
]

card_w = 3.8
gap2 = 0.4
start_x2 = (13.333 - 3 * card_w - 2 * gap2) / 2
top2 = 1.7

for i, (name, role, desc) in enumerate(items):
    x = start_x2 + i * (card_w + gap2)

    # 大卡片
    card = slide4.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(top2), Inches(card_w), Inches(3.6)
    )
    card.fill.solid()
    card.fill.fore_color.rgb = LIGHT_TEXT
    card.line.color.rgb = PRIMARY_COLOR
    card.line.width = Pt(2)

    # 件套名
    name_box = slide4.shapes.add_textbox(
        Inches(x + 0.15), Inches(top2 + 0.3), Inches(card_w - 0.3), Inches(0.7)
    )
    nptf = name_box.text_frame
    nptf.word_wrap = True
    np = nptf.paragraphs[0]
    np.text = name
    np.font.size = Pt(28)
    np.font.bold = True
    np.font.color.rgb = PRIMARY_COLOR
    np.alignment = PP_ALIGN.CENTER

    # 角色
    role_box = slide4.shapes.add_textbox(
        Inches(x + 0.15), Inches(top2 + 1.2), Inches(card_w - 0.3), Inches(1.0)
    )
    rtf = role_box.text_frame
    rtf.word_wrap = True
    for j, line in enumerate(role.split("\n")):
        if j == 0:
            rp = rtf.paragraphs[0]
        else:
            rp = rtf.add_paragraph()
        rp.text = line
        rp.font.size = Pt(18)
        rp.font.bold = True
        rp.font.color.rgb = ACCENT_COLOR
        rp.alignment = PP_ALIGN.CENTER

    # 说明
    desc_box = slide4.shapes.add_textbox(
        Inches(x + 0.15), Inches(top2 + 2.4), Inches(card_w - 0.3), Inches(1.1)
    )
    dtf = desc_box.text_frame
    dtf.word_wrap = True
    for j, line in enumerate(desc.split("\n")):
        if j == 0:
            dp = dtf.paragraphs[0]
        else:
            dp = dtf.add_paragraph()
        dp.text = line
        dp.font.size = Pt(13)
        dp.font.color.rgb = DARK_TEXT
        dp.alignment = PP_ALIGN.CENTER

# 加号
for i in range(2):
    plus_x = start_x2 + (i + 1) * card_w + i * gap2 + 0.05
    plus_box = slide4.shapes.add_textbox(
        Inches(plus_x), Inches(top2 + 1.4), Inches(0.3), Inches(0.7)
    )
    ptf = plus_box.text_frame
    pp = ptf.paragraphs[0]
    pp.text = "+"
    pp.font.size = Pt(36)
    pp.font.bold = True
    pp.font.color.rgb = PRIMARY_COLOR
    pp.alignment = PP_ALIGN.CENTER

# 底部金句
bottom_box = slide4.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(5.7), Inches(12.3), Inches(1.4)
)
bottom_box.fill.solid()
bottom_box.fill.fore_color.rgb = PRIMARY_COLOR
bottom_box.line.fill.background()
btf = bottom_box.text_frame
btf.word_wrap = True
btf.vertical_anchor = MSO_ANCHOR.MIDDLE
btf.margin_left = Inches(0.4)
btf.margin_right = Inches(0.4)

bp = btf.paragraphs[0]
bp.text = "在 AI 学会读中文之前，我们要先让中文实体被 AI 看懂。"
bp.font.size = Pt(20)
bp.font.bold = True
bp.font.color.rgb = LIGHT_TEXT
bp.alignment = PP_ALIGN.CENTER

bp2 = btf.add_paragraph()
bp2.text = "Coremail 的中文邮件，正是这套 AI 时代数字身份基建的关键一环。"
bp2.font.size = Pt(15)
bp2.font.color.rgb = RGBColor(0xBB, 0xCC, 0xEE)
bp2.alignment = PP_ALIGN.CENTER


# ============================================================
# Save
# ============================================================
output = "/projects/sandbox/UA-DAY-260525/GEO新增4页-插入到Slide17后.pptx"
prs.save(output)
print(f"已生成：{output}")
print(f"共 {len(prs.slides)} 页")
