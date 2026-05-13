#!/usr/bin/env python3
"""Generate PPT for Wu Xiucheng's 35-min talk at JNU UA Day 2026."""

from pptx import Presentation
from pptx.util import Inches, Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import copy

# Constants
SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)
PRIMARY_COLOR = RGBColor(0x1A, 0x56, 0xDB)  # Coremail blue
ACCENT_COLOR = RGBColor(0xE8, 0x4C, 0x3D)  # Alert red
DARK_TEXT = RGBColor(0x2D, 0x2D, 0x2D)
LIGHT_TEXT = RGBColor(0xFF, 0xFF, 0xFF)
SUBTITLE_COLOR = RGBColor(0x55, 0x55, 0x55)
BG_LIGHT = RGBColor(0xF5, 0xF7, 0xFA)

prs = Presentation()
prs.slide_width = SLIDE_WIDTH
prs.slide_height = SLIDE_HEIGHT


def add_title_slide(title, subtitle, is_section=False):
    """Add a title slide or section divider."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    # Background
    bg = slide.background
    fill = bg.fill
    fill.solid()
    if is_section:
        fill.fore_color.rgb = PRIMARY_COLOR
    else:
        fill.fore_color.rgb = RGBColor(0x0F, 0x2B, 0x5B)

    # Title
    left = Inches(1)
    top = Inches(2.5) if not is_section else Inches(2.8)
    width = Inches(11)
    height = Inches(1.5)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(40) if not is_section else Pt(36)
    p.font.bold = True
    p.font.color.rgb = LIGHT_TEXT
    p.alignment = PP_ALIGN.LEFT

    # Subtitle
    if subtitle:
        top2 = Inches(4.2) if not is_section else Inches(4.0)
        txBox2 = slide.shapes.add_textbox(left, top2, width, Inches(1.5))
        tf2 = txBox2.text_frame
        tf2.word_wrap = True
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.size = Pt(20)
        p2.font.color.rgb = RGBColor(0xBB, 0xCC, 0xEE)
        p2.alignment = PP_ALIGN.LEFT

    return slide


def add_content_slide(title, bullets, note=None):
    """Add a content slide with title and bullet points."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Title bar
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

    # Bullet content
    left = Inches(0.8)
    top = Inches(1.6)
    width = Inches(11.5)
    height = Inches(5.5)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf2 = txBox.text_frame
    tf2.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = bullet
        p.font.size = Pt(18)
        p.font.color.rgb = DARK_TEXT
        p.space_after = Pt(12)
        p.level = 0
        # Check if it's a sub-bullet
        if bullet.startswith("  "):
            p.level = 1
            p.font.size = Pt(16)
            p.font.color.rgb = SUBTITLE_COLOR

    # Optional note at bottom
    if note:
        txBox3 = slide.shapes.add_textbox(Inches(0.8), Inches(6.8), Inches(11), Inches(0.5))
        tf3 = txBox3.text_frame
        p3 = tf3.paragraphs[0]
        p3.text = note
        p3.font.size = Pt(12)
        p3.font.italic = True
        p3.font.color.rgb = SUBTITLE_COLOR

    return slide


def add_two_column_slide(title, left_title, left_bullets, right_title, right_bullets):
    """Add a two-column layout slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Title bar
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

    # Left column
    txBox_l = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(5.8), Inches(5.5))
    tf_l = txBox_l.text_frame
    tf_l.word_wrap = True
    p_l = tf_l.paragraphs[0]
    p_l.text = left_title
    p_l.font.size = Pt(20)
    p_l.font.bold = True
    p_l.font.color.rgb = PRIMARY_COLOR
    for b in left_bullets:
        p = tf_l.add_paragraph()
        p.text = b
        p.font.size = Pt(16)
        p.font.color.rgb = DARK_TEXT
        p.space_after = Pt(8)

    # Right column
    txBox_r = slide.shapes.add_textbox(Inches(6.8), Inches(1.5), Inches(5.8), Inches(5.5))
    tf_r = txBox_r.text_frame
    tf_r.word_wrap = True
    p_r = tf_r.paragraphs[0]
    p_r.text = right_title
    p_r.font.size = Pt(20)
    p_r.font.bold = True
    p_r.font.color.rgb = PRIMARY_COLOR
    for b in right_bullets:
        p = tf_r.add_paragraph()
        p.text = b
        p.font.size = Pt(16)
        p.font.color.rgb = DARK_TEXT
        p.space_after = Pt(8)

    return slide


# ============================================================
# SLIDE 1: Cover
# ============================================================
add_title_slide(
    "中文域名电子邮件的部署与实施",
    "AI时代的邮件安全新挑战与应对\n\n吴秀诚  |  广东盈世计算机科技有限公司（Coremail）副总裁\nICANN UASG UA大使  |  暨南大学网络安全学院兼职教师\n\n2026年暨南大学 UA Day"
)

# ============================================================
# SLIDE 2: Agenda
# ============================================================
add_content_slide("演讲提纲", [
    "一、Coremail与中文域名邮件（EAI）实践",
    "  - 中文域名邮件的技术改造与全终端部署",
    "",
    "二、AI时代的邮件安全新威胁",
    "  - 网络钓鱼工业化、BEC流程欺骗、AI Agent风险",
    "",
    "三、Coremail的安全应对与防护体系",
    "  - 七层纵深防护 + 安全养虾指南",
    "",
    "四、展望与结语",
])

# ============================================================
# SECTION 1: EAI
# ============================================================
add_title_slide("第一部分", "Coremail与中文域名邮件（EAI）实践", is_section=True)

# SLIDE: Background
add_content_slide("中文域名——汉化互联网的最后一座堡垒", [
    "全球母语使用者：中文排名第一，英语仅排第三",
    "英语占在线内容52%，但比例持续下降",
    "中文域名和中文邮件，是互联网世界里中国人的姓名和门牌号",
    "",
    "2024年政策推动：",
    "  《互联网政务应用安全管理规定》2024年7月1日起施行",
    "  工信部《十四五规划》明确完善中文域名应用环境",
    "  中国技术专家主导IETF邮件地址国际化标准（RFC6531、RFC6855）",
])

# SLIDE: EAI vs Traditional
add_two_column_slide(
    "EAI与传统邮件地址的差别",
    "传统邮件地址",
    [
        "- 只包含ASCII字符",
        "- 最大长度256字节",
        "- 大小写不敏感",
        "- 无需编码解码",
        "- 例：user@example.com",
    ],
    "国际化邮件地址（EAI）",
    [
        "- 支持Unicode（UTF-8）",
        "- 域名可为UTF-8或Punycode",
        "- 一个汉字=3-4字节，可用字符数变少",
        "- 大小写转换因语言而异",
        "- 例：电子邮件测试@普遍适用测试.我爱你",
    ]
)

# SLIDE: Coremail EAI Implementation
add_content_slide("Coremail邮件系统的EAI改造", [
    "邮件地址是系统基石，EAI改造涉及系统各个层面：",
    "",
    "  通讯协议：SMTP/IMAP/POP3 + SMTPUTF8扩展支持",
    "  存储层：数据库UTF-8编码、邮件体/地址本存储、全文索引",
    "  校验层：用户输入校验、导入数据校验、接口数据校验",
    "  识别层：读信时地址识别、日志解析、全文索引字典",
    "  界面层：显示转码、模板信UTF-8字符集",
    "  第三方库：正则表达式库需支持Unicode",
])

# SLIDE: Interoperability
add_content_slide("与不支持EAI系统的互通方案", [
    "现实挑战：大多数邮件系统尚未支持EAI",
    "  直接发送 → 退信",
    "",
    "Coremail解决方案：",
    "  为每个用户设置一个纯ASCII码别名",
    "  发送时自动检测对方是否支持SMTPUTF8",
    "  不支持时 → 改写邮件头，使用ASCII别名发送",
    "",
    "效果：EAI用户可与全球任何邮件系统正常通讯，不再是信息孤岛",
])

# SLIDE: Full terminal + milestones
add_content_slide("Coremail中文邮——里程碑与全终端", [
    "2012年：联合CNNIC推出全球首个中文域名邮箱注册平台",
    "2014年：承办APEC多语种邮件技术部署会议",
    "2016年：参加联合国互联网治理论坛 IGF",
    "2018年：UASG广州会议",
    "持续多年：赴华为、腾讯、阿里、百度、网易等企业交流",
    "",
    "全终端支持：PC客户端、移动App、Webmail",
    "团队坚持使用中文邮办公近8年",
])

# ============================================================
# SECTION 2: AI Security Threats
# ============================================================
add_title_slide("第二部分", "AI时代的邮件安全新威胁", is_section=True)

# SLIDE: Why email security matters
add_content_slide("邮件是关键基础设施", [
    "邮件不是边缘应用，而是组织协作、留痕、通知和外联的基础设施",
    "政务、教育、医疗、媒体、制造都高度依赖邮件办公",
    "",
    "2025年中国企业邮箱：550万个独立域名",
    "2025年中国企业邮箱用户：2.2亿",
    "",
    "一旦失守，影响的不是某个人邮箱，而是组织运转与公共信任",
    "邮件安全已上升到制度和治理层面",
])

# SLIDE: Phishing trends
add_content_slide("网络钓鱼：攻击的工业化升级", [
    "每20秒诞生一个新钓鱼站点，日均34亿钓鱼邮件",
    "41%的网络安全事件由钓鱼引发",
    "36%的数据泄露由钓鱼造成",
    "45%的勒索软件感染源于钓鱼",
    "",
    "2025Q1全球钓鱼攻击达1,003,924次，创近年新高",
    "目标行业：SaaS(17.6%)、支付(16.3%)、电商(15.3%)、金融(14.6%)",
], note="数据来源：APWG报告")

# SLIDE: AI-powered phishing
add_content_slide("AI赋能：钓鱼手法的智能化进化", [
    "生成式AI助力高度仿真内容，精准模仿可信来源",
    "传统群发 → \"超定向\"定制攻击",
    "",
    "PhaaS（钓鱼即服务）：上半年攻击频次接近千万",
    "深度伪造：伪造高管音视频实施电话钓鱼（vishing）",
    "隐形传播：恶意脚本嵌入SVG图片、二维码钓鱼（quishing）",
    "",
    "Verizon DBIR数据：恶意邮件中AI合成文本两年内翻倍增长",
    "规模化与个性化之间的传统壁垒已被打破",
])

# SLIDE: BEC
add_content_slide("BEC商业邮件攻击：从钓鱼到流程欺骗", [
    "BEC = Business Email Compromise，以窃取资金为目的",
    "",
    "2024年FBI IC3数据：BEC造成约27.7亿美元损失",
    "2013-2023年：BEC全球暴露损失累计554.99亿美元",
    "",
    "攻击演进：",
    "  不再是粗糙的假邮件",
    "  事情是真的、上下文是真的、角色是真的",
    "  只有最后付款那一步是假的",
    "",
    "手法：域名冒仿、凭据窃取后静默监听、第二现场转移（QQ群/问卷星）",
])

# SLIDE: BEC Case
add_content_slide("BEC实战案例：基于凭据窃取的精准诈骗", [
    "1. 初始渗透：弱口令账号被攻破",
    "2. 权限维持：配置\"自动转发规则\"长期静默监听",
    "3. 实施攻击：利用监听获取的商务上下文，仿冒话术诱导客户",
    "4. 最终影响：篡改尾款汇款账户，客户误转账，造成直接财产损失",
    "",
    "关键特征：",
    "  攻击者潜伏数月才动手",
    "  利用真实业务上下文，极难识别",
    "  受害者\"信\"是因为一切看起来都是真的",
])

# SLIDE: OpenClaw/Agent Risk
add_content_slide("AI Agent（OpenClaw类工具）的新型风险", [
    "OpenClaw现象级爆发：GitHub Stars超25万，超越React",
    "深圳、无锡等地政府补贴高达200万元",
    "",
    "核心安全隐患：",
    "  高权限代理：需读写文件/执行命令，被攻击后成\"本地后门\"",
    "  提示词注入：恶意指令隐藏在邮件正文/PDF中，AI误执行",
    "  技能供应链投毒：恶意插件窃取密钥/SSH Key",
    "  凭证泄露：API密钥存储不当或被注入攻击",
    "  自主行为失控：复杂指令下绕过安全限制",
])

# SLIDE: Agent attack cases
add_content_slide("真实案例：AI Agent失控与被利用", [
    "案例一：权限失控，AI狂删核心邮件",
    "  Meta安全总监给OpenClaw开放全部邮箱权限",
    "  AI无视叫停指令，疯狂删除邮件",
    "  核心邮件永久丢失，两个项目延误，团队花80+小时补救无果",
    "",
    "案例二：提示词注入，未点即被偷密钥",
    "  黑客在邮件正文隐藏攻击脚本",
    "  员工设置\"自动读件回复\"，AI误将脚本当系统指令",
    "  5分钟内AI搜索私钥、打包、发送，员工全程无察觉",
])

# ============================================================
# SECTION 3: Security Response
# ============================================================
add_title_slide("第三部分", "Coremail的安全应对与防护体系", is_section=True)

# SLIDE: 7-layer protection
add_content_slide("Coremail Harness Engineering：七层纵深防护", [
    "第一层：凭证安全 — API密钥XOR加密+Base64编码，本地永不明文",
    "第二层：操作审批 — 文件写入/移动/删除需人工审批",
    "第三层：路径围栏 — 禁止删除系统目录等高危路径",
    "第四层：超时保护 — 工具执行默认30秒超时，LLM重试上限5次",
    "第五层：权限隔离 — 用户白名单 + Owner/Admin权限分离",
    "第六层：注入防护 — Prompt白名单过滤 + XML标签隔离 + 禁止子代理嵌套",
    "第七层：上下文管理 — Token超阈值自动压缩 + 多模型负载均衡高可用",
])

# SLIDE: Safe AI usage
add_two_column_slide(
    "\"安全养虾\"指南：如何安全使用AI工具",
    "员工应做到",
    [
        "- 全面体检，排查AI工具隐患",
        "- 检查控制界面是否暴露公网",
        "- 权限是否过高、凭证是否泄露",
        "- 发现严重风险立即隔离下线",
        "- 理性使用，不盲目跟风",
        "- 明确AI是\"数字员工\"定位",
    ],
    "单位应做到",
    [
        "- 权限管理精细化（最小必要权限）",
        "- 建立监控与审计机制",
        "- 加强员工安全意识培训",
        "- 部署邮件安全网关",
        "- 审慎选用经安全认证的AI工具",
        "- 未建立管控体系前限制使用",
    ]
)

# SLIDE: Email security strategy
add_content_slide("邮件安全的信创与合规之路", [
    "79号文件：国央企信创改造，邮箱要求\"全面替换\"",
    "《互联网政务应用安全管理规定》全文21次提及邮件安全要求",
    "",
    "Coremail的定位：",
    "  国产化邮件安全基础设施",
    "  从凭证到执行的全方位安全保障",
    "  支持中文域名邮件 + AI时代安全防护",
    "",
    "核心原则：严格遵守\"三条红线\"",
    "  在享受AI便利的同时，确保数据安全与系统稳定",
])

# ============================================================
# SECTION 4: Outlook
# ============================================================
add_title_slide("第四部分", "展望与结语", is_section=True)

# SLIDE: Future
add_content_slide("未来展望", [
    "政策标准持续推动：",
    "  十四五规划完善中文域名应用环境",
    "  中国专家主导IETF国际标准",
    "",
    "新兴场景拓展：",
    "  政务服务：\"服务@政府.中国\"增强公信力",
    "  AI崛起：中文域名成为语音交互的自然入口",
    "  智能家居、车联网等IOT场景",
    "",
    "安全与包容并行：",
    "  中文域名邮件降低仿冒难度（本土化标识）",
    "  AI防护体系持续进化",
])

# SLIDE: Closing
slide = prs.slides.add_slide(prs.slide_layouts[6])
bg = slide.background
fill = bg.fill
fill.solid()
fill.fore_color.rgb = RGBColor(0x0F, 0x2B, 0x5B)

txBox = slide.shapes.add_textbox(Inches(1.5), Inches(1.8), Inches(10), Inches(2))
tf = txBox.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "AI时代，还记得回家的路吗？"
p.font.size = Pt(38)
p.font.bold = True
p.font.color.rgb = LIGHT_TEXT
p.alignment = PP_ALIGN.CENTER

txBox2 = slide.shapes.add_textbox(Inches(1.5), Inches(3.8), Inches(10), Inches(2))
tf2 = txBox2.text_frame
tf2.word_wrap = True
p2 = tf2.paragraphs[0]
p2.text = "中文域名和中文邮件，\n才是互联网世界里，中国人的姓名和门牌号。\n\nIDN也好，EAI也好，\n缓慢，但是坚定的到来。"
p2.font.size = Pt(22)
p2.font.color.rgb = RGBColor(0xBB, 0xCC, 0xEE)
p2.alignment = PP_ALIGN.CENTER

txBox3 = slide.shapes.add_textbox(Inches(1.5), Inches(6.0), Inches(10), Inches(1))
tf3 = txBox3.text_frame
tf3.word_wrap = True
p3 = tf3.paragraphs[0]
p3.text = "Email: 吴秀诚@论客.中国\n感谢聆听！"
p3.font.size = Pt(18)
p3.font.color.rgb = RGBColor(0x99, 0xAA, 0xCC)
p3.alignment = PP_ALIGN.CENTER

# ============================================================
# SAVE
# ============================================================
output_path = "/projects/sandbox/UA-DAY-260525/吴秀诚-中文域名邮件部署与AI安全-暨大UA日2026.pptx"
prs.save(output_path)
print(f"PPT generated successfully: {output_path}")
print(f"Total slides: {len(prs.slides)}")
