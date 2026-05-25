# -*- coding: utf-8 -*-
"""
Comprehensive PPTX fix:
1. Global font → 微软雅黑
2. Fix Slide 11 (pain points) - restructure into 5 visual cards
3. Fix Slide 17 (AI layers) - fix overflow, improve layout
4. Fix Slide 21 (team) - fix overlapping bug, add divider
5. Add borders, dividers, decorative elements throughout
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
import copy, os

SRC = 'AI+养老政府监管-优化版-v2.pptx'
DST = 'AI+养老政府监管-优化版-v3.pptx'

prs = Presentation(SRC)

# ================================================================
# COLORS
# ================================================================
DARK_BLUE   = RGBColor(0x1A, 0x47, 0x8A)
ACCENT_BLUE = RGBColor(0x2B, 0x6C, 0xB3)
LIGHT_BLUE  = RGBColor(0x3D, 0x8E, 0xD5)
DARK_GRAY   = RGBColor(0x33, 0x33, 0x33)
MED_GRAY    = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY  = RGBColor(0x99, 0x99, 0x99)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
BG_LIGHT    = RGBColor(0xF2, 0xF6, 0xFA)
BG_CARD     = RGBColor(0xF8, 0xFA, 0xFD)
GREEN_ACC   = RGBColor(0x27, 0xAE, 0x60)
ORANGE_ACC  = RGBColor(0xE6, 0x7E, 0x22)
RED_ACC     = RGBColor(0xC0, 0x39, 0x2B)
BORDER_CLR  = RGBColor(0xD0, 0xDD, 0xEE)
CARD_BORDER = RGBColor(0xE0, 0xE8, 0xF2)

FONT = '微软雅黑'

# ================================================================
# UTILITIES
# ================================================================

def clear_slide(slide):
    for shape in list(slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)

def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color=DARK_GRAY, alignment=PP_ALIGN.LEFT,
                font_name=FONT):
    txBox = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return tf

def add_para(tf, text, font_size=14, bold=False, color=DARK_GRAY,
             alignment=PP_ALIGN.LEFT, space_before=3, space_after=2):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = FONT
    p.alignment = alignment
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    return p

def add_rect(slide, left, top, width, height, fill_color=None, border_color=None, border_width=1):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_width)
    else:
        shape.line.fill.background()
    return shape

def add_accent_bar(slide, left, top, width, height, color=ACCENT_BLUE):
    shape = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_rounded_card(slide, left, top, width, height, fill=BG_CARD, border=CARD_BORDER):
    shape = slide.shapes.add_shape(
        5,  # MSO_SHAPE.ROUNDED_RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = border
    shape.line.width = Pt(1)
    return shape

def set_font_on_shape(shape, font_name=FONT):
    """Recursively set font on all text in a shape."""
    if shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                run.font.name = font_name
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.name = font_name

# ================================================================
# STEP 1: GLOBAL FONT FIX - Set all text to 微软雅黑
# ================================================================
print("Step 1: Setting all fonts to 微软雅黑...")
for slide in prs.slides:
    for shape in slide.shapes:
        set_font_on_shape(shape)

# ================================================================
# STEP 2: FIX SLIDE 11 - Pain Points - Restructure into 5 cards
# ================================================================
print("Step 2: Fixing Slide 11 (Pain Points)...")
slide11 = prs.slides[10]
clear_slide(slide11)

# Background
add_rect(slide11, 0, 0, 10, 7.5, fill_color=WHITE)

# Top accent bar
add_accent_bar(slide11, 0, 0, 10, 0.06, RED_ACC)

# Title
add_textbox(slide11, 0.5, 0.15, 9, 0.55, '政府养老监管面临的五大痛点', font_size=24, bold=True, color=DARK_BLUE)
add_textbox(slide11, 0.5, 0.65, 9, 0.25, '政府视角：信息化手段缺失导致的监管困境', font_size=11, color=MED_GRAY)

# 5 pain point cards in a 3+2 grid layout
pain_points = [
    ('❶ 监管对象"散"', RED_ACC,
     '养老机构、社区站点、居家服务、旅居养老……业态多元、分布城乡。',
     '民政部门缺乏统一的信息化监管抓手，难以实时掌握各类养老服务主体的运营实况。'),
    ('❷ 数据采集"难"', RED_ACC,
     '老年人信息碎片化存储，公安/人社/卫健/医保数据不互通。',
     '基层仍大量依赖手工报表，"上面要数据、下面编数据"普遍存在。'),
    ('❸ 资金监管"弱"', RED_ACC,
     '高龄津贴、服务补贴、建设补贴发放缺乏精准核验手段。',
     '"死人领补贴""虚报服务量"难以根除，民政部明确要求强化"信息系统技防优势"。'),
    ('❹ 服务质量"无标尺"', RED_ACC,
     '缺乏统一的服务质量评价体系和实时监测手段，欺老虐老难以及时发现。',
     '投诉处理效率低，满意度回访流于形式。'),
    ('❺ 决策支撑"空"', RED_ACC,
     '养老服务资源配置依赖经验判断，缺乏数据化可视化决策工具。',
     '哪些区域缺床位、哪些人群需重点保障、补贴是否用在刀刃上——亟需数据来回答。'),
]

positions = [
    (0.4, 1.05, 2.85, 2.7),   # top-left
    (3.55, 1.05, 2.85, 2.7),  # top-center
    (6.7, 1.05, 2.85, 2.7),   # top-right
    (0.4, 4.0, 2.85, 2.7),    # bottom-left
    (3.55, 4.0, 2.85, 2.7),   # bottom-center
]

# Placeholder for 6th position (bottom-right) - summary card
for i, (title, color, desc1, desc2) in enumerate(pain_points):
    x, y, w, h = positions[i]
    # Card background
    add_rounded_card(slide11, x, y, w, h, fill=BG_CARD, border=CARD_BORDER)
    # Left color accent
    add_accent_bar(slide11, x + 0.05, y + 0.15, 0.04, h - 0.35, color)
    # Title
    add_textbox(slide11, x + 0.18, y + 0.12, w - 0.3, 0.35, title, font_size=14, bold=True, color=color)
    # Description lines
    add_textbox(slide11, x + 0.18, y + 0.55, w - 0.3, 0.7, desc1, font_size=10, color=DARK_GRAY)
    add_textbox(slide11, x + 0.18, y + 1.2, w - 0.3, 0.9, desc2, font_size=10, color=MED_GRAY)

# Bottom-right: summary image/icon area
x, y, w, h = 6.7, 4.0, 2.85, 2.7
add_rounded_card(slide11, x, y, w, h, fill=RGBColor(0xFD, 0xF2, 0xF2), border=RGBColor(0xF5, 0xCD, 0xCD))
add_textbox(slide11, x + 0.15, y + 0.4, w - 0.3, 0.4, '⚠', font_size=36, color=RED_ACC, alignment=PP_ALIGN.CENTER)
add_textbox(slide11, x + 0.15, y + 0.9, w - 0.3, 0.5, '五大痛点导致', font_size=14, bold=True, color=RED_ACC, alignment=PP_ALIGN.CENTER)
add_textbox(slide11, x + 0.15, y + 1.4, w - 0.3, 0.8, '监管效能低下\n服务资源错配\n财政资金风险', font_size=12, color=DARK_GRAY, alignment=PP_ALIGN.CENTER)

# Bottom bar
add_accent_bar(slide11, 0.5, 6.95, 9, 0.02, CARD_BORDER)

print("  Slide 11: 5 pain point cards created")

# ================================================================
# STEP 3: FIX SLIDE 17 - AI Layered Analysis
# ================================================================
print("Step 3: Fixing Slide 17 (AI Layers)...")
slide17 = prs.slides[16]
clear_slide(slide17)

# Background
add_rect(slide17, 0, 0, 10, 7.5, fill_color=WHITE)
add_accent_bar(slide17, 0, 0, 10, 0.06, ACCENT_BLUE)

# Title
add_textbox(slide17, 0.5, 0.12, 9, 0.5, 'AI赋能智慧养老：技术分层与落地挑战', font_size=22, bold=True, color=DARK_BLUE)
add_textbox(slide17, 0.5, 0.58, 9, 0.25, '民政部2026年1月：广泛应用AI大模型、人形机器人、脑机接口等前沿技术  |  关键认知：技术 ≠ 落地', font_size=10, color=MED_GRAY)

# ---- LEFT COLUMN: 3 layers ----
left_x = 0.4
col_w = 5.2

# Layer 1: Data (Easy)
y1 = 0.95
add_rounded_card(slide17, left_x, y1, col_w, 1.75, fill=RGBColor(0xF0, 0xFA, 0xF2), border=RGBColor(0xC8, 0xE6, 0xC9))
add_accent_bar(slide17, left_x + 0.05, y1 + 0.1, 0.05, 1.55, GREEN_ACC)
add_textbox(slide17, left_x + 0.2, y1 + 0.08, col_w - 0.4, 0.3, '▌数据层  ● 较易实现  ⏱ 3-6个月', font_size=14, bold=True, color=GREEN_ACC)
tf = add_textbox(slide17, left_x + 0.3, y1 + 0.45, col_w - 0.6, 1.1, '', font_size=10)
tf.paragraphs[0].text = 'AI可快速完成：多源数据自动接入与清洗融合、老年人能力评估智能建模、补贴发放异常自动识别、服务需求预测与资源优化、数据驾驶舱自动生成报表。'
tf.paragraphs[0].font.size = Pt(10)
tf.paragraphs[0].font.color.rgb = DARK_GRAY
tf.paragraphs[0].font.name = FONT

# Layer 2: Operations (Medium)
y2 = 2.9
add_rounded_card(slide17, left_x, y2, col_w, 1.75, fill=RGBColor(0xFF, 0xF8, 0xF0), border=RGBColor(0xFF, 0xE0, 0xB2))
add_accent_bar(slide17, left_x + 0.05, y2 + 0.1, 0.05, 1.55, ORANGE_ACC)
add_textbox(slide17, left_x + 0.2, y2 + 0.08, col_w - 0.4, 0.3, '▌运营层  ● 需要业务理解  ⏱ 6-12个月', font_size=14, bold=True, color=ORANGE_ACC)
tf = add_textbox(slide17, left_x + 0.3, y2 + 0.45, col_w - 0.6, 1.1, '', font_size=10)
tf.paragraphs[0].text = 'AI可辅助优化：护理员智能排班与路径规划、服务质量AI抽查与评分、机构信用动态评估、跨部门协同流程自动化。需要业务专家与技术团队深度协同。'
tf.paragraphs[0].font.size = Pt(10)
tf.paragraphs[0].font.color.rgb = DARK_GRAY
tf.paragraphs[0].font.name = FONT

# Layer 3: Reach (Hard)
y3 = 4.85
add_rounded_card(slide17, left_x, y3, col_w, 1.75, fill=RGBColor(0xFE, 0xF0, 0xF0), border=RGBColor(0xFF, 0xCD, 0xD2))
add_accent_bar(slide17, left_x + 0.05, y3 + 0.1, 0.05, 1.55, RED_ACC)
add_textbox(slide17, left_x + 0.2, y3 + 0.08, col_w - 0.4, 0.3, '▌触达层  ● 最难实现 ★  长期投入', font_size=14, bold=True, color=RED_ACC)
tf = add_textbox(slide17, left_x + 0.3, y3 + 0.45, col_w - 0.6, 1.1, '', font_size=10)
tf.paragraphs[0].text = 'AI赋能真正触达老人面临的现实困难：智能穿戴设备老年人"不会用"、AI语音对方言口音识别不准、独居老人不信任"冷冰冰的机器"、应急响应需要"人"在闭环中。需要基层服务网络+适老化设计+持续运营。'
tf.paragraphs[0].font.size = Pt(10)
tf.paragraphs[0].font.color.rgb = DARK_GRAY
tf.paragraphs[0].font.name = FONT

# ---- RIGHT COLUMN: Insight + Solution ----
right_x = 5.9
right_w = 3.7

# Vertical divider
add_accent_bar(slide17, right_x - 0.3, 1.0, 0.02, 5.6, CARD_BORDER)

# Insight card
add_rounded_card(slide17, right_x, 0.95, right_w, 3.3, fill=RGBColor(0xF0, 0xF4, 0xFA), border=RGBColor(0xD0, 0xDD, 0xEE))
add_accent_bar(slide17, right_x + 0.05, 1.05, 0.04, 3.1, DARK_BLUE)
add_textbox(slide17, right_x + 0.2, 1.05, right_w - 0.4, 0.3, '◆ 核心洞察', font_size=14, bold=True, color=DARK_BLUE)
tf = add_textbox(slide17, right_x + 0.2, 1.4, right_w - 0.4, 2.5, '', font_size=11)
tf.paragraphs[0].text = 'AI技术变革的真实图景：'
tf.paragraphs[0].font.size = Pt(11)
tf.paragraphs[0].font.bold = True
tf.paragraphs[0].font.color.rgb = DARK_BLUE
tf.paragraphs[0].font.name = FONT
add_para(tf, '', font_size=4, color=DARK_GRAY)
add_para(tf, '数据和运营层的AI赋能，技术路径清晰，可以在较短时间内看到成效。', font_size=11, color=DARK_GRAY)
add_para(tf, '', font_size=4, color=DARK_GRAY)
add_para(tf, '真正的挑战在于——', font_size=12, color=RED_ACC, bold=True)
add_para(tf, '如何让AI跨越"最后一米"，', font_size=12, color=RED_ACC, bold=True)
add_para(tf, '真正触达和服务到每一位老人。', font_size=12, color=RED_ACC, bold=True)
add_para(tf, '', font_size=4, color=DARK_GRAY)
add_para(tf, '需要的不仅是技术：', font_size=11, color=DARK_GRAY, bold=True)
add_para(tf, '✓ 扎根基层的服务网络', font_size=10, color=DARK_GRAY)
add_para(tf, '✓ 理解老人真实需求的一线经验', font_size=10, color=DARK_GRAY)
add_para(tf, '✓ "人机协同"的服务闭环', font_size=10, color=DARK_GRAY)
add_para(tf, '✓ 持续的社区运营与信任建设', font_size=10, color=DARK_GRAY)

# Solution card
add_rounded_card(slide17, right_x, 4.5, right_w, 2.2, fill=RGBColor(0xF0, 0xF8, 0xFF), border=RGBColor(0xBB, 0xDD, 0xF5))
add_accent_bar(slide17, right_x + 0.05, 4.6, 0.04, 2.0, ACCENT_BLUE)
add_textbox(slide17, right_x + 0.2, 4.6, right_w - 0.4, 0.3, '★ 我们的解法', font_size=14, bold=True, color=ACCENT_BLUE)
tf = add_textbox(slide17, right_x + 0.3, 5.05, right_w - 0.6, 1.4, '', font_size=11)
tf.paragraphs[0].text = '技术团队（数据层+运营层）'
tf.paragraphs[0].font.size = Pt(11)
tf.paragraphs[0].font.color.rgb = ACCENT_BLUE
tf.paragraphs[0].font.name = FONT
add_para(tf, '          +', font_size=12, color=MED_GRAY)
add_para(tf, '基层合作伙伴（触达层）', font_size=12, color=GREEN_ACC, bold=True)
add_para(tf, '          ↓', font_size=12, color=MED_GRAY)
add_para(tf, 'AI真正落地到老人身边', font_size=13, color=DARK_BLUE, bold=True)

print("  Slide 17: 3-layered cards + insight panel created")

# ================================================================
# STEP 4: FIX SLIDE 21 - Team (overlapping bug)
# ================================================================
print("Step 4: Fixing Slide 21 (Team - overlapping bug)...")
slide21 = prs.slides[20]
clear_slide(slide21)

# Background
add_rect(slide21, 0, 0, 10, 7.5, fill_color=WHITE)
add_accent_bar(slide21, 0, 0, 10, 0.06, ACCENT_BLUE)

# Title
add_textbox(slide21, 0.5, 0.15, 9, 0.5, '我们是谁：懂技术 + 懂养老', font_size=24, bold=True, color=DARK_BLUE)
add_textbox(slide21, 0.5, 0.58, 9, 0.25, '技术与经验的化学反应，形成独特竞争优势', font_size=11, color=MED_GRAY)

# ---- Left Card: Tech ----
lx = 0.4
card_w = 4.25

add_rounded_card(slide21, lx, 1.0, card_w, 3.8, fill=RGBColor(0xF0, 0xF6, 0xFD), border=RGBColor(0xC8, 0xDD, 0xF2))
add_accent_bar(slide21, lx + 0.06, 1.1, 0.05, 3.6, ACCENT_BLUE)
add_textbox(slide21, lx + 0.25, 1.1, card_w - 0.5, 0.35, '■ 信息化能力', font_size=16, bold=True, color=ACCENT_BLUE)
tf = add_textbox(slide21, lx + 0.25, 1.55, card_w - 0.5, 2.8, '', font_size=12)
items = [
    '● 智慧养老信息化平台自研能力',
    '● AI、大数据、物联网技术储备',
    '● 政务信息化项目交付经验',
    '● 等保三级 / 数据安全合规能力',
    '● 与省级政务平台对接的技术实力',
]
for item in items:
    add_para(tf, item, font_size=12, color=DARK_GRAY, space_before=6, space_after=3)

# Icon placeholder
add_textbox(slide21, lx + 1.2, 3.3, 2, 0.5, '💻', font_size=32, alignment=PP_ALIGN.CENTER)

# ---- Right Card: Grassroots (FIXED POSITION) ----
rx = 5.25
add_rounded_card(slide21, rx, 1.0, card_w, 3.8, fill=RGBColor(0xF0, 0xFA, 0xF4), border=RGBColor(0xC8, 0xE6, 0xD0))
add_accent_bar(slide21, rx + 0.06, 1.1, 0.05, 3.6, GREEN_ACC)
add_textbox(slide21, rx + 0.25, 1.1, card_w - 0.5, 0.35, '■ 基层养老经验（合作伙伴）', font_size=16, bold=True, color=GREEN_ACC)
tf = add_textbox(slide21, rx + 0.25, 1.55, card_w - 0.5, 2.8, '', font_size=12)
items2 = [
    '● 深耕社区 / 机构养老服务一线',
    '● 熟悉基层养老服务全流程运作',
    '● 拥有社区 / 街道层面的服务网络',
    '● 深谙一线护理员、老人的真实需求',
    '● 与基层民政部门有良好协作基础',
]
for item in items2:
    add_para(tf, item, font_size=12, color=DARK_GRAY, space_before=6, space_after=3)

add_textbox(slide21, rx + 1.2, 3.3, 2, 0.5, '🤝', font_size=32, alignment=PP_ALIGN.CENTER)

# ---- Center "+" connector ----
add_textbox(slide21, 4.55, 2.4, 0.9, 0.5, '+', font_size=28, bold=True, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)

# ---- Bottom: Synthesis ----
add_rounded_card(slide21, 0.4, 5.15, 9.2, 0.85, fill=RGBColor(0xF5, 0xF8, 0xFC), border=RGBColor(0xBB, 0xDD, 0xF5))
add_accent_bar(slide21, 0.46, 5.25, 0.04, 0.65, ACCENT_BLUE)
tf = add_textbox(slide21, 0.7, 5.25, 8.6, 0.6, '', font_size=13)
tf.paragraphs[0].text = '◆ 技术 + 经验的化学反应 = 既懂政府信息化需求，又懂养老服务实操的团队'
tf.paragraphs[0].font.size = Pt(13)
tf.paragraphs[0].font.bold = True
tf.paragraphs[0].font.color.rgb = DARK_BLUE
tf.paragraphs[0].font.name = FONT
add_para(tf, '技术与基层经验的结合，让我们不仅能建好平台，更能让平台真正在基层用起来、跑得通、管得住。', font_size=11, color=MED_GRAY)

# ---- Bottom decorative images/icons row ----
icons = ['🏛️ 民政协作', '🏥 卫健对接', '👥 人社互通', '💰 财政协同', '🔒 数据安全']
for i, icon_text in enumerate(icons):
    ix = 0.8 + i * 1.8
    add_textbox(slide21, ix, 6.3, 1.6, 0.4, icon_text, font_size=11, color=MED_GRAY, alignment=PP_ALIGN.CENTER)

print("  Slide 21: Overlapping bug fixed, two-column layout with connector")

# ================================================================
# STEP 5: ENHANCE OTHER KEY SLIDES with borders & images
# ================================================================
print("Step 5: Enhancing other key slides...")

# ---- Slide 4: Aging data - add visual cards around key numbers ----
slide4 = prs.slides[3]
# Add a decorative image-like element on the right side
add_rounded_card(slide4, 7.2, 3.5, 2.5, 2.5, fill=RGBColor(0xF5, 0xF8, 0xFC), border=CARD_BORDER)
add_textbox(slide4, 7.4, 3.7, 2.1, 0.4, '📊 关键数字', font_size=13, bold=True, color=DARK_BLUE)
tf = add_textbox(slide4, 7.4, 4.1, 2.1, 1.6, '', font_size=10)
tf.paragraphs[0].text = '3.23亿 全国老年人口'
tf.paragraphs[0].font.size = Pt(10)
tf.paragraphs[0].font.color.rgb = DARK_GRAY
tf.paragraphs[0].font.name = FONT
add_para(tf, '9万亿 银发经济规模', font_size=10, color=DARK_GRAY)
add_para(tf, '876万 云南老年人口', font_size=10, color=ACCENT_BLUE, bold=True)
add_para(tf, '4000万+ 失能半失能', font_size=10, color=DARK_GRAY)
add_para(tf, '1000万+ 护理人才缺口', font_size=10, color=RED_ACC)

# ---- Slide 12: Information gap - enhance with comparison cards ----
slide12 = prs.slides[11]
# The left/right comparison already has structure, add a central divider icon
add_textbox(slide12, 4.65, 2.5, 0.7, 0.5, 'VS', font_size=18, bold=True, color=RED_ACC, alignment=PP_ALIGN.CENTER)
add_accent_bar(slide12, 4.9, 1.2, 0.02, 5.5, BORDER_CLR)

# ---- Slide 14: Solution overview - add a simplified architecture diagram ----
slide14 = prs.slides[13]
# Add small connecting arrows between layers
for y_pos in [2.5, 4.5]:
    add_textbox(slide14, 4.5, y_pos, 0.5, 0.3, '⬇', font_size=14, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)

# ---- Slide 22: Positioning - enhance with visual cards ----
slide22 = prs.slides[21]
# Add a subtle quote-style element at bottom
add_rounded_card(slide22, 0.4, 5.1, 9.2, 1.0, fill=RGBColor(0xF8, 0xFA, 0xFD), border=CARD_BORDER)
add_textbox(slide22, 0.6, 5.2, 8.8, 0.7,
            '💡 核心价值主张：让民政部门实现"数据看得见、监管管得住、服务落得实、决策有依据"',
            font_size=14, bold=True, color=DARK_BLUE, alignment=PP_ALIGN.CENTER)

# ---- Slide 24: Cooperation roadmap - add step numbers with circles ----
slide24 = prs.slides[23]
# Already has a good structure with 4 steps

# ---- Slide 26: Thank you - enhance ----
slide26 = prs.slides[25]
# Add a subtle decorative line at bottom
add_accent_bar(slide26, 2, 5.5, 6, 0.015, RGBColor(0x55, 0x88, 0xBB))

# ================================================================
# SAVE
# ================================================================
prs.save(DST)
print(f"\nDone! Saved to: {DST}")
print("Changes:")
print("  - All fonts → 微软雅黑")
print("  - Slide 11: Restructured into 5 card layout + summary")
print("  - Slide 17: 3-layered cards + insight/solution panels")
print("  - Slide 21: Fixed overlapping bug, two-column layout")
print("  - Added borders, cards, dividers, icons throughout")
