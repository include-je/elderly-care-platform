# -*- coding: utf-8 -*-
"""Modify Slide 17 (AI slide) with layered difficulty analysis."""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation('AI+养老政府监管-优化版.pptx')

# Colors
DARK_BLUE = RGBColor(0x1A, 0x47, 0x8A)
ACCENT_BLUE = RGBColor(0x2B, 0x6C, 0xB3)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)
MED_GRAY = RGBColor(0x66, 0x66, 0x66)
LIGHT_GRAY = RGBColor(0x99, 0x99, 0x99)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_ACCENT = RGBColor(0x27, 0xAE, 0x60)
ORANGE_ACCENT = RGBColor(0xE6, 0x7E, 0x22)
RED_ACCENT = RGBColor(0xC0, 0x39, 0x2B)
BG_LIGHT = RGBColor(0xF2, 0xF6, 0xFA)

def clear_slide(slide):
    for shape in list(slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)

def add_textbox(slide, left, top, width, height, text, font_size=18,
                bold=False, color=DARK_GRAY, alignment=PP_ALIGN.LEFT,
                font_name='Microsoft YaHei'):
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
             alignment=PP_ALIGN.LEFT, space_before=4, space_after=2):
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = 'Microsoft YaHei'
    p.alignment = alignment
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    return p

def add_accent_bar(slide, left, top, width, height, color=ACCENT_BLUE):
    shape = slide.shapes.add_shape(1, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

# ================================================================
# SLIDE 17: AI赋能智慧养老 —— 技术分层与落地挑战
# ================================================================
slide17 = prs.slides[16]
clear_slide(slide17)

# Top bar
add_accent_bar(slide17, 0, 0, 10, 0.06, ACCENT_BLUE)

# Title
add_textbox(slide17, 0.5, 0.2, 9, 0.6, 'AI赋能智慧养老：技术分层与落地挑战', font_size=24, bold=True, color=DARK_BLUE)
add_textbox(slide17, 0.5, 0.75, 9, 0.35, '民政部2026年1月发布：广泛应用AI大模型、人形机器人、脑机接口等前沿技术  |  关键在于：技术 ≠ 落地', font_size=11, color=MED_GRAY)

# ========================================
# LEFT SIDE: Three layers (easier → harder)
# ========================================

# Layer 1: 数据层 (Easy - Green)
add_accent_bar(slide17, 0.5, 1.4, 4.2, 0.05, GREEN_ACCENT)
add_textbox(slide17, 0.5, 1.5, 4.2, 0.35, '▌数据层  ● 较易实现', font_size=15, bold=True, color=GREEN_ACCENT)
tf1 = add_textbox(slide17, 0.7, 1.85, 3.8, 1.0, '', font_size=12)
tf1.paragraphs[0].text = 'AI可快速完成：'
tf1.paragraphs[0].font.size = Pt(12)
tf1.paragraphs[0].font.color.rgb = DARK_GRAY
add_para(tf1, '• 多源数据自动接入与清洗融合', font_size=11, color=DARK_GRAY)
add_para(tf1, '• 老年人能力评估智能建模', font_size=11, color=DARK_GRAY)
add_para(tf1, '• 补贴发放异常自动识别', font_size=11, color=DARK_GRAY)
add_para(tf1, '• 服务需求预测与资源优化', font_size=11, color=DARK_GRAY)
add_para(tf1, '• 数据驾驶舱自动生成报表', font_size=11, color=DARK_GRAY)
add_para(tf1, '', font_size=6, color=DARK_GRAY)
add_para(tf1, '⏱ 技术成熟 · 3-6个月可部署上线', font_size=10, color=GREEN_ACCENT, bold=True)

# Layer 2: 运营层 (Medium - Orange)
add_accent_bar(slide17, 0.5, 3.05, 4.2, 0.05, ORANGE_ACCENT)
add_textbox(slide17, 0.5, 3.15, 4.2, 0.35, '▌运营层  ● 需要业务理解', font_size=15, bold=True, color=ORANGE_ACCENT)
tf2 = add_textbox(slide17, 0.7, 3.5, 3.8, 1.0, '', font_size=12)
tf2.paragraphs[0].text = 'AI可辅助优化：'
tf2.paragraphs[0].font.size = Pt(12)
tf2.paragraphs[0].font.color.rgb = DARK_GRAY
add_para(tf2, '• 护理员智能排班与路径规划', font_size=11, color=DARK_GRAY)
add_para(tf2, '• 服务质量AI抽查与评分', font_size=11, color=DARK_GRAY)
add_para(tf2, '• 机构信用动态评估', font_size=11, color=DARK_GRAY)
add_para(tf2, '• 跨部门协同流程自动化', font_size=11, color=DARK_GRAY)
add_para(tf2, '', font_size=6, color=DARK_GRAY)
add_para(tf2, '⏱ 需要业务专家+技术团队协同 · 6-12个月', font_size=10, color=ORANGE_ACCENT, bold=True)

# Layer 3: 触达层 (Hard - Red)
add_accent_bar(slide17, 0.5, 4.7, 4.2, 0.05, RED_ACCENT)
add_textbox(slide17, 0.5, 4.8, 4.2, 0.35, '▌触达层  ● 最难实现 ★', font_size=15, bold=True, color=RED_ACCENT)
tf3 = add_textbox(slide17, 0.7, 5.15, 3.8, 1.2, '', font_size=12)
tf3.paragraphs[0].text = 'AI赋能真正触达老人：'
tf3.paragraphs[0].font.size = Pt(12)
tf3.paragraphs[0].font.color.rgb = DARK_GRAY
add_para(tf3, '• 智能穿戴设备老年人"不会用"', font_size=11, color=DARK_GRAY)
add_para(tf3, '• AI语音交互对方言、口音识别不准', font_size=11, color=DARK_GRAY)
add_para(tf3, '• 独居老人不信任"冷冰冰的机器"', font_size=11, color=DARK_GRAY)
add_para(tf3, '• 应急响应需要"人"在闭环中', font_size=11, color=DARK_GRAY)
add_para(tf3, '', font_size=6, color=DARK_GRAY)
add_para(tf3, '⏱ 需要基层服务网络+适老化设计+持续运营 · 长期投入', font_size=10, color=RED_ACCENT, bold=True)

# ========================================
# RIGHT SIDE: Key insight
# ========================================
# Vertical arrow showing difficulty gradient
add_accent_bar(slide17, 5.2, 1.4, 0.06, 5.0, LIGHT_GRAY)

add_textbox(slide17, 5.6, 1.4, 4.0, 0.4, '◆ 核心洞察', font_size=16, bold=True, color=DARK_BLUE)

tf_insight = add_textbox(slide17, 5.6, 1.9, 4.0, 2.0, '', font_size=13)
tf_insight.paragraphs[0].text = 'AI技术变革的真实图景：'
tf_insight.paragraphs[0].font.size = Pt(13)
tf_insight.paragraphs[0].font.bold = True
tf_insight.paragraphs[0].font.color.rgb = DARK_BLUE

add_para(tf_insight, '', font_size=4, color=DARK_GRAY)
add_para(tf_insight, '数据和运营层的AI赋能，技术路径清晰，', font_size=12, color=DARK_GRAY)
add_para(tf_insight, '可以在较短时间内看到成效。', font_size=12, color=DARK_GRAY)
add_para(tf_insight, '', font_size=4, color=DARK_GRAY)
add_para(tf_insight, '但真正的挑战在于——', font_size=12, color=RED_ACCENT, bold=True)
add_para(tf_insight, '如何让AI跨越"最后一米"，', font_size=13, color=RED_ACCENT, bold=True)
add_para(tf_insight, '真正触达和服务到每一位老人。', font_size=13, color=RED_ACCENT, bold=True)
add_para(tf_insight, '', font_size=6, color=DARK_GRAY)
add_para(tf_insight, '这需要的不仅是技术，更是：', font_size=12, color=DARK_GRAY, bold=True)
add_para(tf_insight, '✓ 扎根基层的服务网络', font_size=12, color=DARK_GRAY)
add_para(tf_insight, '✓ 理解老人真实需求的一线经验', font_size=12, color=DARK_GRAY)
add_para(tf_insight, '✓ "人机协同"的服务闭环', font_size=12, color=DARK_GRAY)
add_para(tf_insight, '✓ 持续的社区运营与信任建设', font_size=12, color=DARK_GRAY)

# Bottom: Our approach
add_accent_bar(slide17, 5.2, 4.5, 4.0, 0.04, ACCENT_BLUE)
add_textbox(slide17, 5.6, 4.6, 3.8, 0.35, '★ 我们的解法', font_size=14, bold=True, color=ACCENT_BLUE)
tf_solution = add_textbox(slide17, 5.6, 4.95, 3.8, 1.5, '', font_size=11)
tf_solution.paragraphs[0].text = '技术团队（数据层+运营层能力）'
tf_solution.paragraphs[0].font.size = Pt(11)
tf_solution.paragraphs[0].font.color.rgb = ACCENT_BLUE
add_para(tf_solution, '              +', font_size=11, color=DARK_GRAY)
add_para(tf_solution, '基层合作伙伴（触达层能力）', font_size=11, color=GREEN_ACCENT, bold=True)
add_para(tf_solution, '              ↓', font_size=11, color=DARK_GRAY)
add_para(tf_solution, 'AI技术真正落地到每一位老人身边', font_size=11, color=DARK_BLUE, bold=True)

# ================================================================
# SAVE
# ================================================================
DST = 'AI+养老政府监管-优化版-v2.pptx'
prs.save(DST)
print(f'Done! Saved to {DST}')
print(f'Slide 17 updated: AI technology layered analysis')
