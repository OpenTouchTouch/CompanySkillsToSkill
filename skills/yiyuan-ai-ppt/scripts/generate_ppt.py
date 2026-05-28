#!/usr/bin/env python3
"""
易元AI产品介绍PPT生成器
生成一份可直接用于客户演示的.pptx文件

蓝紫色商务风格，涵盖产品功能、核心卖点、行业解决方案。
"""

import os
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ============================================================
# 品牌配置
# ============================================================
BRAND_COLOR_PRIMARY = RGBColor(0x4B, 0x2E, 0x8C)      # 深蓝紫
BRAND_COLOR_SECONDARY = RGBColor(0x7C, 0x5C, 0xBF)    # 中紫
BRAND_COLOR_ACCENT = RGBColor(0xA7, 0x8B, 0xE0)       # 浅紫
BRAND_COLOR_LIGHT_BG = RGBColor(0xF5, 0xF0, 0xFF)     # 极浅紫背景
BRAND_COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BRAND_COLOR_DARK = RGBColor(0x2D, 0x2D, 0x2D)
BRAND_COLOR_GRAY = RGBColor(0x66, 0x66, 0x66)

ASSETS_DIR = Path(__file__).parent.parent / "assets"
LOGO_PATH = ASSETS_DIR / "logo.jpg"
SCREENSHOT_HOME = ASSETS_DIR / "screenshot-home.jpg"
SCREENSHOT_FEATURES = ASSETS_DIR / "screenshot-features.jpg"


def set_slide_bg(slide, color):
    """Set solid background color for a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, color, opacity=None):
    """Add a colored rectangle."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 color=BRAND_COLOR_DARK, bold=False, alignment=PP_ALIGN.LEFT,
                 font_name="Microsoft YaHei"):
    """Add a text box with styled text."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_bullet_list(slide, left, top, width, height, items, font_size=16,
                    color=BRAND_COLOR_DARK, spacing=Pt(8)):
    """Add a bulleted text box."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = "Microsoft YaHei"
        p.space_after = spacing
    return txBox


def add_logo(slide, left=None, top=None):
    """Add logo to a slide. Returns shape if successful."""
    if LOGO_PATH.exists():
        if left is None:
            left = Inches(0.5)
        if top is None:
            top = Inches(0.3)
        try:
            pic = slide.shapes.add_picture(str(LOGO_PATH), left, top, height=Inches(0.6))
            return pic
        except Exception:
            pass
    return None


def add_footer(slide, slide_num):
    """Add slide number and footer bar."""
    add_rect(slide, Inches(0), Inches(7.1), Inches(13.333), Inches(0.4),
             BRAND_COLOR_PRIMARY)
    add_text_box(slide, Inches(0.5), Inches(7.1), Inches(4), Inches(0.4),
                 "易元AI · 视频创作平台", font_size=9, color=BRAND_COLOR_WHITE,
                 alignment=PP_ALIGN.LEFT)
    add_text_box(slide, Inches(9), Inches(7.1), Inches(4), Inches(0.4),
                 str(slide_num), font_size=9, color=BRAND_COLOR_WHITE,
                 alignment=PP_ALIGN.RIGHT)


# ============================================================
# Slide builders
# ============================================================

def build_title_slide(prs):
    """Slide 1: 封面"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_slide_bg(slide, BRAND_COLOR_PRIMARY)

    # Decorative accent bar
    add_rect(slide, Inches(0), Inches(3.3), Inches(13.333), Inches(0.06),
             BRAND_COLOR_ACCENT)

    # Logo
    add_logo(slide, left=Inches(0.8), top=Inches(0.6))

    # Title
    add_text_box(slide, Inches(1.5), Inches(1.8), Inches(10), Inches(1.2),
                 "易元AI", font_size=56, color=BRAND_COLOR_WHITE, bold=True,
                 alignment=PP_ALIGN.CENTER)

    # Subtitle
    add_text_box(slide, Inches(1.5), Inches(2.8), Inches(10), Inches(0.8),
                 "AI 驱动的视频创作平台", font_size=28, color=BRAND_COLOR_ACCENT,
                 alignment=PP_ALIGN.CENTER)

    # Tagline
    add_text_box(slide, Inches(2), Inches(4.2), Inches(9), Inches(0.8),
                 "集视频剪辑 · 脚本生成 · 脚本视频匹配 · 视频生成 · 内容创作 · 自动配音\n为一体的一站式智能视频创作解决方案",
                 font_size=16, color=RGBColor(0xDD, 0xD5, 0xF0),
                 alignment=PP_ALIGN.CENTER)


def build_problem_slide(prs):
    """Slide 2: 行业痛点"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_WHITE)
    add_logo(slide)

    # Top accent bar
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08),
             BRAND_COLOR_PRIMARY)

    # Title
    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "视频创作面临三大难题", font_size=40, color=BRAND_COLOR_PRIMARY, bold=True)

    # Three problem cards
    card_width = Inches(3.4)
    card_height = Inches(4.5)
    start_left = Inches(0.9)
    gap = Inches(0.4)
    card_top = Inches(1.8)

    problems = [
        ("素材产能", "拍摄成本高\n内容产出慢\n创意枯竭频繁",
         "📦", BRAND_COLOR_PRIMARY),
        ("投放消耗", "多平台适配耗时\n人工剪辑效率低\n试错成本高昂",
         "💰", BRAND_COLOR_SECONDARY),
        ("资产复用", "素材散落各处\n经验无法传承\n重复拍摄浪费",
         "🔄", BRAND_COLOR_ACCENT),
    ]

    for i, (title, desc, icon, color) in enumerate(problems):
        left = start_left + i * (card_width + gap)
        # Card background
        add_rect(slide, left, card_top, card_width, card_height,
                 BRAND_COLOR_LIGHT_BG)

        # Card accent top
        add_rect(slide, left, card_top, card_width, Inches(0.06), color)

        # Icon
        add_text_box(slide, left, card_top + Inches(0.3), card_width, Inches(0.6),
                     icon, font_size=36, alignment=PP_ALIGN.CENTER)

        # Title
        add_text_box(slide, left, card_top + Inches(1.0), card_width, Inches(0.5),
                     title, font_size=24, color=color, bold=True,
                     alignment=PP_ALIGN.CENTER)

        # Description
        add_text_box(slide, left + Inches(0.3), card_top + Inches(1.8),
                     card_width - Inches(0.6), Inches(2.3),
                     desc, font_size=15, color=BRAND_COLOR_GRAY,
                     alignment=PP_ALIGN.CENTER)

    add_footer(slide, 2)


def build_solution_slide(prs):
    """Slide 3: 解决方案"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_WHITE)
    add_logo(slide)

    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08),
             BRAND_COLOR_PRIMARY)

    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "易元AI：行业级解决方案", font_size=40, color=BRAND_COLOR_PRIMARY, bold=True)

    # Core value proposition
    add_text_box(slide, Inches(1), Inches(1.6), Inches(11), Inches(1.2),
                 "把个人经验，变为团队资产",
                 font_size=34, color=BRAND_COLOR_SECONDARY, bold=True,
                 alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(1.5), Inches(2.8), Inches(10), Inches(1),
                 "告别依赖人脑的素材消耗模式，让每一次拍摄都沉淀为\n可检索、可复用、可增值的内容资产。",
                 font_size=18, color=BRAND_COLOR_GRAY,
                 alignment=PP_ALIGN.CENTER)

    # Three solution points
    solutions = [
        ("🎯 提升产能", "AI自动生成脚本与视频\n10倍提升内容产出效率"),
        ("🚀 降低消耗", "一键适配多平台格式\n大幅降低投放试错成本"),
        ("♻️ 资产复用", "智能素材库自动归档\n让团队经验可沉淀可复用"),
    ]

    for i, (title, desc) in enumerate(solutions):
        left = Inches(1.2) + i * Inches(3.8)
        top = Inches(4.2)
        # Card
        add_rect(slide, left, top, Inches(3.3), Inches(2.2), BRAND_COLOR_LIGHT_BG)
        add_text_box(slide, left + Inches(0.2), top + Inches(0.3), Inches(2.9), Inches(0.6),
                     title, font_size=20, color=BRAND_COLOR_PRIMARY, bold=True,
                     alignment=PP_ALIGN.CENTER)
        add_text_box(slide, left + Inches(0.2), top + Inches(1.0), Inches(2.9), Inches(0.9),
                     desc, font_size=14, color=BRAND_COLOR_GRAY,
                     alignment=PP_ALIGN.CENTER)

    add_footer(slide, 3)


def build_features_overview(prs):
    """Slide 4: 功能全景"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_WHITE)
    add_logo(slide)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), BRAND_COLOR_PRIMARY)

    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "六大核心功能", font_size=40, color=BRAND_COLOR_PRIMARY, bold=True)

    features = [
        ("🎬", "视频剪辑", "智能剪辑引擎\n快速粗剪精剪"),
        ("✍️", "脚本生成", "AI自动生成\n视频拍摄脚本"),
        ("🔗", "脚本视频匹配", "脚本与素材\n智能匹配对齐"),
        ("🎥", "视频生成", "AI驱动生成\n高质量短视频"),
        ("📝", "内容创作", "一站式内容\n策划与创作"),
        ("🎙️", "自动配音", "智能语音合成\n多语种配音"),
    ]

    for i, (icon, name, desc) in enumerate(features):
        col = i % 3
        row = i // 3
        left = Inches(1.0) + col * Inches(3.9)
        top = Inches(1.7) + row * Inches(2.7)

        # Card
        add_rect(slide, left, top, Inches(3.4), Inches(2.2), BRAND_COLOR_LIGHT_BG)
        add_text_box(slide, left, top + Inches(0.2), Inches(3.4), Inches(0.5),
                     icon, font_size=28, alignment=PP_ALIGN.CENTER)
        add_text_box(slide, left, top + Inches(0.7), Inches(3.4), Inches(0.4),
                     name, font_size=20, color=BRAND_COLOR_PRIMARY, bold=True,
                     alignment=PP_ALIGN.CENTER)
        add_text_box(slide, left, top + Inches(1.2), Inches(3.4), Inches(0.7),
                     desc, font_size=13, color=BRAND_COLOR_GRAY,
                     alignment=PP_ALIGN.CENTER)

    add_footer(slide, 4)


def build_hotcopy_slide(prs):
    """Slide 5: 爆款视频复刻（亮点功能）"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_WHITE)
    add_logo(slide)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), BRAND_COLOR_PRIMARY)

    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "🔥 亮点功能：爆款视频复刻", font_size=36, color=BRAND_COLOR_PRIMARY, bold=True)

    add_text_box(slide, Inches(1), Inches(1.3), Inches(11), Inches(0.8),
                 "只需上传三样素材，AI 自动生成同款爆款视频",
                 font_size=20, color=BRAND_COLOR_SECONDARY,
                 alignment=PP_ALIGN.CENTER)

    # Three steps
    steps = [
        ("📼", "上传爆款视频", "最多1个视频\n作为复刻模板"),
        ("🖼️", "上传商品图", "最多9张\n展示你的商品"),
        ("🎵", "上传音频", "最多3段\n总时长≤15秒"),
    ]

    for i, (icon, title, desc) in enumerate(steps):
        left = Inches(1.2) + i * Inches(3.8)
        top = Inches(2.5)
        add_rect(slide, left, top, Inches(3.3), Inches(2.5), BRAND_COLOR_LIGHT_BG)
        add_text_box(slide, left, top + Inches(0.3), Inches(3.3), Inches(0.5),
                     icon, font_size=36, alignment=PP_ALIGN.CENTER)
        add_text_box(slide, left, top + Inches(1.0), Inches(3.3), Inches(0.5),
                     title, font_size=20, color=BRAND_COLOR_PRIMARY, bold=True,
                     alignment=PP_ALIGN.CENTER)
        add_text_box(slide, left, top + Inches(1.6), Inches(3.3), Inches(0.6),
                     desc, font_size=14, color=BRAND_COLOR_GRAY,
                     alignment=PP_ALIGN.CENTER)

    # Arrow / result
    add_text_box(slide, Inches(2), Inches(5.4), Inches(9), Inches(0.8),
                 "⬇️  AI 智能处理  ⬇️",
                 font_size=18, color=BRAND_COLOR_SECONDARY,
                 alignment=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(2.5), Inches(6.0), Inches(8), Inches(0.6),
                 "✨ 一键生成同款爆款视频，保留爆款元素，匹配你的商品 ✨",
                 font_size=16, color=BRAND_COLOR_PRIMARY, bold=True,
                 alignment=PP_ALIGN.CENTER)

    add_footer(slide, 5)


def build_workflow_slide(prs):
    """Slide 6: 创作流程"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_PRIMARY)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), BRAND_COLOR_ACCENT)

    add_logo(slide)

    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "一站式视频创作流程", font_size=40, color=BRAND_COLOR_WHITE, bold=True)

    workflow = [
        ("1", "内容策划", "AI辅助选题\n与创意构思"),
        ("2", "脚本生成", "智能生成\n拍摄脚本"),
        ("3", "视频剪辑", "自动匹配素材\n智能剪辑"),
        ("4", "自动配音", "语音合成\n多语种配音"),
        ("5", "一键发布", "适配多平台\n一键导出"),
    ]

    for i, (num, title, desc) in enumerate(workflow):
        left = Inches(0.5) + i * Inches(2.5)
        top = Inches(2.0)

        # Number circle
        circle = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, left + Inches(0.8), top, Inches(0.8), Inches(0.8))
        circle.fill.solid()
        circle.fill.fore_color.rgb = BRAND_COLOR_ACCENT
        circle.line.fill.background()
        tf = circle.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.text = num
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = BRAND_COLOR_WHITE
        p.alignment = PP_ALIGN.CENTER

        # Title
        add_text_box(slide, left, top + Inches(1.1), Inches(2.4), Inches(0.5),
                     title, font_size=18, color=BRAND_COLOR_WHITE, bold=True,
                     alignment=PP_ALIGN.CENTER)

        # Description
        add_text_box(slide, left, top + Inches(1.6), Inches(2.4), Inches(0.8),
                     desc, font_size=13, color=BRAND_COLOR_ACCENT,
                     alignment=PP_ALIGN.CENTER)

        # Arrow (except last)
        if i < len(workflow) - 1:
            add_text_box(slide, left + Inches(2.2), top + Inches(0.1), Inches(0.4), Inches(0.6),
                         "→", font_size=24, color=BRAND_COLOR_ACCENT,
                         alignment=PP_ALIGN.CENTER)

    # Highlight box
    add_rect(slide, Inches(1.5), Inches(4.8), Inches(10.3), Inches(1.0),
             RGBColor(0x3D, 0x22, 0x74))
    add_text_box(slide, Inches(2), Inches(5.0), Inches(9.3), Inches(0.6),
                 "💡 全流程 AI 赋能，从创意到成片，效率提升 10 倍",
                 font_size=18, color=BRAND_COLOR_WHITE, bold=True,
                 alignment=PP_ALIGN.CENTER)

    add_footer(slide, 6)


def build_summary_slide(prs):
    """Slide 7: 总结 & 联系方式"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BRAND_COLOR_WHITE)
    add_logo(slide)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), BRAND_COLOR_PRIMARY)

    add_text_box(slide, Inches(1), Inches(0.5), Inches(11), Inches(0.8),
                 "为什么选择易元AI？", font_size=40, color=BRAND_COLOR_PRIMARY, bold=True)

    reasons = [
        "✅ 六大功能一体化，一站式解决视频创作全流程",
        "✅ 爆款视频复刻，让每一条视频都有爆款基因",
        "✅ 把个人经验变为团队资产，素材可检索可复用可增值",
        "✅ 同时解决素材产能 + 投放消耗 + 资产复用三大难题",
        "✅ AI 驱动，持续学习，越用越智能",
    ]

    add_bullet_list(slide, Inches(1.5), Inches(1.8), Inches(10), Inches(3.5),
                    reasons, font_size=18, color=BRAND_COLOR_DARK)

    # CTA box
    add_rect(slide, Inches(2), Inches(5.6), Inches(9.3), Inches(0.9),
             BRAND_COLOR_PRIMARY)
    add_text_box(slide, Inches(2.5), Inches(5.75), Inches(8.3), Inches(0.6),
                 "联系我们，开启智能视频创作之旅",
                 font_size=24, color=BRAND_COLOR_WHITE, bold=True,
                 alignment=PP_ALIGN.CENTER)

    add_footer(slide, 7)


# ============================================================
# Main
# ============================================================

def generate(output_path: str = None):
    """Generate the 易元AI introduction PPT.

    Args:
        output_path: Path to save the .pptx file. Defaults to
                     '易元AI产品介绍.pptx' in the current directory.
    """
    if output_path is None:
        output_path = "易元AI产品介绍.pptx"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    build_title_slide(prs)
    build_problem_slide(prs)
    build_solution_slide(prs)
    build_features_overview(prs)
    build_hotcopy_slide(prs)
    build_workflow_slide(prs)
    build_summary_slide(prs)

    prs.save(output_path)
    print(f"✅ PPT 已生成: {output_path}")
    print(f"   共 {len(prs.slides)} 页幻灯片")
    return output_path


if __name__ == "__main__":
    generate()
