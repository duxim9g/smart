# -*- coding: utf-8 -*-
from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
DESKTOP = Path.home() / "Desktop"
PPT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版.pptx"
FALLBACK = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版_修正版.pptx"
BG = ASSETS / "_tkae_cover_refined.png"

FONT = "Microsoft YaHei"
NAVY = RGBColor(18, 43, 70)
TEAL = RGBColor(0, 138, 145)
CYAN = RGBColor(80, 170, 195)
GOLD = RGBColor(214, 154, 70)
RED = RGBColor(189, 56, 80)
INK = RGBColor(33, 43, 56)
MUTED = RGBColor(87, 101, 119)
WHITE = RGBColor(255, 255, 255)
LINE = RGBColor(226, 232, 240)
SOFT = RGBColor(246, 248, 251)
SOFT_TEAL = RGBColor(239, 248, 249)
SOFT_GOLD = RGBColor(252, 249, 239)


def make_background() -> None:
    w, h = 1920, 1080
    img = Image.new("RGB", (w, h), (247, 250, 252))
    draw = ImageDraw.Draw(img, "RGBA")

    # Subtle academic-tech geometry, closer to the tkae template than a dark tech cover.
    draw.rectangle((0, 0, w, 32), fill=(0, 138, 145, 255))
    draw.rectangle((0, 0, 88, h), fill=(18, 43, 70, 255))
    draw.polygon([(1300, 0), (1920, 0), (1920, 1080), (1450, 1080)], fill=(232, 244, 247, 255))
    draw.polygon([(1510, 0), (1920, 0), (1920, 1080), (1740, 1080)], fill=(225, 239, 244, 255))
    draw.ellipse((1450, -190, 2120, 480), fill=(0, 138, 145, 42))
    draw.ellipse((-260, 770, 390, 1420), fill=(80, 170, 195, 38))
    draw.ellipse((1440, 620, 2020, 1200), outline=(0, 138, 145, 85), width=6)
    draw.ellipse((1510, 690, 1930, 1110), outline=(214, 154, 70, 78), width=4)

    for x in range(1040, 1850, 80):
        draw.line((x, 170, x, 870), fill=(0, 138, 145, 22), width=1)
    for y in range(170, 890, 70):
        draw.line((1040, y, 1840, y), fill=(0, 138, 145, 18), width=1)

    nodes = [(1110, 245), (1240, 335), (1410, 295), (1580, 410), (1760, 345), (1190, 570), (1380, 650), (1610, 605), (1770, 760)]
    for i in range(len(nodes) - 1):
        draw.line((*nodes[i], *nodes[i + 1]), fill=(0, 138, 145, 58), width=3)
    for x, y in nodes:
        draw.ellipse((x - 7, y - 7, x + 7, y + 7), fill=(0, 138, 145, 170))
        draw.ellipse((x - 14, y - 14, x + 14, y + 14), outline=(80, 170, 195, 72), width=2)

    # Faint decorative bars near right side.
    for i, length in enumerate([300, 230, 360, 180, 280]):
        y = 190 + i * 72
        draw.rounded_rectangle((1320, y, 1320 + length, y + 18), radius=6, fill=(214, 154, 70, 42))

    img = img.filter(ImageFilter.UnsharpMask(radius=1, percent=105, threshold=3))
    img.save(BG)


def set_font(run, size=12, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def textbox(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = align
    for run in p.runs:
        set_font(run, size, bold, color)
    return shape


def multiline(slide, x, y, w, h, lines, size=12, color=INK, bold=False, gap=2):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.space_after = Pt(gap)
        for run in p.runs:
            set_font(run, size, bold, color)
    return shape


def rect(slide, x, y, w, h, fill, line=None, radius=True):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        Inches(x),
        Inches(y),
        Inches(w),
        Inches(h),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
    return shape


def metric(slide, x, y, w, value, label, color):
    rect(slide, x, y, w, 0.76, WHITE, LINE)
    textbox(slide, x, y + 0.12, w, 0.26, value, 18, True, color, PP_ALIGN.CENTER)
    textbox(slide, x, y + 0.48, w, 0.18, label, 8.2, False, MUTED, PP_ALIGN.CENTER)


def add_picture_fit(slide, path, x, y, w, h):
    path = Path(path)
    if not path.exists():
        return
    with Image.open(path) as img:
        iw, ih = img.size
    rt = w / h
    ri = iw / ih
    if ri > rt:
        pw, ph = w, w / ri
    else:
        ph, pw = h, h * ri
    slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def clear_slide(slide):
    for shape in list(slide.shapes):
        element = shape._element
        element.getparent().remove(element)


def build_cover() -> None:
    make_background()
    prs = Presentation(PPT)
    slide = prs.slides[0]
    clear_slide(slide)

    slide.shapes.add_picture(str(BG), 0, 0, prs.slide_width, prs.slide_height)

    textbox(slide, 0.65, 0.58, 1.78, 0.33, "毕业设计答辩", 15, True, TEAL)
    textbox(slide, 0.7, 1.18, 9.1, 1.08, "基于 Django 的大学智能排课算法\n与系统开发", 33, True, NAVY)
    textbox(slide, 0.74, 2.58, 6.55, 0.28, "Design and Development of an Intelligent University Timetabling System", 12.5, False, TEAL)
    rect(slide, 0.74, 3.05, 6.1, 0.03, GOLD, GOLD, radius=False)
    multiline(
        slide,
        0.78,
        3.42,
        7.7,
        0.92,
        [
            "面向院系级教学管理场景，围绕教师、班级、课程、教室与时间片等资源，",
            "实现基础数据维护、自动排课、人工调整、课表查询和日志追踪的完整流程。",
        ],
        12.8,
        MUTED,
    )

    # Neat author block.
    rect(slide, 0.78, 5.02, 6.5, 0.72, WHITE, LINE)
    infos = [("答辩人", "金冉冉"), ("专业", "计算机科学与技术"), ("指导教师", "姜琴"), ("时间", "2026 年 5 月")]
    for i, (k, v) in enumerate(infos):
        x = 1.0 + i * 1.56
        textbox(slide, x, 5.18, 1.15, 0.16, k, 7.8, False, MUTED, PP_ALIGN.CENTER)
        textbox(slide, x, 5.4, 1.15, 0.18, v, 9.2, True, NAVY, PP_ALIGN.CENTER)

    # Right visual panel.
    rect(slide, 8.42, 1.18, 3.72, 4.72, WHITE, LINE)
    textbox(slide, 8.72, 1.48, 1.9, 0.2, "SYSTEM OVERVIEW", 9.5, True, TEAL)
    textbox(slide, 8.72, 1.78, 2.65, 0.25, "智能排课系统闭环", 15, True, NAVY)
    add_picture_fit(slide, ASSETS / "fig_system_architecture.png", 8.72, 2.25, 2.95, 2.05)
    rect(slide, 8.72, 4.55, 2.95, 0.01, LINE, LINE, radius=False)
    multiline(
        slide,
        8.72,
        4.78,
        2.95,
        0.55,
        ["数据准备 → 自动排课 → 查询展示", "人工调整 → 日志追踪"],
        9.2,
        MUTED,
    )

    metric(slide, 0.78, 6.22, 1.28, "31/31", "已排/总节次", TEAL)
    metric(slide, 2.24, 6.22, 1.28, "100.0%", "完成率", GOLD)
    metric(slide, 3.7, 6.22, 1.28, "0", "硬冲突", RED)
    metric(slide, 5.16, 6.22, 1.28, "10/10", "测试通过", TEAL)
    textbox(slide, 8.46, 6.38, 3.62, 0.24, "关键词：Django | 智能排课 | 约束满足 | 回溯搜索", 9.2, False, TEAL, PP_ALIGN.CENTER)

    slide.notes_slide.notes_text_frame.text = "封面页：报题目和个人信息。强调系统不是算法实验，而是可运行、可查询、可调整、可追踪的 Django 排课管理系统。"
    try:
        prs.save(PPT)
        print(PPT)
    except PermissionError:
        prs.save(FALLBACK)
        print(FALLBACK)


if __name__ == "__main__":
    build_cover()
