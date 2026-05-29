# -*- coding: utf-8 -*-
from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


DESKTOP = Path.home() / "Desktop"
PPT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版_修正版.pptx"
TARGET = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版.pptx"

FONT = "Microsoft YaHei"
NAVY = RGBColor(18, 43, 70)
TEAL = RGBColor(0, 138, 145)
CYAN = RGBColor(80, 170, 195)
GOLD = RGBColor(214, 154, 70)
RED = RGBColor(189, 56, 80)
INK = RGBColor(32, 40, 52)
MUTED = RGBColor(86, 99, 116)
WHITE = RGBColor(255, 255, 255)
LINE = RGBColor(226, 232, 240)
SOFT = RGBColor(246, 248, 251)
SOFT_TEAL = RGBColor(239, 248, 249)
SOFT_GOLD = RGBColor(252, 249, 239)


def set_font(run, size=12, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def text(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = align
    for r in p.runs:
        set_font(r, size, bold, color)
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


def remove(shape):
    element = shape._element
    element.getparent().remove(element)


def add_corner_label(slide, label):
    # The original template has a colored rectangle in the top-right corner.
    # Put a readable label on top so it doesn't look like a leftover artifact.
    text(slide, 10.05, 0.66, 2.0, 0.18, label, 10.2, True, WHITE, PP_ALIGN.CENTER)


def rebuild_slide_11(slide):
    # Remove the right-side mechanism elements inherited from the literature template.
    for shape in list(slide.shapes):
        x, y = shape.left / 914400, shape.top / 914400
        if x >= 5.3 and 2.2 <= y <= 6.2:
            remove(shape)

    # Metric strip.
    metrics = [
        ("31/31", "已排/总节次", TEAL),
        ("100.0%", "课表完成率", GOLD),
        ("0", "硬冲突", RED),
        ("10/10", "自动化测试", CYAN),
    ]
    for i, (value, label, color) in enumerate(metrics):
        x = 5.58 + i * 1.58
        rect(slide, x, 1.55, 1.28, 0.75, WHITE, LINE)
        text(slide, x, 1.68, 1.28, 0.22, value, 17, True, color, PP_ALIGN.CENTER)
        text(slide, x, 2.03, 1.28, 0.16, label, 7.8, False, MUTED, PP_ALIGN.CENTER)

    # Process chain.
    chain = [
        ("输入", "教师/课程/班级\n教室/时间片", TEAL),
        ("算法", "约束筛选\n回溯搜索", CYAN),
        ("结果", "ScheduleEntry\n无硬冲突课表", GOLD),
        ("维护", "查询/调整\n日志追踪", RED),
    ]
    for i, (head, body, color) in enumerate(chain):
        x = 5.55 + i * 1.63
        rect(slide, x, 2.78, 1.25, 1.15, WHITE, color)
        text(slide, x, 2.98, 1.25, 0.2, head, 11.5, True, color, PP_ALIGN.CENTER)
        lines = body.split("\n")
        text(slide, x, 3.35, 1.25, 0.36, lines[0], 7.8, False, INK, PP_ALIGN.CENTER)
        text(slide, x, 3.58, 1.25, 0.2, lines[1], 7.8, False, INK, PP_ALIGN.CENTER)
        if i < 3:
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.32), Inches(3.23), Inches(0.28), Inches(0.18))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = color
            arrow.line.fill.background()

    rect(slide, 5.55, 4.38, 5.95, 1.0, SOFT_TEAL, TEAL)
    text(slide, 5.82, 4.6, 5.4, 0.22, "可用于答辩时的表述", 12, True, TEAL)
    text(
        slide,
        5.82,
        4.98,
        5.35,
        0.2,
        "系统重点不是只生成一张课表，而是把排课输入、算法求解、结果查询、人工调整和日志追踪连成完整闭环。",
        8.8,
        False,
        INK,
    )


def main():
    prs = Presentation(PPT)
    labels = {
        3: "业务流程",
        4: "系统架构",
        5: "E-R 模型",
        6: "约束模型",
        7: "算法流程",
        8: "页面展示",
        9: "校验流程",
    }
    for idx, label in labels.items():
        add_corner_label(prs.slides[idx], label)
    rebuild_slide_11(prs.slides[10])
    prs.save(PPT)
    print(PPT)


if __name__ == "__main__":
    main()
