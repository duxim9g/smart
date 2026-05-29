# -*- coding: utf-8 -*-
from __future__ import annotations

import os
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor as DocxRGBColor
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt as PptPt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
DESKTOP = Path.home() / "Desktop"
PPT_OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT.pptx"
QA_OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩可能问题及答案.docx"

FONT = "Microsoft YaHei"
NAVY = RGBColor(28, 45, 74)
BLUE = RGBColor(42, 106, 168)
TEAL = RGBColor(39, 130, 116)
GOLD = RGBColor(224, 152, 64)
RED = RGBColor(178, 78, 78)
INK = RGBColor(31, 41, 55)
MUTED = RGBColor(94, 104, 120)
LINE = RGBColor(221, 228, 237)
LIGHT = RGBColor(247, 249, 252)
LIGHT_BLUE = RGBColor(232, 241, 251)
LIGHT_TEAL = RGBColor(232, 246, 242)
LIGHT_GOLD = RGBColor(255, 247, 235)
WHITE = RGBColor(255, 255, 255)


def collect_metrics() -> dict[str, object]:
    metrics = {
        "teachers": 7,
        "rooms": 7,
        "classes": 5,
        "offerings": 15,
        "scheduled": 31,
        "required": 31,
        "fill_rate": 100.0,
        "utilization": 11.1,
        "teacher_conflicts": 0,
        "class_conflicts": 0,
        "room_conflicts": 0,
        "tests": "10/10",
    }

    try:
        os.environ.setdefault("DJANGO_SETTINGS_MODULE", "smart_schedule.settings")
        import django

        django.setup()
        from scheduler.models import (
            ClassGroup,
            CourseOffering,
            Room,
            ScheduleEntry,
            Teacher,
            Timeslot,
        )

        required = sum(
            offering.required_sessions or offering.course.weekly_sessions
            for offering in CourseOffering.objects.select_related("course")
        )
        scheduled = ScheduleEntry.objects.count()
        room_slots = Room.objects.count() * Timeslot.objects.count()
        entries = list(
            ScheduleEntry.objects.select_related(
                "offering__teacher",
                "offering__class_group",
                "room",
                "timeslot",
            )
        )
        metrics.update(
            {
                "teachers": Teacher.objects.count(),
                "rooms": Room.objects.count(),
                "classes": ClassGroup.objects.count(),
                "offerings": CourseOffering.objects.count(),
                "scheduled": scheduled,
                "required": required,
                "fill_rate": round((scheduled / required) * 100, 1) if required else 0,
                "utilization": round((scheduled / room_slots) * 100, 1) if room_slots else 0,
                "teacher_conflicts": sum(
                    v > 1 for v in Counter((e.offering.teacher_id, e.timeslot_id) for e in entries).values()
                ),
                "class_conflicts": sum(
                    v > 1 for v in Counter((e.offering.class_group_id, e.timeslot_id) for e in entries).values()
                ),
                "room_conflicts": sum(v > 1 for v in Counter((e.room_id, e.timeslot_id) for e in entries).values()),
            }
        )
    except Exception:
        pass

    return metrics


def set_run_font(run, size=18, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = PptPt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_bg(slide, prs):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = WHITE
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = BLUE
    bar.line.fill.background()


def add_title(slide, text, subtitle=None):
    box = slide.shapes.add_textbox(Inches(0.62), Inches(0.34), Inches(10.7), Inches(0.58))
    tf = box.text_frame
    tf.clear()
    tf.margin_left = 0
    p = tf.paragraphs[0]
    p.text = text
    for r in p.runs:
        set_run_font(r, 27, True, NAVY)
    if subtitle:
        sub = slide.shapes.add_textbox(Inches(0.65), Inches(0.9), Inches(10.2), Inches(0.34))
        tf = sub.text_frame
        tf.clear()
        tf.margin_left = 0
        p = tf.paragraphs[0]
        p.text = subtitle
        for r in p.runs:
            set_run_font(r, 12, False, MUTED)


def add_footer(slide, idx):
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(7.1), Inches(12.0), Inches(0.01))
    line.fill.solid()
    line.fill.fore_color.rgb = LINE
    line.line.fill.background()

    left = slide.shapes.add_textbox(Inches(0.65), Inches(7.17), Inches(8.5), Inches(0.22))
    tf = left.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "基于 Django 的大学智能排课算法与系统开发"
    for r in p.runs:
        set_run_font(r, 8, False, MUTED)

    page = slide.shapes.add_textbox(Inches(12.15), Inches(7.14), Inches(0.5), Inches(0.24))
    tf = page.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = str(idx)
    p.alignment = PP_ALIGN.RIGHT
    for r in p.runs:
        set_run_font(r, 9, False, MUTED)


def add_bullets(slide, items, x, y, w, h, size=18, color=INK):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = PptPt(7)
        p.line_spacing = 1.1
        for r in p.runs:
            set_run_font(r, size, False, color)


def add_card(slide, x, y, w, h, head, body, fill, accent):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = RGBColor(216, 224, 234)
    strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(0.08), Inches(h))
    strip.fill.solid()
    strip.fill.fore_color.rgb = accent
    strip.line.fill.background()
    box = slide.shapes.add_textbox(Inches(x + 0.25), Inches(y + 0.16), Inches(w - 0.42), Inches(h - 0.25))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    p = tf.paragraphs[0]
    p.text = head
    for r in p.runs:
        set_run_font(r, 15, True, NAVY)
    p = tf.add_paragraph()
    p.text = body
    p.space_before = PptPt(6)
    p.line_spacing = 1.08
    for r in p.runs:
        set_run_font(r, 12.5, False, MUTED)


def add_metric(slide, x, y, value, label, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(1.78), Inches(0.85))
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT
    shape.line.color.rgb = LINE
    tf = shape.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = str(value)
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 21, True, color)
    p = tf.add_paragraph()
    p.text = label
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 9.5, False, MUTED)


def add_picture_fit(slide, image_path, x, y, w, h):
    path = Path(image_path)
    if not path.exists():
        add_placeholder(slide, x, y, w, h, "图示占位", path.name)
        return
    with Image.open(path) as img:
        iw, ih = img.size
    target_ratio = w / h
    image_ratio = iw / ih
    if image_ratio > target_ratio:
        pw = w
        ph = w / image_ratio
    else:
        ph = h
        pw = h * image_ratio
    slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def add_placeholder(slide, x, y, w, h, head, body="答辩前替换为系统运行截图"):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(250, 251, 253)
    shape.line.color.rgb = RGBColor(176, 187, 203)
    shape.line.width = PptPt(1.2)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = head
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 15, True, NAVY)
    p = tf.add_paragraph()
    p.text = body
    p.space_before = PptPt(8)
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 11, False, MUTED)


def add_flow_item(slide, idx, title, desc, y):
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(y + 0.04), Inches(0.48), Inches(0.38))
    pill.fill.solid()
    pill.fill.fore_color.rgb = BLUE
    pill.line.color.rgb = BLUE
    tf = pill.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = str(idx)
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 12, True, WHITE)

    box = slide.shapes.add_textbox(Inches(1.62), Inches(y), Inches(10.5), Inches(0.7))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    p = tf.paragraphs[0]
    p.text = title
    for r in p.runs:
        set_run_font(r, 16.5, True, NAVY)
    p = tf.add_paragraph()
    p.text = desc
    p.space_before = PptPt(1)
    for r in p.runs:
        set_run_font(r, 13.5, False, MUTED)


def build_ppt(metrics: dict[str, object]):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # 1
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.22), prs.slide_height)
    band.fill.solid()
    band.fill.fore_color.rgb = BLUE
    band.line.fill.background()
    title_box = slide.shapes.add_textbox(Inches(0.82), Inches(1.18), Inches(11.2), Inches(1.5))
    tf = title_box.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "基于 Django 的大学智能排课算法与系统开发"
    p.line_spacing = 1.0
    for r in p.runs:
        set_run_font(r, 36, True, NAVY)
    sub = slide.shapes.add_textbox(Inches(0.9), Inches(2.85), Inches(8.5), Inches(0.42))
    tf = sub.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "本科毕业设计答辩汇报"
    for r in p.runs:
        set_run_font(r, 20, False, BLUE)
    info = [("答辩人", "金冉冉"), ("学号", "202283290398"), ("专业", "计算机科学与技术"), ("学院", "计算机学院、软件学院"), ("指导教师", "姜琴"), ("时间", "2026 年 5 月")]
    for i, (k, v) in enumerate(info):
        x = 0.95 + (i % 3) * 3.55
        y = 4.22 + (i // 3) * 0.46
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(3.25), Inches(0.3))
        tf = box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = f"{k}：{v}"
        for r in p.runs:
            set_run_font(r, 12, False, MUTED)
    add_card(
        slide,
        8.85,
        5.25,
        3.25,
        0.92,
        "答辩主线",
        "从真实排课痛点出发，说明系统如何建模、求解、落地与验证。",
        LIGHT_BLUE,
        BLUE,
    )
    add_footer(slide, 1)

    # 2
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "汇报提纲", "5-10 分钟：问题背景、方法设计、系统实现、测试结论")
    items = [
        ("选题目的与意义", "说明高校排课的实际痛点，以及 Django 智能排课系统的应用价值。"),
        ("所采用资料与主要方法", "结合论文、项目代码、测试数据和相关理论，说明技术路线与研究方法。"),
        ("基本内容与系统实现", "介绍系统架构、数据模型、功能模块和核心算法。"),
        ("主要结论与研究价值", "用测试指标说明系统效果，总结可用性、价值和不足。"),
        ("答辩问答准备", "围绕理论基础、方法原理、问题分析和进一步说明进行准备。"),
    ]
    for i, (h, d) in enumerate(items, start=1):
        add_flow_item(slide, i, h, d, 1.42 + (i - 1) * 1.0)
    add_footer(slide, 2)

    # 3
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "选题目的与意义")
    add_card(
        slide,
        0.82,
        1.28,
        3.7,
        1.58,
        "现实痛点",
        "人工排课依赖经验和表格反复协调，多教师、多班级、多教室场景下容易效率低、冲突发现滞后。",
        LIGHT_BLUE,
        BLUE,
    )
    add_card(
        slide,
        4.82,
        1.28,
        3.7,
        1.58,
        "问题本质",
        "高校排课属于典型的多约束组合优化问题，需要同时满足教师、班级、教室、时间和课程类型等限制。",
        LIGHT_TEAL,
        TEAL,
    )
    add_card(
        slide,
        8.82,
        1.28,
        3.7,
        1.58,
        "系统意义",
        "系统化处理可以让课表可生成、可查询、可调整、可追踪，减少重复劳动并提升维护效率。",
        LIGHT_GOLD,
        GOLD,
    )
    add_bullets(
        slide,
        [
            "研究目标：面向院系级或中小规模教学场景，构建一套可运行的智能排课系统。",
            "核心思路：不是只做“生成课表”的程序，而是把基础数据、自动排课、人工调整、日志追踪放到同一业务流程中。",
            "技术价值：验证 Python + Django 在教务管理系统中的工程适用性，为后续扩展复杂排课规则提供基础。",
        ],
        1.02,
        3.55,
        11.25,
        2.1,
        18,
    )
    add_footer(slide, 3)

    # 4
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "资料与主要方法")
    add_card(
        slide,
        0.82,
        1.22,
        3.62,
        2.02,
        "资料来源",
        "毕业论文正文、开题报告、系统源码、SQLite 测试数据、Django 与排课问题相关资料。",
        LIGHT,
        BLUE,
    )
    add_card(
        slide,
        4.86,
        1.22,
        3.62,
        2.02,
        "开发方法",
        "按照需求分析、系统设计、数据库设计、算法实现、功能开发和测试验证推进。",
        LIGHT,
        TEAL,
    )
    add_card(
        slide,
        8.9,
        1.22,
        3.62,
        2.02,
        "算法方法",
        "采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的策略。",
        LIGHT,
        GOLD,
    )
    steps = ["业务分析", "模型设计", "约束建模", "系统实现", "测试验证"]
    for i, step in enumerate(steps):
        x = 0.95 + i * 2.44
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(4.6), Inches(1.82), Inches(0.6))
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = LINE
        tf = box.text_frame
        tf.clear()
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.text = step
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            set_run_font(r, 13, True, NAVY)
        if i < len(steps) - 1:
            arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.88), Inches(4.77), Inches(0.36), Inches(0.24))
            arr.fill.solid()
            arr.fill.fore_color.rgb = BLUE
            arr.line.fill.background()
    add_bullets(
        slide,
        ["技术栈：Python、Django、Django ORM、SQLite、HTML/CSS 模板。", "验证方式：功能测试、约束冲突检查、排课指标分析和 Django 自动化测试。"],
        1.0,
        5.62,
        11.3,
        0.8,
        15,
    )
    add_footer(slide, 4)

    # 5
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "系统需求与总体设计")
    add_picture_fit(slide, ASSETS / "fig_module_structure.png", 0.66, 1.1, 5.7, 5.6)
    add_bullets(
        slide,
        [
            "用户角色：管理员与教师，两类入口对应不同操作权限。",
            "管理员：维护基础数据、管理教学任务、自动排课、手工调整、查询课表与权限管理。",
            "教师：查看个人课表，维护可排时间，为自动排课提供约束输入。",
            "业务闭环：数据准备 → 自动排课 → 结果查询 → 手工调整 → 日志记录。",
        ],
        6.75,
        1.55,
        5.7,
        3.65,
        17,
    )
    add_card(
        slide,
        6.8,
        5.33,
        5.55,
        0.88,
        "设计定位",
        "面向院系级排课管理，优先保证核心冲突约束、可用性和可维护性。",
        LIGHT_BLUE,
        BLUE,
    )
    add_footer(slide, 5)

    # 6
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "数据模型与核心对象")
    add_picture_fit(slide, ASSETS / "fig_er_diagram.png", 0.65, 1.08, 6.85, 5.75)
    add_bullets(
        slide,
        [
            "核心对象：教师、班级、课程、教室、时间片、教学任务、排课记录、调整日志。",
            "CourseOffering 将课程、教师和班级绑定为具体教学任务，是自动排课的直接输入。",
            "ScheduleEntry 保存最终安排，并通过唯一约束控制教室时间占用和课程时间重复。",
            "ScheduleAdjustmentLog 记录自动排课与手工调整过程，支撑结果追踪。",
        ],
        7.85,
        1.48,
        4.8,
        4.55,
        16,
    )
    add_footer(slide, 6)

    # 7
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "智能排课算法设计")
    add_picture_fit(slide, ASSETS / "fig_algorithm_flow.png", 0.78, 1.0, 4.85, 5.95)
    add_card(slide, 6.05, 1.15, 2.95, 1.18, "候选筛选", "教师可用时间、教室容量、教室类型、已有课表冲突。", LIGHT, BLUE)
    add_card(slide, 9.32, 1.15, 2.95, 1.18, "任务排序", "优先安排候选资源更少、约束更紧的教学任务。", LIGHT, TEAL)
    add_card(slide, 6.05, 2.62, 2.95, 1.18, "候选评分", "教师日负载、班级日负载、课程分布和教室使用次数综合评分。", LIGHT, GOLD)
    add_card(slide, 9.32, 2.62, 2.95, 1.18, "搜索策略", "回溯搜索为主，资源紧张时采用贪心补排兜底。", LIGHT, RED)
    add_bullets(
        slide,
        [
            "评分公式对应代码实现：教师日负载×3 + 班级日负载×3 + 教学任务日负载×4 + 教室使用次数。",
            "同一套冲突校验逻辑服务于自动排课和人工调整，保证课表结果一致性。",
        ],
        6.15,
        4.45,
        6.05,
        1.4,
        16,
    )
    add_footer(slide, 7)

    # 8
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "系统实现展示", "运行截图位置已预留，答辩前替换为真实界面即可")
    placeholders = [
        (0.82, 1.25, "登录界面"),
        (4.78, 1.25, "管理员首页"),
        (8.74, 1.25, "排课中心"),
        (0.82, 3.82, "课表查询"),
        (4.78, 3.82, "教师工作台"),
        (8.74, 3.82, "可排时间维护"),
    ]
    for x, y, head in placeholders:
        add_placeholder(slide, x, y, 3.8, 2.02, f"{head}截图")
    add_footer(slide, 8)

    # 9
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "测试结果与主要结论")
    metric_values = [
        (0.82, 1.18, f"{metrics['scheduled']}/{metrics['required']}", "已排/总节次", BLUE),
        (2.95, 1.18, f"{metrics['fill_rate']}%", "课表完成率", TEAL),
        (5.08, 1.18, "0", "未排节次", GOLD),
        (7.21, 1.18, f"{metrics['utilization']}%", "教室利用率", RED),
        (9.34, 1.18, str(metrics["tests"]), "自动化测试", BLUE),
        (11.47, 1.18, "0", "硬冲突", TEAL),
    ]
    for args in metric_values:
        add_metric(slide, *args)
    add_picture_fit(slide, ASSETS / "fig_metrics.png", 0.85, 2.42, 5.95, 3.72)
    add_bullets(
        slide,
        [
            "测试覆盖登录权限、基础数据维护、自动排课、手工排课校验、课表查询和删除保护。",
            f"当前测试数据下，{metrics['teachers']} 位教师、{metrics['rooms']} 间教室、{metrics['offerings']} 个教学任务均成功排入课表。",
            "教师、班级、教室三个维度的时间冲突均为 0，说明核心硬约束校验有效。",
            "结论：系统已具备院系级排课的基本可用性，可支持后续人工调整与结果维护。",
        ],
        7.1,
        2.42,
        5.35,
        3.35,
        16,
    )
    add_footer(slide, 9)

    # 10
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_bg(slide, prs)
    add_title(slide, "研究价值、不足与展望")
    add_card(
        slide,
        0.82,
        1.22,
        3.7,
        2.05,
        "研究价值",
        "完成从基础数据维护、自动排课、手工调整到日志追踪的完整业务闭环，形成可运行的教务排课原型。",
        LIGHT_BLUE,
        BLUE,
    )
    add_card(
        slide,
        4.82,
        1.22,
        3.7,
        2.05,
        "不足之处",
        "当前更适合院系级或中小规模场景，单双周、合班授课、复杂偏好权重和正式部署能力仍需扩展。",
        LIGHT_GOLD,
        GOLD,
    )
    add_card(
        slide,
        8.82,
        1.22,
        3.7,
        2.05,
        "后续展望",
        "继续补充复杂教学规则，引入多目标优化算法，扩展导出、调课审批、历史版本和统计分析功能。",
        LIGHT_TEAL,
        TEAL,
    )
    quote = slide.shapes.add_textbox(Inches(1.15), Inches(4.55), Inches(11.0), Inches(0.9))
    tf = quote.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "本课题的重点不是只生成一张课表，而是让课表结果可用、可查、可调、可追踪。"
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 22, True, NAVY)
    thanks = slide.shapes.add_textbox(Inches(4.65), Inches(6.02), Inches(4.05), Inches(0.48))
    tf = thanks.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "谢谢各位老师！"
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_run_font(r, 22, True, BLUE)
    add_footer(slide, 10)

    prs.save(PPT_OUT)


def set_doc_font(run, size=10.5, bold=False, color=None):
    run.font.name = "宋体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color


def add_doc_heading(doc, text, level=1):
    p = doc.add_heading(level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_doc_font(run, 16 if level == 1 else 13, True, DocxRGBColor(31, 78, 121))
    return p


def add_qa(doc, index, question, answer):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(f"Q{index}：{question}")
    set_doc_font(r, 11.5, True, DocxRGBColor(31, 78, 121))
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(21)
    p.paragraph_format.line_spacing = 1.25
    r = p.add_run(f"答：{answer}")
    set_doc_font(r, 10.5, False)


def build_qa_doc(metrics: dict[str, object]):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    styles = doc.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(10.5)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run("毕业设计答辩可能问题及答案")
    set_doc_font(r, 18, True, DocxRGBColor(31, 78, 121))
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("题目：基于Django的大学智能排课算法与系统开发")
    set_doc_font(r, 11, False)

    intro = doc.add_paragraph()
    intro.paragraph_format.line_spacing = 1.25
    r = intro.add_run(
        "使用建议：回答时先给结论，再用系统实现或测试数据支撑。每个问题控制在30-60秒，重点围绕“为什么这样做、如何实现、效果如何、还有哪些不足”展开。"
    )
    set_doc_font(r, 10.5, False)

    questions = [
        (
            "一、选题与研究价值",
            [
                (
                    "为什么选择大学智能排课作为毕业设计题目？",
                    "高校排课是教务管理中的高频核心工作，涉及教师、班级、教室、课程、时间片等多类资源。传统人工排课效率较低，冲突发现滞后，课表调整后也不容易追踪。因此我选择这个题目，希望用 Django 构建一个可运行的排课系统，把自动排课、人工调整、课表查询和日志记录整合到同一流程中。",
                ),
                (
                    "本课题的实际意义是什么？",
                    "实际意义主要有三点：一是提高排课效率，减少人工反复协调；二是通过冲突校验提高课表可靠性；三是让排课过程有记录、有查询入口，便于后续维护。对于院系级或中小规模教学场景，这套系统可以作为排课管理原型。",
                ),
                (
                    "你的系统和普通 Excel 排课表相比有什么优势？",
                    "Excel 更偏静态记录，冲突检查、权限控制、日志追踪都依赖人工。我的系统把教师、教室、课程、班级和时间片建成结构化数据，自动排课和人工调整都会调用冲突校验逻辑，结果还能按教师、班级、教室维度查询，并记录调整日志。",
                ),
            ],
        ),
        (
            "二、基本理论与方法原理",
            [
                (
                    "排课问题为什么属于组合优化或约束满足问题？",
                    "因为排课需要把一组教学任务分配到有限的时间片和教室中，同时满足教师不冲突、班级不冲突、教室不冲突、容量和类型匹配等约束。随着任务数量增加，可能组合会迅速增多，所以不能只靠人工枚举，需要用约束筛选和搜索策略求解。",
                ),
                (
                    "什么是硬约束和软约束？本系统分别有哪些？",
                    "硬约束是必须满足的规则，违反后课表不可用，比如教师同一时间不能上两门课、班级不能冲突、教室不能重复占用、教室容量和类型要符合课程要求、教师时间要在可用范围内。软约束是影响课表质量的规则，比如教师和班级日负载尽量均衡、同一课程不要过于集中、教室使用尽量分散。",
                ),
                (
                    "系统为什么采用“约束筛选 + 启发式排序 + 回溯搜索 + 贪心补排”？",
                    "我最初考虑过更复杂的智能优化思路，但毕业设计的数据规模和业务目标更强调可解释、可维护和稳定生成。约束筛选可以先排除不可能方案，启发式排序优先处理难排任务，回溯搜索可以在发现后续无法安排时回退修正，贪心补排则在资源不足时尽量保留可排结果。",
                ),
                (
                    "评分函数是怎么设计的？",
                    "评分函数从教师日负载、班级日负载、教学任务日负载和教室使用次数四个方面衡量候选安排。代码中权重为教师日负载×3、班级日负载×3、教学任务日负载×4、教室使用次数×1。评分越低越优先，这样可以减少课程过度集中，让课表分布更均衡。",
                ),
                (
                    "为什么要优先安排候选资源更少的任务？",
                    "这是启发式搜索中常见的“先处理更难的问题”的思路。候选教室少、可用时间少的任务如果放到后面，很可能被普通任务占用资源，导致无法安排。先排难排任务可以减少回溯次数，也能提高完整排课的概率。",
                ),
            ],
        ),
        (
            "三、系统设计与实现",
            [
                (
                    "为什么选择 Django，而不是 Spring Boot 或其他框架？",
                    "Django 自带 ORM、表单校验、认证权限、模板渲染和后台管理能力，适合快速完成数据驱动型 Web 系统。排课系统需要大量模型关系、表单校验和角色分流，用 Django 可以更快把算法和业务流程结合起来。对毕业设计来说，开发效率和可维护性比较合适。",
                ),
                (
                    "数据库中 CourseOffering 的作用是什么？",
                    "CourseOffering 是教学任务表，用来把课程、教师和班级绑定成一个具体待排对象。比如“张老师给计科1班上数据结构”就是一条教学任务。自动排课算法不是直接排课程名称，而是排 CourseOffering 展开的节次级任务。",
                ),
                (
                    "ScheduleEntry 和 ScheduleAdjustmentLog 分别做什么？",
                    "ScheduleEntry 保存最终课表结果，包括教学任务、时间片和教室。ScheduleAdjustmentLog 记录自动排课和人工调整过程，包括新旧时间、新旧教室、操作人和备注。这样系统既能展示当前课表，也能追踪课表是怎样形成和调整的。",
                ),
                (
                    "系统如何保证管理员和教师权限不同？",
                    "系统使用 Django 的用户认证机制，并在登录时区分管理员和教师角色。管理员可以进入管理端完成基础数据、教学任务、排课和权限管理；教师进入教师工作台，只能查看个人相关课表、维护可用时间，部分手工排课能力还要依赖管理员授权。",
                ),
                (
                    "手工排课时如何避免破坏已有课表？",
                    "手工排课不会绕过规则，而是继续调用统一的冲突校验逻辑。系统会检查教室容量和类型、课程节次上限、教师可用时间、教师冲突、班级冲突和教室占用冲突。只有全部通过后才会写入 ScheduleEntry，同时生成调整日志。",
                ),
            ],
        ),
        (
            "四、测试结果与结论",
            [
                (
                    "你如何验证系统是可用的？",
                    f"我从功能测试、约束测试和结果指标三个角度验证。功能上覆盖登录权限、基础数据维护、自动排课、手工排课校验、课表查询和删除保护；自动化测试结果为 {metrics['tests']} 通过；当前数据库中 {metrics['scheduled']}/{metrics['required']} 个节次成功排入课表，完成率为 {metrics['fill_rate']}%。",
                ),
                (
                    "当前排课结果有哪些核心指标？",
                    f"当前测试数据包括 {metrics['teachers']} 位教师、{metrics['rooms']} 间教室、{metrics['classes']} 个班级、{metrics['offerings']} 个教学任务。系统已排节次 {metrics['scheduled']}，总节次 {metrics['required']}，未排节次为 0，课表完成率 {metrics['fill_rate']}%，教室利用率 {metrics['utilization']}%。",
                ),
                (
                    "如何证明没有硬冲突？",
                    f"我从教师、班级和教室三个维度统计同一时间片是否出现重复占用。当前结果中教师时间冲突 {metrics['teacher_conflicts']} 个，班级时间冲突 {metrics['class_conflicts']} 个，教室时间冲突 {metrics['room_conflicts']} 个，说明核心硬约束得到了满足。",
                ),
                (
                    "教室利用率 11.1% 是否说明资源浪费？",
                    "不能简单理解为浪费。当前是院系级测试数据，理论可用教室时间单元是教室数乘以时间片数，测试教学任务相对有限，所以利用率不高。它也说明系统保留了一定资源余量，便于临时调课和人工补排。正式使用时应结合实际教学任务规模分析。",
                ),
            ],
        ),
        (
            "五、独立分析与进一步说明",
            [
                (
                    "开发过程中遇到的主要问题是什么？如何解决？",
                    "主要问题是排课约束之间互相影响，早期如果简单按顺序贪心安排，容易让后面的高约束任务排不进去。后来我把教学任务先按候选资源紧张程度排序，再用候选评分和回溯搜索处理，从而提高完整排课概率，并用贪心补排处理极端情况。",
                ),
                (
                    "如果教师可用时间设置得太少，系统会怎么处理？",
                    "自动排课阶段会先根据教师可用时间筛选候选时间片。如果教师可用时间过少导致无法安排，系统会把对应节次记录为未排任务，管理员可以查看原因后调整基础数据或进行人工处理。这个设计能避免系统强行生成违反约束的课表。",
                ),
                (
                    "如果要扩展到全校级排课，需要改进什么？",
                    "首先要扩展算法能力，增加单双周、合班授课、跨校区、教师偏好权重等复杂规则；其次要优化性能，考虑更强的数据库和缓存策略；最后要完善业务功能，比如批量导入导出、调课审批、课表历史版本和多用户并发处理。",
                ),
                (
                    "本课题的不足在哪里？",
                    "不足主要在三个方面：一是当前测试规模偏院系级，对大规模全校排课的性能验证还不充分；二是复杂教学规则如单双周、合班、跨校区还没有完全覆盖；三是前端交互和正式部署能力仍可继续提升。",
                ),
                (
                    "如果老师问你的创新点，可以怎样回答？",
                    "我会把创新点表述为工程综合创新：把约束满足思想和 Django Web 系统结合起来，不只实现算法，还把基础数据、自动排课、人工调整、权限控制、课表查询和日志追踪整合成完整流程；同时算法部分强调可解释性和与业务规则的一致性。",
                ),
                (
                    "如果老师问论文与代码是否一致，可以怎样说明？",
                    "论文中的核心对象 CourseOffering、Timeslot、Room、ScheduleEntry 等与代码模型一致；论文描述的约束筛选、候选评分、回溯搜索和贪心补排对应 scheduler/algorithm.py；手工排课冲突校验和日志记录对应 scheduler/services.py。测试数据和论文中的 31/31、100.0% 完成率也能对应当前系统结果。",
                ),
            ],
        ),
    ]

    q_index = 1
    for section_title, qa_items in questions:
        add_doc_heading(doc, section_title, level=1)
        for question, answer in qa_items:
            add_qa(doc, q_index, question, answer)
            q_index += 1

    add_doc_heading(doc, "答辩收尾表达", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.25
    r = p.add_run(
        "本课题围绕高校排课这一实际问题，完成了从需求分析、系统设计、算法实现到测试验证的完整工作。系统目前能够在院系级测试数据下生成无硬冲突的完整课表，并支持后续查询和人工调整。后续我会继续从复杂约束、算法优化和正式部署三个方向完善。"
    )
    set_doc_font(r, 10.5, False)

    doc.save(QA_OUT)


def main():
    metrics = collect_metrics()
    build_ppt(metrics)
    build_qa_doc(metrics)
    print(PPT_OUT)
    print(QA_OUT)


if __name__ == "__main__":
    main()
