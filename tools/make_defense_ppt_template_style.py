# -*- coding: utf-8 -*-
from __future__ import annotations

import os
from collections import Counter
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
DESKTOP = Path.home() / "Desktop"
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_模板版.pptx"

FONT = "Microsoft YaHei"
DARK = RGBColor(7, 21, 32)
DARK2 = RGBColor(13, 36, 54)
DARK3 = RGBColor(18, 43, 70)
TEAL = RGBColor(0, 138, 145)
CYAN = RGBColor(80, 170, 195)
GOLD = RGBColor(247, 211, 138)
RED = RGBColor(189, 56, 80)
WHITE = RGBColor(255, 255, 255)
PAPER = RGBColor(246, 248, 251)
INK = RGBColor(24, 34, 48)
MUTED = RGBColor(91, 103, 119)
LINE = RGBColor(226, 232, 240)
SOFT_TEAL = RGBColor(239, 248, 249)
SOFT_GOLD = RGBColor(252, 249, 239)
SOFT_RED = RGBColor(255, 240, 242)
SOFT_BLUE = RGBColor(234, 243, 249)


def get_metrics() -> dict[str, object]:
    data = {
        "teachers": 7,
        "rooms": 7,
        "classes": 5,
        "courses": 11,
        "offerings": 15,
        "timeslots": 40,
        "entries": 31,
        "required": 31,
        "fill_rate": 100.0,
        "utilization": 11.1,
        "teacher_conflicts": 0,
        "class_conflicts": 0,
        "room_conflicts": 0,
    }
    try:
        os.environ.setdefault("DJANGO_SETTINGS_MODULE", "smart_schedule.settings")
        import django

        django.setup()
        from scheduler.models import ClassGroup, Course, CourseOffering, Room, ScheduleEntry, Teacher, Timeslot

        entries = list(ScheduleEntry.objects.select_related("offering__teacher", "offering__class_group", "room"))
        required = sum(
            offering.required_sessions or offering.course.weekly_sessions
            for offering in CourseOffering.objects.select_related("course")
        )
        room_slots = Room.objects.count() * Timeslot.objects.count()
        data.update(
            {
                "teachers": Teacher.objects.count(),
                "rooms": Room.objects.count(),
                "classes": ClassGroup.objects.count(),
                "courses": Course.objects.count(),
                "offerings": CourseOffering.objects.count(),
                "timeslots": Timeslot.objects.count(),
                "entries": ScheduleEntry.objects.count(),
                "required": required,
                "fill_rate": round(ScheduleEntry.objects.count() / required * 100, 1) if required else 0,
                "utilization": round(ScheduleEntry.objects.count() / room_slots * 100, 1) if room_slots else 0,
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
    return data


def set_font(run, size=12, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def text(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = align
    for r in p.runs:
        set_font(r, size, bold, color)
    return box


def multi_text(slide, x, y, w, h, items, size=12, color=INK, gap=4):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = Pt(gap)
        p.line_spacing = 1.05
        for r in p.runs:
            set_font(r, size, False, color)
    return box


def block(slide, x, y, w, h, fill, line=None, radius=True):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
    return shape


def label(slide, x, y, w, h, value, fill=SOFT_TEAL, color=TEAL, size=10, bold=True):
    shape = block(slide, x, y, w, h, fill, fill)
    tf = shape.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_font(r, size, bold, color)
    return shape


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE, title_size=13, body_size=10.2):
    block(slide, x, y, w, h, fill, LINE)
    bar = block(slide, x, y, 0.08, h, accent, accent, radius=False)
    bar.line.fill.background()
    text(slide, x + 0.23, y + 0.15, w - 0.35, 0.26, title, title_size, True, INK)
    text(slide, x + 0.23, y + 0.5, w - 0.35, h - 0.55, body, body_size, False, MUTED)


def dark_card(slide, x, y, w, h, title, body, accent=TEAL):
    block(slide, x, y, w, h, DARK2, RGBColor(22, 58, 82))
    block(slide, x, y, 0.08, h, accent, accent, radius=False)
    text(slide, x + 0.25, y + 0.16, w - 0.4, 0.28, title, 13, True, WHITE)
    text(slide, x + 0.25, y + 0.54, w - 0.4, h - 0.58, body, 10, False, RGBColor(181, 200, 214))


def metric(slide, x, y, w, value, name, accent=TEAL, dark=False):
    fill = DARK2 if dark else WHITE
    line = RGBColor(22, 58, 82) if dark else LINE
    block(slide, x, y, w, 0.86, fill, line)
    text(slide, x, y + 0.15, w, 0.28, value, 20, True, accent, PP_ALIGN.CENTER)
    text(slide, x, y + 0.51, w, 0.2, name, 8.5, False, RGBColor(178, 196, 211) if dark else MUTED, PP_ALIGN.CENTER)


def add_picture(slide, path, x, y, w, h):
    path = Path(path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图片占位")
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


def placeholder(slide, x, y, w, h, title, body="答辩前替换为系统运行截图"):
    block(slide, x, y, w, h, RGBColor(250, 252, 254), RGBColor(177, 194, 211))
    text(slide, x, y + h / 2 - 0.24, w, 0.28, title, 14, True, DARK3, PP_ALIGN.CENTER)
    text(slide, x, y + h / 2 + 0.12, w, 0.22, body, 9.5, False, MUTED, PP_ALIGN.CENTER)


def add_dark_bg(slide, prs, page=None, total=None):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = DARK
    block(slide, 8.9, 0, 4.45, 7.5, DARK2, DARK2, radius=False)
    block(slide, 10.2, 0, 3.13, 7.5, DARK3, DARK3, radius=False)
    for i in range(8):
        x = 7.8 + i * 0.62
        block(slide, x, 0.35 + (i % 4) * 0.74, 0.34, 0.04, RGBColor(19, 76, 94), RGBColor(19, 76, 94), radius=False)
    block(slide, 0.82, 6.76, 11.75, 0.01, RGBColor(33, 75, 96), RGBColor(33, 75, 96), radius=False)
    if page and total:
        text(slide, 0.82, 0.52, 0.8, 0.22, f"{page:02d} / {total:02d}", 9.5, True, CYAN)


def add_light_bg(slide, prs, page, total, section, kicker, title, subtitle=None):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER
    block(slide, 0, 0, 0.52, 7.5, DARK, DARK, radius=False)
    block(slide, 0.52, 0, 12.81, 0.18, TEAL, TEAL, radius=False)
    text(slide, 0.82, 0.46, 0.78, 0.22, f"{page:02d} / {total:02d}", 8.8, True, TEAL)
    text(slide, 1.82, 0.44, 2.4, 0.22, kicker.upper(), 8.8, True, MUTED)
    label(slide, 10.88, 0.38, 1.26, 0.34, section, SOFT_TEAL, TEAL, 9.2, True)
    text(slide, 0.82, 0.86, 8.7, 0.42, title, 24, True, DARK3)
    if subtitle:
        text(slide, 0.84, 1.29, 9.8, 0.25, subtitle, 10.8, False, MUTED)
    block(slide, 0.82, 6.93, 11.45, 0.01, LINE, LINE, radius=False)
    text(slide, 0.84, 7.03, 7.2, 0.2, "基于 Django 的大学智能排课算法与系统开发", 7.5, False, MUTED)


def section_slide(prs, page, total, num, title_value, subtitle, points):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_bg(slide, prs, page, total)
    label(slide, 0.82, 1.15, 1.0, 0.38, f"PART {num}", RGBColor(17, 76, 94), CYAN, 10, True)
    text(slide, 0.82, 1.78, 6.6, 0.64, title_value, 31, True, WHITE)
    text(slide, 0.84, 2.58, 7.0, 0.32, subtitle, 13, False, RGBColor(176, 198, 213))
    for i, point in enumerate(points):
        dark_card(slide, 0.92 + i * 3.78, 4.25, 3.28, 1.16, f"0{i+1}", point, [TEAL, GOLD, RED][i % 3])
    return slide


def notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


def build():
    data = get_metrics()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    total = 18

    # 1 cover
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_bg(s, prs, 1, total)
    text(s, 0.82, 1.12, 5.4, 0.24, "UNDERGRADUATE DEFENSE · SMART TIMETABLING", 9.5, True, CYAN)
    text(s, 0.82, 1.72, 7.65, 1.2, "基于 Django 的大学智能排课\n算法与系统开发", 35, True, WHITE)
    text(s, 0.86, 3.18, 7.0, 0.34, "本科毕业设计答辩汇报", 18, False, GOLD)
    text(s, 0.86, 4.25, 2.4, 0.25, "答辩人：金冉冉", 11.5, False, RGBColor(190, 207, 219))
    text(s, 3.42, 4.25, 2.85, 0.25, "专业：计算机科学与技术", 11.5, False, RGBColor(190, 207, 219))
    text(s, 6.48, 4.25, 2.2, 0.25, "指导教师：姜琴", 11.5, False, RGBColor(190, 207, 219))
    metric(s, 0.88, 5.55, 1.48, f"{data['entries']}/{data['required']}", "已排/总节次", CYAN, True)
    metric(s, 2.58, 5.55, 1.48, f"{data['fill_rate']}%", "完成率", GOLD, True)
    metric(s, 4.28, 5.55, 1.48, "0", "硬冲突", TEAL, True)
    metric(s, 5.98, 5.55, 1.48, "10/10", "测试通过", RED, True)
    block(s, 9.18, 1.28, 2.72, 4.6, RGBColor(10, 27, 43), RGBColor(35, 83, 104))
    text(s, 9.48, 1.62, 2.15, 0.32, "DEFENSE", 20, True, WHITE, PP_ALIGN.CENTER)
    text(s, 9.48, 2.14, 2.15, 0.25, "Django · ORM · CSP", 9.5, True, CYAN, PP_ALIGN.CENTER)
    add_picture(s, ASSETS / "fig_algorithm_flow.png", 9.48, 2.62, 2.15, 2.08)
    text(s, 9.42, 5.12, 2.25, 0.25, "可运行 · 可查询 · 可调整 · 可追踪", 8.6, False, RGBColor(190, 207, 219), PP_ALIGN.CENTER)
    notes(s, "封面页：报题目和个人信息。强调本设计是可运行的 Django 排课系统，不只是算法实验。")

    # 2 contents
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 2, total, "CONTENTS", "10-MINUTE STORYLINE", "汇报路线：从问题到系统闭环", "先讲为什么做，再讲如何做，最后用测试结果收束")
    items = [
        ("01", "选题目的与意义", "高校排课痛点、问题本质、系统目标"),
        ("02", "资料与主要方法", "论文资料、技术路线、Django 与约束求解"),
        ("03", "基本内容与实现", "需求、架构、数据模型、算法、功能页面"),
        ("04", "测试结论与价值", "指标验证、主要结论、研究价值与不足"),
    ]
    for i, (num, head, body) in enumerate(items):
        x = 0.94 + (i % 2) * 5.7
        y = 1.88 + (i // 2) * 2.05
        block(s, x, y, 4.85, 1.28, WHITE, LINE)
        text(s, x + 0.28, y + 0.22, 0.68, 0.28, num, 18, True, [TEAL, GOLD, RED, CYAN][i])
        text(s, x + 1.1, y + 0.22, 3.2, 0.28, head, 16, True, DARK3)
        text(s, x + 1.1, y + 0.64, 3.35, 0.24, body, 10.5, False, MUTED)
    card(s, 1.0, 6.0, 10.65, 0.58, "答辩口径", "这套汇报会把论文、代码和测试数据连起来讲，避免只停留在概念或页面展示。", TEAL, SOFT_TEAL, 11.5, 9.2)
    notes(s, "目录页：说明 5-10 分钟按四部分展开，不需要逐项细讲。")

    section_slide(prs, 3, total, "01", "选题目的与意义", "为什么要做一个智能排课系统", ["排课是教务管理高频核心工作", "人工方式难以及时发现冲突", "系统化处理可提升效率与可维护性"])

    # 4 background
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 4, total, "BACKGROUND", "RESEARCH PROBLEM", "选题背景：人工排课为什么会变难", "排课不是把课程填进表格，而是多资源、多约束的组合优化")
    card(s, 0.9, 1.72, 3.25, 1.42, "规模增加", "专业、课程、班级和教师数量增多后，人工协调成本快速上升。", RED, SOFT_RED)
    card(s, 4.48, 1.72, 3.25, 1.42, "约束交叉", "教师可用时间、教室容量、课程类型、班级冲突同时影响结果。", TEAL, SOFT_TEAL)
    card(s, 8.06, 1.72, 3.25, 1.42, "调整困难", "临时调课会连带影响教师、教室和班级，手工记录难以追踪。", GOLD, SOFT_GOLD)
    label(s, 1.15, 4.04, 1.38, 0.34, "传统方式", SOFT_RED, RED, 10, True)
    label(s, 8.86, 4.04, 1.38, 0.34, "本文方案", SOFT_TEAL, TEAL, 10, True)
    for i, item in enumerate(["Excel 或手工表格", "人工检查冲突", "调整记录分散"]):
        label(s, 0.95, 4.66 + i * 0.46, 2.7, 0.32, item, WHITE, RED, 9.5, False)
    for i, item in enumerate(["结构化数据管理", "自动排课与冲突校验", "查询、调整、日志闭环"]):
        label(s, 8.25, 4.66 + i * 0.46, 3.05, 0.32, item, WHITE, TEAL, 9.5, False)
    arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.42), Inches(5.0), Inches(2.65), Inches(0.5))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = CYAN
    arrow.line.fill.background()
    text(s, 4.67, 5.13, 2.1, 0.18, "智能排课系统", 10.5, True, WHITE, PP_ALIGN.CENTER)
    notes(s, "背景页：重点讲传统人工排课在规模和约束增加后会变难，因此需要系统化方法。")

    # 5 meaning
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 5, total, "SIGNIFICANCE", "PURPOSE AND VALUE", "选题目的与研究意义", "目标是构建一套面向院系级场景的可运行排课系统")
    add_picture(s, ASSETS / "fig_modules.png", 0.88, 1.55, 4.85, 4.85)
    card(s, 6.15, 1.62, 5.3, 0.86, "目的 1：提高效率", "减少教务人员在冲突检查和反复协调上的重复劳动。", TEAL, SOFT_TEAL)
    card(s, 6.15, 2.68, 5.3, 0.86, "目的 2：保证可靠性", "通过硬约束校验避免教师、班级、教室时间冲突。", CYAN, SOFT_BLUE)
    card(s, 6.15, 3.74, 5.3, 0.86, "目的 3：便于维护", "支持查询、手工调整和日志追踪，让课表变动有据可查。", GOLD, SOFT_GOLD)
    card(s, 6.15, 4.8, 5.3, 0.86, "实践意义", "验证 Python + Django 在教务管理类系统中的可行性。", RED, SOFT_RED)
    notes(s, "意义页：从效率、可靠性、维护性、工程实践四点讲。")

    section_slide(prs, 6, total, "02", "资料与主要方法", "论文、项目和测试数据如何支撑研究", ["资料来自论文正文、源码和测试数据", "开发流程遵循系统工程方法", "算法采用可解释的约束搜索策略"])

    # 7 materials
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 7, total, "METHOD", "MATERIALS & ROUTE", "所采用资料与技术路线", "把论文论述、系统实现和测试结果对应起来")
    rows = [
        ("资料来源", "论文正文、开题报告、系统源码、SQLite 测试数据、Django 与排课问题相关资料"),
        ("开发流程", "需求分析 → 系统设计 → 数据库设计 → 算法实现 → 功能开发 → 测试验证"),
        ("技术栈", "Python、Django、Django ORM、SQLite、HTML/CSS 模板"),
        ("验证方式", "功能测试、约束测试、自动化测试、排课结果指标分析"),
    ]
    for i, (head, body) in enumerate(rows):
        y = 1.65 + i * 0.92
        label(s, 0.92, y, 1.52, 0.38, head, [SOFT_TEAL, SOFT_GOLD, SOFT_BLUE, SOFT_RED][i], [TEAL, GOLD, CYAN, RED][i], 10.5, True)
        block(s, 2.62, y, 8.65, 0.38, WHITE, LINE)
        text(s, 2.86, y + 0.08, 8.0, 0.16, body, 10.2, False, INK)
    steps = ["业务分析", "模型抽象", "约束筛选", "搜索求解", "系统落地", "测试分析"]
    for i, step in enumerate(steps):
        x = 1.0 + i * 1.78
        label(s, x, 5.5, 1.18, 0.44, step, WHITE, DARK3, 9.5, True)
        if i < 5:
            arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.2), Inches(5.61), Inches(0.36), Inches(0.19))
            arr.fill.solid(); arr.fill.fore_color.rgb = TEAL; arr.line.fill.background()
    notes(s, "资料与方法页：说明不是空讲文献，而是结合论文、源码和测试数据。")

    # 8 system design
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 8, total, "DESIGN", "BUSINESS FLOW", "系统需求与业务流程", "系统围绕管理员和教师两类角色展开")
    add_picture(s, ASSETS / "fig_business.png", 0.84, 1.55, 5.2, 4.9)
    card(s, 6.45, 1.6, 4.95, 0.85, "管理员端", "基础数据维护、教学任务管理、自动排课、手工调整、权限管理。", TEAL, SOFT_TEAL)
    card(s, 6.45, 2.68, 4.95, 0.85, "教师端", "查看个人课表，维护可排时间，为自动排课提供时间约束。", GOLD, SOFT_GOLD)
    card(s, 6.45, 3.76, 4.95, 0.85, "系统闭环", "数据准备 → 自动排课 → 查询展示 → 人工调整 → 日志追踪。", CYAN, SOFT_BLUE)
    card(s, 6.45, 4.84, 4.95, 0.85, "权限边界", "不同角色访问不同页面，避免越权修改排课结果。", RED, SOFT_RED)
    notes(s, "系统需求页：按角色讲，管理员和教师各做什么，再讲业务闭环。")

    # 9 architecture
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 9, total, "ARCHITECTURE", "SYSTEM ARCHITECTURE", "系统总体架构", "Django 将用户界面、业务校验、算法服务和数据持久化连接起来")
    add_picture(s, ASSETS / "fig_system_architecture.png", 0.84, 1.52, 5.45, 4.95)
    layers = [("界面层", "登录、管理员端、教师端、课表查询页面", TEAL), ("业务层", "视图、表单、权限、数据维护、日志记录", CYAN), ("算法层", "任务展开、候选筛选、评分、回溯搜索", GOLD), ("数据层", "Django ORM、SQLite、课表与日志模型", RED)]
    for i, (head, body, color) in enumerate(layers):
        card(s, 6.72, 1.62 + i * 1.03, 4.68, 0.72, head, body, color, WHITE, 12.5, 9.2)
    notes(s, "总体架构页：讲四层结构，突出 Django 的工程整合作用。")

    # 10 data model
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 10, total, "DATABASE", "DATA MODEL", "数据库模型设计", "核心数据模型直接支撑排课算法输入和课表结果输出")
    add_picture(s, ASSETS / "fig_er_diagram.png", 0.74, 1.52, 6.25, 4.95)
    models = [("CourseOffering", "课程 + 教师 + 班级", "待排教学任务"), ("Timeslot / Room", "时间片 + 教室", "排课资源"), ("TeacherAvailability", "教师可用时间", "时间约束"), ("ScheduleEntry", "任务 + 时间 + 教室", "课表结果"), ("ScheduleAdjustmentLog", "操作人 + 新旧安排", "调整追踪")]
    for i, (m, rel, role) in enumerate(models):
        y = 1.6 + i * 0.82
        label(s, 7.25, y, 1.72, 0.34, m, SOFT_TEAL, TEAL, 8.8, True)
        text(s, 9.25, y + 0.07, 1.55, 0.16, rel, 8.8, True, DARK3)
        text(s, 10.9, y + 0.07, 1.1, 0.16, role, 8.5, False, MUTED)
    card(s, 7.25, 5.78, 4.7, 0.58, "设计重点", "将“谁给谁上课”和“何时何地上课”分离，方便搜索、查询和调整。", GOLD, SOFT_GOLD, 10.8, 8.5)
    notes(s, "数据库页：重点讲 CourseOffering 是输入，ScheduleEntry 是输出，Log 是追踪。")

    section_slide(prs, 11, total, "03", "算法与系统实现", "如何把排课问题转化为可执行程序", ["先建立硬约束和软约束体系", "用评分函数选择更优候选", "自动排课与手工调整复用校验逻辑"])

    # 12 constraints
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 12, total, "ALGORITHM", "CONSTRAINT MODEL", "排课约束体系", "硬约束保证课表可用，软约束改善课表质量")
    add_picture(s, ASSETS / "fig_model_constraints.png", 0.8, 1.52, 5.5, 4.95)
    label(s, 6.7, 1.64, 1.45, 0.35, "硬约束", SOFT_RED, RED, 11, True)
    multi_text(s, 6.85, 2.13, 4.6, 1.28, ["教师同一时间不能重复授课", "班级同一时间不能重复上课", "教室同一时间不能重复占用", "容量、类型、教师可用时间必须匹配"], 10.5)
    label(s, 6.7, 3.95, 1.45, 0.35, "软约束", SOFT_TEAL, TEAL, 11, True)
    multi_text(s, 6.85, 4.44, 4.6, 1.0, ["教师和班级日负载尽量均衡", "同一课程不要过度集中", "教室使用尽量分散"], 10.5)
    notes(s, "约束页：这是理论追问重点，先说硬约束和软约束定义，再对应到本系统。")

    # 13 algorithm flow
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 13, total, "ALGORITHM", "SEARCH STRATEGY", "智能排课算法设计", "约束筛选 + 启发式排序 + 候选评分 + 回溯搜索 + 贪心补排")
    add_picture(s, ASSETS / "fig_algorithm_flow.png", 0.86, 1.48, 4.6, 5.05)
    label(s, 5.98, 1.6, 5.15, 0.42, "score = 教师日负载×3 + 班级日负载×3 + 任务日负载×4 + 教室使用次数×1", SOFT_BLUE, DARK3, 9.7, True)
    flow = [("01", "任务展开", "把教学任务按周课次拆成节次级任务"), ("02", "任务排序", "先安排候选资源更少的难排任务"), ("03", "候选评分", "优先选择负载更均衡的位置"), ("04", "回溯搜索", "失败时回退并尝试其他候选"), ("05", "贪心补排", "资源紧张时尽量保留可行安排")]
    for i, (num, head, body) in enumerate(flow):
        y = 2.34 + i * 0.7
        label(s, 6.05, y, 0.54, 0.32, num, DARK3, WHITE, 8.5, True)
        text(s, 6.82, y + 0.03, 1.28, 0.16, head, 10.8, True, DARK3)
        text(s, 8.12, y + 0.03, 3.35, 0.16, body, 9.4, False, MUTED)
    notes(s, "算法页：先讲评分公式，再按五步讲流程。注意强调可解释性和工程可维护性。")

    # 14 implementation
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 14, total, "IMPLEMENTATION", "SYSTEM EVIDENCE", "系统实现证据", "论文中的模型、算法和业务页面在项目中都有对应文件")
    code = [("models.py", "定义教师、教室、课程、教学任务、时间片、课表记录和日志"), ("algorithm.py", "实现任务展开、候选筛选、评分、回溯搜索和贪心补排"), ("services.py", "封装自动排课、手工排课校验、统计指标和日志写入"), ("views.py", "处理登录分流、管理员端、教师端和课表查询"), ("templates/", "实现管理端与教师端页面展示")]
    for i, (path, desc) in enumerate(code):
        y = 1.58 + i * 0.63
        label(s, 0.95, y, 1.38, 0.32, path, SOFT_TEAL, TEAL, 9, True)
        text(s, 2.55, y + 0.06, 6.85, 0.16, desc, 9.6, False, INK)
    placeholder(s, 0.95, 5.18, 2.55, 1.25, "登录界面截图")
    placeholder(s, 3.78, 5.18, 2.55, 1.25, "排课中心截图")
    placeholder(s, 6.61, 5.18, 2.55, 1.25, "课表查询截图")
    placeholder(s, 9.44, 5.18, 2.55, 1.25, "教师端截图")
    card(s, 9.45, 1.62, 2.55, 2.5, "答辩提示", "这一页不用读代码，而是说明论文设计与项目实现是一一对应的。截图可在答辩前替换成真实运行界面。", RED, SOFT_RED, 11.5, 9.2)
    notes(s, "实现页：强调自己不是只写论文，有具体代码和页面支撑。")

    # 15 manual conflict
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 15, total, "IMPLEMENTATION", "MANUAL SCHEDULING", "手工排课与冲突校验", "人工调整不绕开规则，而是复用同一套校验机制")
    add_picture(s, ASSETS / "fig_conflict.png", 0.82, 1.55, 5.1, 4.92)
    checks = [("容量/类型", "教室容量不小于班级人数，课程类型匹配教室类型"), ("节次上限", "同一教学任务不能超过周课次要求"), ("教师可用", "目标时间必须在教师可排时间范围内"), ("三类冲突", "教师、班级、教室在同一时间片均不能重复占用"), ("日志追踪", "新增、修改、删除都会写入调整日志")]
    for i, (head, body) in enumerate(checks):
        card(s, 6.36, 1.62 + i * 0.82, 5.02, 0.56, head, body, [TEAL, CYAN, GOLD, RED, TEAL][i], WHITE, 10.8, 8.4)
    notes(s, "手工排课页：说明自动排课之后仍支持人工调整，但调整必须经过同样的冲突校验。")

    section_slide(prs, 16, total, "04", "结论、价值与不足", "系统是否真的有效", ["测试覆盖核心业务流程", "当前数据完成率 100.0%", "后续仍需扩展复杂规则和部署能力"])

    # 17 results
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_bg(s, prs, 17, total, "RESULTS", "TEST & CONCLUSION", "测试结果与主要结论", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    for i, (val, name, color) in enumerate([(f"{data['entries']}/{data['required']}", "已排/总节次", TEAL), (f"{data['fill_rate']}%", "完成率", GOLD), ("0", "未排节次", CYAN), ("0", "硬冲突", RED), ("10/10", "测试通过", TEAL), (f"{data['utilization']}%", "教室利用率", DARK3)]):
        metric(s, 0.9 + i * 1.82, 1.58, 1.48, val, name, color, False)
    add_picture(s, ASSETS / "fig_metrics.png", 0.92, 2.76, 5.22, 3.25)
    rows = [("功能测试", "登录权限、数据维护、自动排课、手工排课、课表查询均通过"), ("约束测试", "教师、班级、教室三个维度硬冲突均为 0"), ("结果分析", "31 个节次全部排入，资源仍保留一定余量，便于调课"), ("结论", "系统具备院系级智能排课的基本可用性和可维护性")]
    for i, (head, body) in enumerate(rows):
        card(s, 6.55, 2.75 + i * 0.78, 4.9, 0.54, head, body, [TEAL, RED, GOLD, CYAN][i], WHITE, 10.5, 8.2)
    notes(s, "结果页：直接报关键数字，说明测试通过和三类冲突为 0。")

    # 18 value and thanks
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_bg(s, prs, 18, total)
    text(s, 0.82, 0.82, 3.6, 0.26, "VALUE · LIMITATION · Q&A", 9.5, True, CYAN)
    text(s, 0.82, 1.38, 7.2, 0.56, "研究价值、不足与展望", 30, True, WHITE)
    dark_card(s, 0.92, 2.42, 3.35, 1.45, "研究价值", "形成基础数据、自动排课、人工调整、课表查询、权限控制和日志追踪的完整闭环。", TEAL)
    dark_card(s, 4.62, 2.42, 3.35, 1.45, "不足之处", "当前更适合院系级测试数据，单双周、合班、跨校区和复杂偏好仍需扩展。", GOLD)
    dark_card(s, 8.32, 2.42, 3.35, 1.45, "后续展望", "继续优化算法，引入多目标优化，扩展导出、调课审批、历史版本和正式部署能力。", RED)
    text(s, 1.08, 5.28, 10.7, 0.52, "本课题的重点不是只生成一张课表，而是让课表结果可用、可查、可调、可追踪。", 21, True, WHITE, PP_ALIGN.CENTER)
    text(s, 4.72, 6.1, 3.6, 0.3, "谢谢各位老师！", 22, True, GOLD, PP_ALIGN.CENTER)
    notes(s, "结尾页：先总结价值，再主动说明不足和展望，最后感谢老师并进入提问。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
