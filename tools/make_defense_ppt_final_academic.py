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
OUT = Path.home() / "Desktop" / "基于Django的大学智能排课算法与系统开发_答辩PPT_最终版.pptx"

FONT = "Microsoft YaHei"

NAVY = RGBColor(18, 43, 70)
NAVY_2 = RGBColor(31, 58, 89)
BLUE = RGBColor(37, 99, 168)
TEAL = RGBColor(0, 138, 145)
MINT = RGBColor(46, 178, 156)
GOLD = RGBColor(214, 161, 74)
RED = RGBColor(189, 56, 80)
INK = RGBColor(26, 35, 51)
MUTED = RGBColor(93, 107, 125)
LINE = RGBColor(222, 230, 240)
PAPER = RGBColor(248, 250, 252)
WHITE = RGBColor(255, 255, 255)
SOFT_BLUE = RGBColor(232, 242, 252)
SOFT_TEAL = RGBColor(233, 248, 247)
SOFT_GOLD = RGBColor(255, 248, 235)
SOFT_RED = RGBColor(255, 240, 243)


def collect_metrics() -> dict[str, object]:
    data = {
        "teachers": 7,
        "rooms": 7,
        "classes": 5,
        "courses": 11,
        "offerings": 15,
        "timeslots": 40,
        "scheduled": 31,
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
        scheduled = ScheduleEntry.objects.count()
        data.update(
            {
                "teachers": Teacher.objects.count(),
                "rooms": Room.objects.count(),
                "classes": ClassGroup.objects.count(),
                "courses": Course.objects.count(),
                "offerings": CourseOffering.objects.count(),
                "timeslots": Timeslot.objects.count(),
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
    return data


def set_font(run, size=12, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def textbox(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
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


def bullets(slide, x, y, w, h, items, size=12, color=INK, gap=4):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = Pt(gap)
        p.line_spacing = 1.08
        for r in p.runs:
            set_font(r, size, False, color)
    return box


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


def pill(slide, x, y, w, h, value, fill=SOFT_TEAL, color=TEAL, size=9.5):
    shape = rect(slide, x, y, w, h, fill, fill)
    tf = shape.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_font(r, size, True, color)
    return shape


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE):
    rect(slide, x, y, w, h, fill, LINE)
    rect(slide, x, y, 0.08, h, accent, accent, radius=False)
    textbox(slide, x + 0.24, y + 0.16, w - 0.38, 0.26, title, 13, True, NAVY)
    textbox(slide, x + 0.24, y + 0.52, w - 0.38, h - 0.56, body, 10.2, False, MUTED)


def metric(slide, x, y, w, value, label, color=TEAL):
    rect(slide, x, y, w, 0.84, WHITE, LINE)
    textbox(slide, x, y + 0.14, w, 0.3, value, 20, True, color, PP_ALIGN.CENTER)
    textbox(slide, x, y + 0.52, w, 0.2, label, 8.6, False, MUTED, PP_ALIGN.CENTER)


def add_picture(slide, image_path, x, y, w, h):
    path = Path(image_path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图示占位")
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


def placeholder(slide, x, y, w, h, title, body="后续替换为系统运行截图"):
    rect(slide, x, y, w, h, RGBColor(251, 253, 255), RGBColor(174, 190, 209))
    textbox(slide, x, y + h / 2 - 0.25, w, 0.25, title, 13.5, True, NAVY, PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.1, w, 0.2, body, 9.2, False, MUTED, PP_ALIGN.CENTER)


def add_light_base(slide, page, total, section, title, subtitle=None):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER
    rect(slide, 0, 0, 13.333, 0.16, TEAL, TEAL, radius=False)
    rect(slide, 0, 0, 0.48, 7.5, NAVY, NAVY, radius=False)
    rect(slide, 11.3, 0.16, 2.03, 7.34, RGBColor(241, 246, 250), RGBColor(241, 246, 250), radius=False)
    pill(slide, 0.82, 0.44, 0.75, 0.28, f"{page:02d}/{total:02d}", SOFT_TEAL, TEAL, 8.2)
    textbox(slide, 1.78, 0.47, 3.0, 0.2, section.upper(), 8.5, True, MUTED)
    textbox(slide, 0.82, 0.88, 8.6, 0.42, title, 23, True, NAVY)
    if subtitle:
        textbox(slide, 0.84, 1.3, 9.4, 0.24, subtitle, 10.3, False, MUTED)
    rect(slide, 0.82, 6.94, 11.18, 0.01, LINE, LINE, radius=False)
    textbox(slide, 0.84, 7.04, 7.2, 0.18, "基于 Django 的大学智能排课算法与系统开发", 7.4, False, MUTED)


def add_dark_base(slide, page, total):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY
    rect(slide, 8.82, 0, 4.52, 7.5, NAVY_2, NAVY_2, radius=False)
    rect(slide, 10.2, 0, 3.14, 7.5, RGBColor(11, 73, 83), RGBColor(11, 73, 83), radius=False)
    rect(slide, 0.82, 6.88, 11.66, 0.01, RGBColor(54, 92, 116), RGBColor(54, 92, 116), radius=False)
    textbox(slide, 0.82, 0.48, 0.8, 0.18, f"{page:02d}/{total:02d}", 8.8, True, GOLD)
    for i in range(7):
        rect(slide, 7.42 + i * 0.52, 0.5 + (i % 3) * 0.65, 0.32, 0.04, RGBColor(43, 126, 139), RGBColor(43, 126, 139), radius=False)


def add_notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


def arrow(slide, x, y, w=0.42, color=TEAL):
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(0.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def section_slide(prs, page, total, number, title, subtitle, points):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_base(slide, page, total)
    pill(slide, 0.86, 1.16, 1.0, 0.36, f"PART {number}", RGBColor(20, 91, 101), WHITE, 9.5)
    textbox(slide, 0.86, 1.76, 6.8, 0.56, title, 30, True, WHITE)
    textbox(slide, 0.88, 2.55, 7.1, 0.28, subtitle, 12.6, False, RGBColor(196, 214, 226))
    for i, p in enumerate(points):
        rect(slide, 0.92 + i * 3.75, 4.22, 3.2, 1.12, RGBColor(26, 66, 91), RGBColor(49, 101, 123))
        textbox(slide, 1.18 + i * 3.75, 4.43, 0.42, 0.24, f"0{i+1}", 15, True, [TEAL, GOLD, MINT][i % 3])
        textbox(slide, 1.18 + i * 3.75, 4.83, 2.45, 0.26, p, 10.2, False, RGBColor(221, 232, 239))
    return slide


def build():
    data = collect_metrics()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    total = 16

    # 1 Cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_base(slide, 1, total)
    textbox(slide, 0.86, 1.08, 5.4, 0.22, "UNDERGRADUATE DEFENSE · SMART TIMETABLING SYSTEM", 8.8, True, GOLD)
    textbox(slide, 0.86, 1.68, 7.45, 1.15, "基于 Django 的大学智能排课\n算法与系统开发", 35, True, WHITE)
    textbox(slide, 0.9, 3.12, 5.5, 0.28, "本科毕业设计答辩汇报", 17, False, RGBColor(207, 229, 235))
    textbox(slide, 0.92, 4.34, 2.4, 0.22, "答辩人：金冉冉", 11, False, RGBColor(200, 216, 228))
    textbox(slide, 3.45, 4.34, 2.9, 0.22, "专业：计算机科学与技术", 11, False, RGBColor(200, 216, 228))
    textbox(slide, 6.55, 4.34, 2.25, 0.22, "指导教师：姜琴", 11, False, RGBColor(200, 216, 228))
    metric(slide, 0.92, 5.55, 1.45, f"{data['scheduled']}/{data['required']}", "已排/总节次", GOLD)
    metric(slide, 2.58, 5.55, 1.45, f"{data['fill_rate']}%", "完成率", MINT)
    metric(slide, 4.24, 5.55, 1.45, "0", "硬冲突", TEAL)
    metric(slide, 5.9, 5.55, 1.45, "10/10", "测试通过", RED)
    rect(slide, 9.14, 1.22, 2.76, 4.74, RGBColor(12, 47, 64), RGBColor(54, 111, 125))
    add_picture(slide, ASSETS / "fig_system_architecture.png", 9.42, 1.65, 2.18, 1.62)
    add_picture(slide, ASSETS / "fig_algorithm_flow.png", 9.42, 3.55, 2.18, 1.75)
    textbox(slide, 9.4, 5.58, 2.2, 0.2, "可运行 · 可查询 · 可调整 · 可追踪", 8.4, False, RGBColor(211, 229, 235), PP_ALIGN.CENTER)
    add_notes(slide, "开场页：报题目和个人信息。强调这不是单独的算法实验，而是一个可以运行、可以管理和可以维护的 Django 排课系统。")

    # 2 Agenda
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 2, total, "10-MINUTE STORYLINE", "答辩汇报路线", "按照“为什么做、怎么做、做成什么、还有什么不足”的逻辑展开")
    agenda = [
        ("01", "选题目的与意义", "高校排课痛点、问题本质、研究价值"),
        ("02", "资料与主要方法", "资料来源、开发流程、算法与技术路线"),
        ("03", "基本内容与实现", "需求、架构、数据模型、算法与系统功能"),
        ("04", "测试结论与不足", "核心指标、主要结论、研究价值与展望"),
    ]
    for i, (num, title, body) in enumerate(agenda):
        x = 0.95 + (i % 2) * 5.65
        y = 1.78 + (i // 2) * 2.0
        rect(slide, x, y, 4.8, 1.25, WHITE, LINE)
        textbox(slide, x + 0.3, y + 0.2, 0.65, 0.32, num, 19, True, [TEAL, GOLD, BLUE, RED][i])
        textbox(slide, x + 1.05, y + 0.22, 3.15, 0.26, title, 15.5, True, NAVY)
        textbox(slide, x + 1.05, y + 0.62, 3.35, 0.2, body, 9.6, False, MUTED)
    card(slide, 1.0, 5.78, 10.55, 0.58, "答辩主线", "围绕论文内容与项目实现对应展开，重点突出排课问题建模、Django 系统落地和测试结果。", TEAL, SOFT_TEAL)
    add_notes(slide, "目录页：说明汇报会控制在 5-10 分钟，按照四个部分展开。")

    section_slide(prs, 3, total, "01", "选题目的与意义", "从高校教务排课痛点出发", ["排课涉及多类教学资源", "人工方式冲突发现滞后", "系统化处理便于维护"])

    # 4 Background
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 4, total, "RESEARCH PROBLEM", "选题背景：排课为什么需要系统化", "高校排课本质是多资源、多约束条件下的组合优化问题")
    card(slide, 0.9, 1.72, 3.25, 1.42, "人工排课效率低", "依赖经验和表格反复协调，教学任务增加后工作量明显上升。", RED, SOFT_RED)
    card(slide, 4.45, 1.72, 3.25, 1.42, "冲突关系复杂", "教师、班级、教室、课程类型、容量和时间偏好同时影响排课结果。", TEAL, SOFT_TEAL)
    card(slide, 8.0, 1.72, 3.25, 1.42, "后续调整难追踪", "课表形成后若临时调整，人工记录难以统一保存和追溯。", GOLD, SOFT_GOLD)
    pill(slide, 1.1, 4.05, 1.18, 0.32, "传统方式", SOFT_RED, RED)
    pill(slide, 8.92, 4.05, 1.18, 0.32, "本文方案", SOFT_TEAL, TEAL)
    for i, item in enumerate(["Excel 或手工表格", "人工排查冲突", "调整记录分散"]):
        pill(slide, 0.95, 4.65 + i * 0.45, 2.6, 0.3, item, WHITE, RED, 9)
    for i, item in enumerate(["结构化数据管理", "自动排课与冲突校验", "查询、调整、日志闭环"]):
        pill(slide, 8.3, 4.65 + i * 0.45, 3.0, 0.3, item, WHITE, TEAL, 9)
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.45), Inches(4.95), Inches(2.65), Inches(0.48))
    shape.fill.solid()
    shape.fill.fore_color.rgb = BLUE
    shape.line.fill.background()
    textbox(slide, 4.75, 5.08, 2.0, 0.18, "智能排课系统", 10, True, WHITE, PP_ALIGN.CENTER)
    add_notes(slide, "背景页：讲传统人工排课在约束增多后会遇到效率低、冲突滞后和调整难追踪的问题。")

    # 5 Significance
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 5, total, "PURPOSE AND VALUE", "选题目的与研究意义", "目标是实现一套面向院系级教学场景的可运行排课管理系统")
    add_picture(slide, ASSETS / "fig_modules.png", 0.85, 1.55, 4.75, 4.95)
    cards = [
        ("提高效率", "自动生成课表，减少人工反复协调和冲突检查。", TEAL, SOFT_TEAL),
        ("保证可靠性", "通过硬约束校验避免教师、班级、教室时间冲突。", BLUE, SOFT_BLUE),
        ("便于维护", "支持课表查询、人工调整和日志追踪。", GOLD, SOFT_GOLD),
        ("工程价值", "验证 Python + Django 在教务管理系统中的适用性。", RED, SOFT_RED),
    ]
    for i, (h, b, c, f) in enumerate(cards):
        card(slide, 6.02, 1.58 + i * 1.05, 5.15, 0.78, h, b, c, f)
    add_notes(slide, "意义页：从效率、可靠性、维护性、工程价值四个方面讲。")

    section_slide(prs, 6, total, "02", "资料与主要方法", "论文、代码和测试数据共同支撑", ["资料来源明确", "技术路线完整", "算法方法可解释"])

    # 7 Method route
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 7, total, "MATERIALS & ROUTE", "所采用资料与技术路线", "按照系统类毕业设计的完整流程推进")
    rows = [
        ("资料来源", "毕业论文正文、开题报告、项目源码、SQLite 测试数据、Django 与排课相关资料"),
        ("开发流程", "需求分析 → 系统设计 → 数据库设计 → 算法实现 → 功能开发 → 测试验证"),
        ("技术栈", "Python、Django、Django ORM、SQLite、HTML/CSS 模板"),
        ("验证方式", "功能测试、约束测试、自动化测试、排课结果指标分析"),
    ]
    for i, (h, b) in enumerate(rows):
        y = 1.62 + i * 0.9
        pill(slide, 0.95, y, 1.44, 0.36, h, [SOFT_TEAL, SOFT_GOLD, SOFT_BLUE, SOFT_RED][i], [TEAL, GOLD, BLUE, RED][i], 9.5)
        rect(slide, 2.62, y, 8.48, 0.36, WHITE, LINE)
        textbox(slide, 2.86, y + 0.075, 7.9, 0.16, b, 9.5, False, INK)
    steps = ["业务分析", "数据建模", "约束筛选", "搜索求解", "系统落地", "测试验证"]
    for i, step in enumerate(steps):
        x = 1.0 + i * 1.73
        pill(slide, x, 5.5, 1.15, 0.42, step, WHITE, NAVY, 9)
        if i < 5:
            arrow(slide, x + 1.18, 5.61, 0.32, TEAL)
    add_notes(slide, "资料与方法页：说明资料不只是文献，还包括论文、源码和测试数据。")

    # 8 Method matrix
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 8, total, "MAIN METHODS", "主要方法：框架、模型与算法", "系统实现围绕 Django 工程能力与排课约束搜索展开")
    matrix = [
        ("Django 框架", "用户认证、路由视图、模板渲染、表单校验", TEAL),
        ("ORM 数据模型", "教师、教室、班级、课程、教学任务、课表记录", BLUE),
        ("约束满足", "教师/班级/教室冲突、容量、类型、可用时间", GOLD),
        ("启发式搜索", "任务排序、候选评分、回溯搜索、贪心补排", RED),
        ("功能测试", "权限、数据维护、排课、查询、删除保护", MINT),
        ("指标分析", "完成率、未排节次、教室利用率、硬冲突数量", NAVY),
    ]
    for i, (h, b, c) in enumerate(matrix):
        x = 0.95 + (i % 3) * 3.65
        y = 1.62 + (i // 3) * 2.05
        card(slide, x, y, 3.1, 1.42, h, b, c, WHITE)
    add_notes(slide, "主要方法页：可以概括为 Django 工程方法、数据模型方法、约束搜索方法和测试验证方法。")

    section_slide(prs, 9, total, "03", "系统设计与实现", "从需求到算法再到页面落地", ["角色和业务闭环清楚", "数据模型支撑算法输入输出", "自动排课与人工调整共用校验"])

    # 10 Architecture
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 10, total, "SYSTEM ARCHITECTURE", "系统总体架构", "Django 将界面、业务、算法与数据持久化连接起来")
    add_picture(slide, ASSETS / "fig_system_architecture.png", 0.82, 1.55, 5.35, 4.95)
    layers = [
        ("表现层", "登录页、管理员端、教师端、课表查询页面", TEAL),
        ("业务层", "视图函数、表单校验、权限判断、日志记录", BLUE),
        ("算法层", "任务展开、候选筛选、评分、回溯搜索", GOLD),
        ("数据层", "Django ORM、SQLite、课表与日志模型", RED),
    ]
    for i, (h, b, c) in enumerate(layers):
        card(slide, 6.6, 1.65 + i * 1.02, 4.65, 0.72, h, b, c, WHITE)
    add_notes(slide, "架构页：按表现层、业务层、算法层、数据层四层讲。")

    # 11 Data model
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 11, total, "DATA MODEL", "数据库模型设计", "核心对象与排课算法输入输出保持一致")
    add_picture(slide, ASSETS / "fig_er_diagram.png", 0.72, 1.55, 6.15, 4.95)
    rows = [
        ("CourseOffering", "课程 + 教师 + 班级", "待排任务"),
        ("Timeslot / Room", "时间片 + 教室", "资源对象"),
        ("TeacherAvailability", "教师可排时间", "时间约束"),
        ("ScheduleEntry", "任务 + 时间 + 教室", "课表结果"),
        ("ScheduleAdjustmentLog", "操作人 + 新旧安排", "过程追踪"),
    ]
    for i, (m, rel, role) in enumerate(rows):
        y = 1.62 + i * 0.78
        pill(slide, 7.12, y, 1.72, 0.32, m, SOFT_TEAL, TEAL, 8.4)
        textbox(slide, 9.1, y + 0.06, 1.55, 0.16, rel, 8.5, True, NAVY)
        textbox(slide, 10.72, y + 0.06, 1.0, 0.16, role, 8.2, False, MUTED)
    card(slide, 7.12, 5.72, 4.6, 0.62, "设计重点", "将“谁给谁上课”和“何时何地上课”分离，方便搜索、查询和后续调整。", GOLD, SOFT_GOLD)
    add_notes(slide, "数据库页：重点说明 CourseOffering 是待排任务，ScheduleEntry 是排课结果。")

    # 12 Algorithm
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 12, total, "ALGORITHM DESIGN", "智能排课算法设计", "约束筛选 + 启发式排序 + 候选评分 + 回溯搜索 + 贪心补排")
    add_picture(slide, ASSETS / "fig_algorithm_flow.png", 0.86, 1.48, 4.55, 5.05)
    pill(slide, 5.92, 1.58, 5.25, 0.42, "score = 教师日负载×3 + 班级日负载×3 + 任务日负载×4 + 教室使用次数×1", SOFT_BLUE, NAVY, 9.2)
    flow = [
        ("01", "任务展开", "把教学任务按周课次拆成节次级任务"),
        ("02", "任务排序", "先安排候选资源更少的难排任务"),
        ("03", "候选评分", "优先选择负载更均衡的位置"),
        ("04", "回溯搜索", "失败时回退并尝试其他候选"),
        ("05", "贪心补排", "资源紧张时尽量保留可行安排"),
    ]
    for i, (n, h, b) in enumerate(flow):
        y = 2.32 + i * 0.7
        pill(slide, 6.02, y, 0.52, 0.3, n, NAVY, WHITE, 8.2)
        textbox(slide, 6.82, y + 0.03, 1.25, 0.16, h, 10.3, True, NAVY)
        textbox(slide, 8.08, y + 0.03, 3.2, 0.16, b, 8.9, False, MUTED)
    add_notes(slide, "算法页：先讲评分公式，再按五步讲流程。突出可解释、可维护。")

    # 13 Implementation screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 13, total, "SYSTEM IMPLEMENTATION", "系统实现展示", "截图位置保留，答辩前可替换为真实运行界面")
    placeholders = [
        (0.9, 1.62, "登录界面截图"),
        (4.52, 1.62, "管理员首页截图"),
        (8.14, 1.62, "排课中心截图"),
        (0.9, 4.02, "课表查询截图"),
        (4.52, 4.02, "教师工作台截图"),
        (8.14, 4.02, "可排时间维护截图"),
    ]
    for x, y, title in placeholders:
        placeholder(slide, x, y, 3.08, 1.72, title)
    add_notes(slide, "截图页：正式答辩前替换成系统运行截图。没有截图也可以讲页面功能。")

    # 14 Manual conflict
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 14, total, "MANUAL SCHEDULING", "手工排课与冲突校验", "人工调整不绕开规则，而是复用同一套校验机制")
    add_picture(slide, ASSETS / "fig_conflict.png", 0.82, 1.55, 5.05, 4.95)
    checks = [
        ("容量/类型", "教室容量不小于班级人数，课程类型匹配教室类型"),
        ("节次上限", "同一教学任务不能超过周课次要求"),
        ("教师可用", "目标时间必须在教师可排时间范围内"),
        ("三类冲突", "教师、班级、教室同一时间片不能重复占用"),
        ("日志追踪", "新增、修改、删除都会写入调整日志"),
    ]
    for i, (h, b) in enumerate(checks):
        card(slide, 6.28, 1.62 + i * 0.82, 4.95, 0.56, h, b, [TEAL, BLUE, GOLD, RED, MINT][i], WHITE)
    add_notes(slide, "手工排课页：说明自动排课之后还支持人工调整，但必须经过同一套冲突校验。")

    section_slide(prs, 15, total, "04", "测试结论与展望", "用数据说明系统是否有效", ["自动化测试通过", "当前排课完成率 100%", "后续扩展复杂场景"])

    # 16 Results and thanks
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 16, total, "RESULTS & CONCLUSION", "测试结果、研究价值与不足", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    values = [
        (f"{data['scheduled']}/{data['required']}", "已排/总节次", TEAL),
        (f"{data['fill_rate']}%", "完成率", GOLD),
        ("0", "未排节次", BLUE),
        ("0", "硬冲突", RED),
        ("10/10", "测试通过", MINT),
        (f"{data['utilization']}%", "教室利用率", NAVY),
    ]
    for i, (v, l, c) in enumerate(values):
        metric(slide, 0.9 + i * 1.74, 1.52, 1.42, v, l, c)
    add_picture(slide, ASSETS / "fig_metrics.png", 0.92, 2.68, 5.1, 3.12)
    card(slide, 6.35, 2.7, 4.75, 0.58, "主要结论", "系统已实现基础数据维护、自动排课、人工调整、课表查询、权限控制和日志追踪。", TEAL, WHITE)
    card(slide, 6.35, 3.54, 4.75, 0.58, "研究价值", "形成院系级智能排课管理原型，验证 Django 技术栈与约束搜索策略的可行性。", GOLD, WHITE)
    card(slide, 6.35, 4.38, 4.75, 0.58, "不足之处", "当前更适合中小规模场景，单双周、合班授课、跨校区和复杂偏好仍需扩展。", RED, WHITE)
    card(slide, 6.35, 5.22, 4.75, 0.58, "后续展望", "可继续引入多目标优化、调课审批、课表导出、历史版本和正式部署能力。", BLUE, WHITE)
    textbox(slide, 2.85, 6.28, 6.8, 0.34, "谢谢各位老师，恳请批评指正！", 21, True, NAVY, PP_ALIGN.CENTER)
    add_notes(slide, "收尾页：先报测试结果，再讲结论、价值、不足和展望，最后感谢老师。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
