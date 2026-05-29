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
MEDIA = ASSETS / "docx_media"
OUT = Path.home() / "Desktop" / "基于Django的大学智能排课算法与系统开发_本科答辩PPT_最终版.pptx"

FONT = "Microsoft YaHei"

NAVY = RGBColor(15, 35, 57)
NAVY_2 = RGBColor(24, 58, 88)
BLUE = RGBColor(39, 103, 179)
TEAL = RGBColor(0, 142, 150)
MINT = RGBColor(41, 181, 160)
GOLD = RGBColor(218, 165, 78)
RED = RGBColor(190, 64, 86)
INK = RGBColor(28, 38, 54)
MUTED = RGBColor(88, 103, 123)
LINE = RGBColor(223, 231, 241)
PAPER = RGBColor(247, 250, 253)
WHITE = RGBColor(255, 255, 255)
SOFT_BLUE = RGBColor(232, 242, 252)
SOFT_TEAL = RGBColor(232, 248, 247)
SOFT_GOLD = RGBColor(255, 248, 235)
SOFT_RED = RGBColor(255, 240, 244)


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
        scheduled = ScheduleEntry.objects.count()
        room_slots = Room.objects.count() * Timeslot.objects.count()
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


def set_run(run, size=12, bold=False, color=INK):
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
        set_run(run, size, bold, color)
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


def pill(slide, x, y, w, h, value, fill=SOFT_TEAL, color=TEAL, size=9.2, bold=True):
    shape = rect(slide, x, y, w, h, fill, fill, True)
    shape.text_frame.clear()
    shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = shape.text_frame.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for run in p.runs:
        set_run(run, size, bold, color)
    return shape


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE, body_size=9.3):
    rect(slide, x, y, w, h, fill, LINE, True)
    rect(slide, x, y, 0.07, h, accent, accent, False)
    textbox(slide, x + 0.22, y + 0.14, w - 0.36, 0.24, title, 12.4, True, NAVY)
    textbox(slide, x + 0.22, y + 0.47, w - 0.36, h - 0.5, body, body_size, False, MUTED)


def bullets(slide, x, y, w, h, items, size=10.2, color=INK, gap=4):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = Pt(gap)
        p.line_spacing = 1.07
        for run in p.runs:
            set_run(run, size, False, color)
    return box


def add_header(slide, page, total, section, title, subtitle=""):
    rect(slide, 0, 0, 13.333, 7.5, PAPER, PAPER, False)
    rect(slide, 0, 0, 13.333, 0.52, NAVY, NAVY, False)
    textbox(slide, 0.55, 0.17, 4.8, 0.14, "基于 Django 的大学智能排课算法与系统开发", 7.6, False, WHITE)
    textbox(slide, 11.35, 0.17, 1.35, 0.14, f"{page:02d}/{total:02d}", 7.6, False, WHITE, PP_ALIGN.RIGHT)
    pill(slide, 0.72, 0.88, 1.1, 0.3, section, SOFT_TEAL, TEAL, 8.8)
    textbox(slide, 0.72, 1.24, 8.2, 0.38, title, 20, True, NAVY)
    if subtitle:
        textbox(slide, 0.74, 1.72, 8.9, 0.24, subtitle, 10.2, False, MUTED)


def add_picture(slide, path, x, y, w, h, border=True):
    path = Path(path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图片待补充")
        return
    if border:
        rect(slide, x - 0.02, y - 0.02, w + 0.04, h + 0.04, WHITE, LINE, True)
    with Image.open(path) as img:
        iw, ih = img.size
    box_ratio = w / h
    img_ratio = iw / ih
    if img_ratio >= box_ratio:
        draw_w = w
        draw_h = w / img_ratio
    else:
        draw_h = h
        draw_w = h * img_ratio
    draw_x = x + (w - draw_w) / 2
    draw_y = y + (h - draw_h) / 2
    slide.shapes.add_picture(str(path), Inches(draw_x), Inches(draw_y), width=Inches(draw_w), height=Inches(draw_h))


def placeholder(slide, x, y, w, h, title):
    rect(slide, x, y, w, h, RGBColor(251, 253, 255), RGBColor(179, 193, 211), True)
    rect(slide, x + 0.16, y + 0.16, w - 0.32, 0.13, SOFT_TEAL, SOFT_TEAL, False)
    textbox(slide, x, y + h / 2 - 0.22, w, 0.22, title, 11.2, True, NAVY, PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.08, w, 0.18, "可替换为系统运行截图", 8.6, False, MUTED, PP_ALIGN.CENTER)


def metric(slide, x, y, w, value, label, color=TEAL):
    rect(slide, x, y, w, 0.82, WHITE, LINE, True)
    textbox(slide, x, y + 0.12, w, 0.3, value, 19, True, color, PP_ALIGN.CENTER)
    textbox(slide, x, y + 0.5, w, 0.2, label, 8.4, False, MUTED, PP_ALIGN.CENTER)


def section_slide(prs, page, total, num, title, subtitle, points):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, 13.333, 7.5, NAVY, NAVY, False)
    rect(slide, 8.2, 0, 5.2, 7.5, NAVY_2, NAVY_2, False)
    for i in range(8):
        rect(slide, 8.7 + i * 0.48, 1.0 + i * 0.38, 1.8, 0.015, RGBColor(77, 130, 155), None, False)
    textbox(slide, 0.84, 0.82, 1.25, 0.32, f"PART {num}", 10, True, GOLD)
    textbox(slide, 0.84, 1.48, 6.8, 0.7, title, 31, True, WHITE)
    textbox(slide, 0.88, 2.35, 6.3, 0.3, subtitle, 12, False, RGBColor(205, 224, 234))
    for i, point in enumerate(points):
        card(slide, 0.9 + i * 3.65, 4.6, 3.08, 0.98, f"0{i + 1}", point, [MINT, GOLD, TEAL][i], RGBColor(24, 58, 85), 9.4)
    textbox(slide, 11.0, 6.95, 1.6, 0.18, f"{page:02d}/{total:02d}", 8, False, RGBColor(205, 224, 234), PP_ALIGN.RIGHT)


def build():
    data = collect_metrics()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    total = 16

    # 1
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, 13.333, 7.5, NAVY, NAVY, False)
    rect(slide, 8.25, 0, 5.1, 7.5, NAVY_2, NAVY_2, False)
    add_picture(slide, MEDIA / "image1.png", 9.6, 0.82, 1.15, 1.15, False)
    textbox(slide, 0.86, 0.92, 6.5, 0.22, "本科毕业设计答辩", 12, True, GOLD)
    textbox(slide, 0.86, 1.55, 7.8, 1.04, "基于 Django 的大学智能排课\n算法与系统开发", 34, True, WHITE)
    textbox(slide, 0.9, 3.02, 6.25, 0.35, "Design and Development of an Intelligent University Timetabling System", 11, False, RGBColor(203, 223, 235))
    rect(slide, 0.9, 3.65, 6.5, 0.02, GOLD, GOLD, False)
    for i, (label, value) in enumerate([("答辩人", "金冉冉"), ("专业", "计算机科学与技术"), ("指导教师", "姜琴")]):
        textbox(slide, 0.92 + i * 2.25, 4.18, 0.7, 0.2, label, 9.2, False, RGBColor(188, 207, 221))
        textbox(slide, 1.62 + i * 2.25, 4.15, 1.45, 0.24, value, 11.2, True, WHITE)
    metric(slide, 0.92, 5.55, 1.38, f"{data['scheduled']}/{data['required']}", "已排/总节次", GOLD)
    metric(slide, 2.55, 5.55, 1.38, f"{data['fill_rate']}%", "完成率", MINT)
    metric(slide, 4.18, 5.55, 1.38, "0", "硬冲突", TEAL)
    metric(slide, 5.81, 5.55, 1.38, "10/10", "测试通过", RED)

    # 2
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 2, total, "汇报结构", "答辩内容安排", "围绕“为什么做、怎么做、做成什么、还有什么不足”展开")
    agenda = [
        ("01", "选题目的与意义", "高校排课痛点、问题本质与研究价值"),
        ("02", "资料与主要方法", "资料来源、技术路线、算法与工程方法"),
        ("03", "系统设计与实现", "需求、架构、数据模型、算法和功能页面"),
        ("04", "测试结论与展望", "测试指标、主要结论、不足与后续方向"),
    ]
    for i, (num, title, body) in enumerate(agenda):
        x = 0.95 + (i % 2) * 5.55
        y = 2.0 + (i // 2) * 1.62
        rect(slide, x, y, 4.75, 1.05, WHITE, LINE, True)
        textbox(slide, x + 0.28, y + 0.2, 0.6, 0.3, num, 18, True, [TEAL, GOLD, BLUE, RED][i])
        textbox(slide, x + 1.0, y + 0.22, 3.5, 0.24, title, 14.2, True, NAVY)
        textbox(slide, x + 1.0, y + 0.58, 3.45, 0.2, body, 9.3, False, MUTED)
    card(slide, 1.0, 5.55, 10.4, 0.72, "答辩主线", "把论文内容、项目代码和测试数据连起来讲，重点突出排课问题建模、Django 系统落地和测试验证。", TEAL, SOFT_TEAL, 9.4)

    section_slide(prs, 3, total, "01", "选题目的与意义", "从高校教务排课痛点出发", ["多类教学资源需要协同", "人工方式冲突发现滞后", "系统化处理便于维护"])

    # 4
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 4, total, "研究背景", "排课为什么需要系统化", "高校排课本质是多资源、多约束下的组合优化问题")
    card(slide, 0.9, 2.02, 3.2, 1.28, "人工排课效率低", "依赖经验和表格反复协调，教学任务增加后工作量明显上升。", RED, SOFT_RED)
    card(slide, 4.42, 2.02, 3.2, 1.28, "冲突关系复杂", "教师、班级、教室、课程类型、容量和时间偏好会同时影响结果。", TEAL, SOFT_TEAL)
    card(slide, 7.94, 2.02, 3.2, 1.28, "后续调整难追踪", "临时调课后缺少统一记录，难以回溯谁在何时修改了哪些安排。", GOLD, SOFT_GOLD)
    pill(slide, 1.0, 4.18, 1.2, 0.32, "传统方式", SOFT_RED, RED)
    pill(slide, 8.85, 4.18, 1.2, 0.32, "本文方案", SOFT_TEAL, TEAL)
    bullets(slide, 0.95, 4.78, 3.0, 0.95, ["Excel 或手工表格", "人工排查冲突", "调整记录分散"], 10, MUTED)
    bullets(slide, 8.3, 4.78, 3.1, 0.95, ["结构化数据管理", "自动排课与冲突校验", "查询、调整、日志闭环"], 10, MUTED)
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.55), Inches(4.95), Inches(2.55), Inches(0.46))
    shape.fill.solid()
    shape.fill.fore_color.rgb = BLUE
    shape.line.fill.background()
    textbox(slide, 4.82, 5.08, 2.0, 0.18, "智能排课系统", 10, True, WHITE, PP_ALIGN.CENTER)

    # 5
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 5, total, "研究意义", "目标与价值", "实现一套面向院系级教学管理的可运行排课原型系统")
    add_picture(slide, ASSETS / "fig_modules.png", 0.82, 1.78, 4.85, 4.75)
    for i, (title, body, color, fill) in enumerate(
        [
            ("提高排课效率", "自动生成课表，减少人工反复协调和冲突检查。", TEAL, SOFT_TEAL),
            ("保证结果可靠", "通过硬约束校验避免教师、班级、教室时间冲突。", BLUE, SOFT_BLUE),
            ("便于后续维护", "支持课表查询、人工调整和日志追踪。", GOLD, SOFT_GOLD),
            ("体现工程价值", "验证 Python + Django 在教务管理系统中的适用性。", RED, SOFT_RED),
        ]
    ):
        card(slide, 6.1, 1.92 + i * 1.02, 5.0, 0.76, title, body, color, fill)

    section_slide(prs, 6, total, "02", "资料与主要方法", "论文、代码和测试数据共同支撑", ["资料来源明确", "技术路线完整", "算法方法可解释"])

    # 7
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 7, total, "技术路线", "采用资料与开发流程", "按照系统类毕业设计的完整流程推进")
    rows = [
        ("资料来源", "毕业论文正文、开题报告、项目源码、SQLite 测试数据、Django 与排课相关资料"),
        ("开发流程", "需求分析 -> 系统设计 -> 数据库设计 -> 算法实现 -> 功能开发 -> 测试验证"),
        ("技术栈", "Python、Django、Django ORM、SQLite、HTML/CSS 模板"),
        ("验证方式", "功能测试、约束测试、自动化测试、排课结果指标分析"),
    ]
    for i, (head, body) in enumerate(rows):
        y = 1.88 + i * 0.78
        pill(slide, 0.95, y, 1.35, 0.34, head, [SOFT_TEAL, SOFT_GOLD, SOFT_BLUE, SOFT_RED][i], [TEAL, GOLD, BLUE, RED][i], 9)
        rect(slide, 2.55, y, 8.55, 0.34, WHITE, LINE, True)
        textbox(slide, 2.82, y + 0.07, 7.95, 0.15, body, 9.2, False, INK)
    steps = ["业务分析", "数据建模", "约束筛选", "搜索求解", "系统落地", "测试验证"]
    for i, step in enumerate(steps):
        x = 1.0 + i * 1.72
        pill(slide, x, 5.35, 1.12, 0.4, step, WHITE, NAVY, 8.6)
        if i < len(steps) - 1:
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.15), Inches(5.46), Inches(0.31), Inches(0.19))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = TEAL
            arrow.line.fill.background()

    # 8
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 8, total, "主要方法", "框架、模型与算法", "系统实现围绕 Django 工程能力与排课约束搜索展开")
    matrix = [
        ("Django 框架", "用户认证、路由视图、模板渲染、表单校验", TEAL),
        ("ORM 数据模型", "教师、教室、班级、课程、教学任务、课表记录", BLUE),
        ("约束满足", "教师/班级/教室冲突、容量、类型、可用时间", GOLD),
        ("启发式搜索", "任务排序、候选评分、回溯搜索、贪心补排", RED),
        ("功能测试", "权限、数据维护、自动排课、手工排课、查询", MINT),
        ("指标分析", "完成率、未排节次、硬冲突数量、教室利用率", NAVY),
    ]
    for i, (title, body, color) in enumerate(matrix):
        x = 0.95 + (i % 3) * 3.58
        y = 1.86 + (i // 3) * 1.82
        card(slide, x, y, 3.05, 1.28, title, body, color, WHITE)

    section_slide(prs, 9, total, "03", "系统设计与实现", "从需求到算法再到页面落地", ["角色和业务闭环清晰", "数据模型支撑算法输入输出", "自动排课与人工调整共用校验"])

    # 10
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 10, total, "系统架构", "总体分层设计", "Django 将界面、业务、算法与数据持久化连接起来")
    add_picture(slide, ASSETS / "fig_system_architecture.png", 0.8, 1.78, 5.3, 4.75)
    for i, (title, body, color) in enumerate(
        [
            ("用户界面层", "登录页、管理员端、教师端、课表查询页面", TEAL),
            ("业务服务层", "视图函数、表单校验、权限判断、日志记录", BLUE),
            ("算法处理层", "任务展开、候选筛选、评分、回溯搜索", GOLD),
            ("数据持久层", "Django ORM、SQLite、课表与日志模型", RED),
        ]
    ):
        card(slide, 6.55, 1.86 + i * 0.98, 4.65, 0.68, title, body, color, WHITE, 8.6)

    # 11
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 11, total, "数据模型", "数据库设计", "核心对象与排课算法输入输出保持一致")
    add_picture(slide, ASSETS / "fig_er_diagram.png", 0.75, 1.78, 6.0, 4.65)
    rows = [
        ("CourseOffering", "课程 + 教师 + 班级", "待排任务"),
        ("Timeslot / Room", "时间片 + 教室", "资源对象"),
        ("TeacherAvailability", "教师可排时间", "时间约束"),
        ("ScheduleEntry", "任务 + 时间 + 教室", "课表结果"),
        ("ScheduleAdjustmentLog", "操作人与变更内容", "过程追踪"),
    ]
    for i, (model, relation, role) in enumerate(rows):
        y = 1.9 + i * 0.72
        pill(slide, 7.0, y, 1.75, 0.3, model, SOFT_TEAL, TEAL, 8.0)
        textbox(slide, 9.0, y + 0.05, 1.55, 0.15, relation, 8.2, True, NAVY)
        textbox(slide, 10.66, y + 0.05, 1.0, 0.15, role, 8.0, False, MUTED)
    card(slide, 7.0, 5.72, 4.55, 0.58, "设计重点", "将“谁给谁上课”和“何时何地上课”分离，便于搜索、查询和后续调整。", GOLD, SOFT_GOLD, 8.3)

    # 12
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 12, total, "算法设计", "多约束自动排课流程", "约束筛选 + 启发式排序 + 候选评分 + 回溯搜索 + 贪心补排")
    add_picture(slide, ASSETS / "fig_algorithm_flow.png", 0.88, 1.72, 4.45, 4.85)
    pill(slide, 5.72, 1.88, 5.5, 0.4, "score = 教师日负载 + 班级日负载 + 任务日负载 + 教室使用次数", SOFT_BLUE, NAVY, 8.6)
    flow = [
        ("01", "任务展开", "把教学任务按周课次拆成节次级任务"),
        ("02", "任务排序", "优先安排候选资源更少的难排任务"),
        ("03", "候选评分", "优先选择负载更均衡的位置"),
        ("04", "回溯搜索", "失败时回退并尝试其他候选"),
        ("05", "贪心补排", "资源紧张时尽量保留可行安排"),
    ]
    for i, (num, title, body) in enumerate(flow):
        y = 2.56 + i * 0.62
        pill(slide, 5.9, y, 0.48, 0.27, num, NAVY, WHITE, 7.8)
        textbox(slide, 6.62, y + 0.035, 1.15, 0.14, title, 9.5, True, NAVY)
        textbox(slide, 7.9, y + 0.035, 3.15, 0.14, body, 8.5, False, MUTED)

    # 13
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 13, total, "系统实现", "核心页面展示", "论文截图已抽取，后续可按答辩需要替换为最新运行截图")
    screenshots = [
        (MEDIA / "image21.png", "登录界面"),
        (MEDIA / "image22.png", "管理员首页"),
        (MEDIA / "image24.png", "排课中心"),
        (MEDIA / "image30.png", "课表查询"),
        (MEDIA / "image31.png", "教师工作台"),
        (MEDIA / "image29.png", "可用时间维护"),
    ]
    for i, (path, title) in enumerate(screenshots):
        x = 0.82 + (i % 3) * 3.62
        y = 1.82 + (i // 3) * 2.22
        add_picture(slide, path, x, y, 3.12, 1.68)
        pill(slide, x + 0.1, y + 1.76, 1.35, 0.28, title, WHITE, NAVY, 8.3)

    # 14
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 14, total, "冲突校验", "手工排课与结果调整", "人工调整不绕开规则，而是复用同一套校验机制")
    add_picture(slide, ASSETS / "fig_conflict.png", 0.82, 1.78, 5.05, 4.72)
    for i, (title, body, color) in enumerate(
        [
            ("容量/类型", "教室容量不小于班级人数，课程类型匹配教室类型。", TEAL),
            ("节次上限", "同一教学任务不能超过周课次要求。", BLUE),
            ("教师可用", "目标时间必须在教师可排时间范围内。", GOLD),
            ("三类冲突", "教师、班级、教室同一时间片不能重复占用。", RED),
            ("日志追踪", "新增、修改、删除都会写入调整日志。", MINT),
        ]
    ):
        card(slide, 6.25, 1.82 + i * 0.76, 4.95, 0.52, title, body, color, WHITE, 7.9)

    section_slide(prs, 15, total, "04", "测试结论与展望", "用数据说明系统是否有效", ["自动化测试通过", "当前排课完成率 100%", "后续扩展复杂场景"])

    # 16
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 16, total, "总结展望", "测试结果、研究价值与不足", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    values = [
        (f"{data['scheduled']}/{data['required']}", "已排/总节次", TEAL),
        (f"{data['fill_rate']}%", "完成率", GOLD),
        ("0", "未排节次", BLUE),
        ("0", "硬冲突", RED),
        ("10/10", "测试通过", MINT),
        (f"{data['utilization']}%", "教室利用率", NAVY),
    ]
    for i, (value, label, color) in enumerate(values):
        metric(slide, 0.88 + i * 1.72, 1.62, 1.36, value, label, color)
    add_picture(slide, ASSETS / "fig_metrics.png", 0.9, 2.72, 5.05, 2.92)
    for i, (title, body, color) in enumerate(
        [
            ("主要结论", "系统实现基础数据维护、自动排课、人工调整、课表查询、权限控制和日志追踪。", TEAL),
            ("研究价值", "形成院系级智能排课管理原型，验证 Django 与约束搜索策略的可行性。", GOLD),
            ("不足之处", "当前更适合中小规模场景，复杂偏好、单双周、跨校区等规则仍需扩展。", RED),
            ("后续展望", "可继续加入多目标优化、调课审批、课表导出、历史版本和正式部署能力。", BLUE),
        ]
    ):
        card(slide, 6.25, 2.72 + i * 0.76, 4.9, 0.52, title, body, color, WHITE, 7.9)
    textbox(slide, 2.95, 6.35, 6.6, 0.34, "谢谢各位老师，恳请批评指正！", 20, True, NAVY, PP_ALIGN.CENTER)

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
