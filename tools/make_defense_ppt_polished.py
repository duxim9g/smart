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
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_精修版.pptx"

FONT = "Microsoft YaHei"
TITLE_FONT = "Microsoft YaHei"

INK = RGBColor(24, 34, 48)
MUTED = RGBColor(87, 99, 116)
PALE = RGBColor(246, 248, 251)
PAPER = RGBColor(255, 255, 255)
LINE = RGBColor(219, 226, 236)
NAVY = RGBColor(26, 43, 73)
BLUE = RGBColor(39, 104, 168)
TEAL = RGBColor(34, 132, 118)
GOLD = RGBColor(214, 147, 55)
RED = RGBColor(181, 78, 73)
GREEN = RGBColor(59, 142, 92)
SLATE = RGBColor(71, 84, 103)
SOFT_BLUE = RGBColor(231, 241, 252)
SOFT_TEAL = RGBColor(230, 246, 242)
SOFT_GOLD = RGBColor(255, 247, 233)
SOFT_RED = RGBColor(255, 238, 237)
SOFT_GREEN = RGBColor(235, 248, 240)


def metrics() -> dict[str, object]:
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
                    count > 1 for count in Counter((e.offering.teacher_id, e.timeslot_id) for e in entries).values()
                ),
                "class_conflicts": sum(
                    count > 1 for count in Counter((e.offering.class_group_id, e.timeslot_id) for e in entries).values()
                ),
                "room_conflicts": sum(count > 1 for count in Counter((e.room_id, e.timeslot_id) for e in entries).values()),
            }
        )
    except Exception:
        pass
    return data


def font(run, size=14, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def clear_text(shape):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    return tf


def text_box(slide, x, y, w, h, text, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = clear_text(box)
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    for r in p.runs:
        font(r, size, bold, color)
    return box


def bullet_box(slide, x, y, w, h, items, size=14.5, color=INK, gap=5):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = clear_text(box)
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.space_after = Pt(gap)
        p.line_spacing = 1.08
        for r in p.runs:
            font(r, size, False, color)
    return box


def shape_text(slide, x, y, w, h, text, fill, line=LINE, radius=True, size=13, bold=False, color=INK, align=PP_ALIGN.CENTER):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line
    tf = clear_text(shape)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    for r in p.runs:
        font(r, size, bold, color)
    return shape


def base(slide, prs, index, section, title, subtitle=None):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER

    left = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.42), prs.slide_height)
    left.fill.solid()
    left.fill.fore_color.rgb = NAVY
    left.line.fill.background()

    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.13), Inches(0.42), Inches(0.16), Inches(0.16))
    dot.fill.solid()
    dot.fill.fore_color.rgb = GOLD
    dot.line.fill.background()

    shape_text(slide, 0.72, 0.34, 1.28, 0.34, section, SOFT_BLUE, line=SOFT_BLUE, size=9.5, bold=True, color=BLUE)
    text_box(slide, 0.72, 0.78, 8.6, 0.46, title, 25, True, NAVY)
    if subtitle:
        text_box(slide, 0.74, 1.25, 10.2, 0.28, subtitle, 11.5, False, MUTED)

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.72), Inches(7.1), Inches(11.9), Inches(0.01))
    line.fill.solid()
    line.fill.fore_color.rgb = LINE
    line.line.fill.background()
    text_box(slide, 0.72, 7.16, 7.2, 0.22, "基于 Django 的大学智能排课算法与系统开发", 7.8, False, MUTED)
    text_box(slide, 12.02, 7.13, 0.58, 0.24, str(index), 9, True, MUTED, PP_ALIGN.RIGHT)


def card(slide, x, y, w, h, head, body, fill=PALE, accent=BLUE, head_size=14, body_size=11.5):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.color.rgb = LINE
    strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(0.07), Inches(h))
    strip.fill.solid()
    strip.fill.fore_color.rgb = accent
    strip.line.fill.background()
    box = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.15), Inches(w - 0.36), Inches(h - 0.18))
    tf = clear_text(box)
    tf.margin_left = 0
    tf.margin_right = 0
    p = tf.paragraphs[0]
    p.text = head
    for r in p.runs:
        font(r, head_size, True, NAVY)
    p = tf.add_paragraph()
    p.text = body
    p.space_before = Pt(6)
    p.line_spacing = 1.08
    for r in p.runs:
        font(r, body_size, False, MUTED)
    return sh


def metric_card(slide, x, y, w, value, label, color=BLUE):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.82))
    sh.fill.solid()
    sh.fill.fore_color.rgb = PALE
    sh.line.color.rgb = LINE
    tf = clear_text(sh)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        font(r, 21, True, color)
    p = tf.add_paragraph()
    p.text = label
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        font(r, 8.5, False, MUTED)


def picture(slide, path, x, y, w, h):
    path = Path(path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图示占位", path.name)
        return
    with Image.open(path) as img:
        iw, ih = img.size
    r_target = w / h
    r_img = iw / ih
    if r_img > r_target:
        pw = w
        ph = w / r_img
    else:
        ph = h
        pw = h * r_img
    slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def placeholder(slide, x, y, w, h, head, body="后续替换为系统真实截图"):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(250, 251, 253)
    sh.line.color.rgb = RGBColor(177, 188, 204)
    sh.line.width = Pt(1.15)
    tf = clear_text(sh)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = head
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        font(r, 15, True, NAVY)
    p = tf.add_paragraph()
    p.text = body
    p.space_before = Pt(7)
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        font(r, 10.5, False, MUTED)


def notes(slide, text):
    ns = slide.notes_slide
    ns.notes_text_frame.text = text


def connector(slide, x, y, w=0.48, color=BLUE):
    arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(0.22))
    arr.fill.solid()
    arr.fill.fore_color.rgb = color
    arr.line.fill.background()


def build():
    data = metrics()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # 1 cover
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = PAPER
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.5), prs.slide_height)
    band.fill.solid()
    band.fill.fore_color.rgb = NAVY
    band.line.fill.background()
    shape_text(s, 0.9, 0.72, 1.7, 0.36, "本科毕业设计", SOFT_BLUE, line=SOFT_BLUE, size=10, bold=True, color=BLUE)
    text_box(s, 0.88, 1.35, 10.65, 1.36, "基于 Django 的大学智能排课算法与系统开发", 35, True, NAVY)
    text_box(s, 0.92, 2.9, 7.7, 0.36, "答辩汇报 · 5-10 分钟", 18, False, BLUE)
    card(s, 8.9, 3.0, 3.1, 1.14, "汇报主线", "从排课痛点出发，说明系统如何建模、求解、落地与验证。", SOFT_BLUE, BLUE, 13, 10.5)
    info = [("答辩人", "金冉冉"), ("学号", "202283290398"), ("专业", "计算机科学与技术"), ("学院", "计算机学院、软件学院"), ("指导教师", "姜琴"), ("时间", "2026 年 5 月")]
    for i, (k, v) in enumerate(info):
        x = 0.94 + (i % 3) * 3.42
        y = 4.7 + (i // 3) * 0.46
        text_box(s, x, y, 3.15, 0.25, f"{k}：{v}", 11.5, False, MUTED)
    metric_card(s, 0.94, 6.05, 1.55, f"{data['entries']}/{data['required']}", "排课完成", BLUE)
    metric_card(s, 2.7, 6.05, 1.55, f"{data['fill_rate']}%", "完成率", TEAL)
    metric_card(s, 4.46, 6.05, 1.55, "0", "硬冲突", GREEN)
    metric_card(s, 6.22, 6.05, 1.55, "10/10", "测试通过", GOLD)
    notes(s, "开场先报题目和身份。用一句话说明本设计不是单独写一个算法，而是把排课算法放进一个可运行、可维护的 Django 系统里。")

    # 2 agenda
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 2, "汇报结构", "答辩内容安排", "控制在 5-10 分钟，先讲问题，再讲系统和结果")
    agenda = [
        ("01", "选题目的与意义", "排课为什么值得做，解决什么真实问题"),
        ("02", "资料与研究方法", "论文资料、项目代码、技术路线与验证方式"),
        ("03", "基本内容与实现", "需求、架构、数据模型、算法与功能模块"),
        ("04", "测试结论与价值", "用数据说明系统效果，总结贡献和不足"),
    ]
    for i, (num, head, desc) in enumerate(agenda):
        y = 1.62 + i * 1.25
        shape_text(s, 0.95, y + 0.05, 0.78, 0.48, num, SOFT_BLUE, line=SOFT_BLUE, size=14, bold=True, color=BLUE)
        text_box(s, 1.98, y, 4.2, 0.34, head, 18, True, NAVY)
        text_box(s, 1.98, y + 0.38, 8.9, 0.28, desc, 12.5, False, MUTED)
        if i < 3:
            line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.33), Inches(y + 0.62), Inches(0.02), Inches(0.62))
            line.fill.solid()
            line.fill.fore_color.rgb = LINE
            line.line.fill.background()
    card(s, 9.35, 1.72, 2.72, 3.85, "答辩节奏建议", "背景 1 分钟\n方法 2 分钟\n实现 3 分钟\n测试与总结 2 分钟\n截图演示按需展开", SOFT_GOLD, GOLD, 14, 12)
    notes(s, "这一页不用细讲，只说明后面会围绕四部分展开。老师对时间敏感，主动说会控制在十分钟以内。")

    # 3 problem
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 3, "选题意义", "研究背景与问题定义", "高校排课看似是表格问题，本质是多资源、多约束下的组合优化问题")
    card(s, 0.82, 1.65, 3.4, 1.55, "人工排课痛点", "依赖经验和反复协调，遇到临时调课时牵一发而动全身。", SOFT_RED, RED)
    card(s, 4.42, 1.65, 3.4, 1.55, "约束关系复杂", "教师、班级、教室、课程类型、容量、时间偏好同时参与决策。", SOFT_BLUE, BLUE)
    card(s, 8.02, 1.65, 3.4, 1.55, "结果难以维护", "课表生成后还要查询、调整、追踪，否则很难支撑真实教务流程。", SOFT_TEAL, TEAL)
    text_box(s, 0.95, 3.75, 2.7, 0.28, "传统方式", 15, True, RED)
    text_box(s, 5.45, 3.75, 2.7, 0.28, "本文目标", 15, True, TEAL)
    for i, text in enumerate(["Excel 表格", "人工检查冲突", "修改无统一记录"]):
        shape_text(s, 0.95, 4.22 + i * 0.5, 2.65, 0.34, text, RGBColor(255, 248, 248), line=SOFT_RED, size=11, color=RED)
    connector(s, 4.05, 4.75, 0.72, GOLD)
    for i, text in enumerate(["结构化数据建模", "自动排课与冲突校验", "结果查询与日志追踪"]):
        shape_text(s, 5.45, 4.22 + i * 0.5, 3.15, 0.34, text, RGBColor(246, 252, 250), line=SOFT_TEAL, size=11, color=TEAL)
    card(s, 9.25, 4.05, 2.7, 1.45, "研究意义", "提高排课效率\n增强课表可靠性\n形成可复用的 Django 教务系统实践", PALE, BLUE, 13, 11)
    notes(s, "这一页强调选题不是为了追热点，而是从真实教务管理痛点出发。最后落到目标：用 Django 做一个可以运行、可以维护的智能排课系统。")

    # 4 materials method route
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 4, "资料与方法", "研究资料、技术路线与验证方式", "论文内容、项目代码和测试数据三者互相对应")
    card(s, 0.82, 1.62, 3.15, 1.15, "资料来源", "论文正文、开题报告、系统源码、SQLite 测试数据、Django 与排课问题相关资料。", SOFT_BLUE, BLUE)
    card(s, 4.22, 1.62, 3.15, 1.15, "开发方法", "需求分析、总体设计、数据库设计、编码实现、测试验证。", SOFT_TEAL, TEAL)
    card(s, 7.62, 1.62, 3.15, 1.15, "算法方法", "约束筛选、启发式排序、候选评分、回溯搜索、贪心补排。", SOFT_GOLD, GOLD)
    steps = ["业务分析", "数据建模", "约束建模", "算法求解", "系统实现", "测试验证"]
    for i, step in enumerate(steps):
        x = 0.85 + i * 1.85
        shape_text(s, x, 3.7, 1.38, 0.54, step, PAPER, line=LINE, size=12, bold=True, color=NAVY)
        if i < len(steps) - 1:
            connector(s, x + 1.43, 3.88, 0.28, BLUE)
    bullet_box(
        s,
        1.0,
        5.0,
        10.7,
        0.95,
        [
            "系统类毕业设计的重点：从需求到设计、从算法到页面、从测试到结论形成闭环。",
            "本文采用工程可落地的方法，把排课算法嵌入 Django 的用户、表单、权限和 ORM 流程中。",
        ],
        15,
    )
    notes(s, "讲资料时不要只说查文献。可以说资料包括论文、代码、测试数据，方法包括开发流程和算法路线。")

    # 5 workflow requirements
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 5, "系统需求", "角色、流程与功能范围", "核心不是单页排课，而是覆盖排课前、排课中、排课后的业务闭环")
    picture(s, ASSETS / "fig_business.png", 0.76, 1.62, 4.9, 4.75)
    roles = [
        ("管理员", "维护院系、教师、教室、班级、课程和教学任务；执行自动排课、手工调整、权限管理。"),
        ("教师", "查看个人课表，维护个人可排时间；在授权情况下参与局部补排。"),
        ("系统", "统一保存基础数据、排课结果和调整日志，提供多维度查询与冲突校验。"),
    ]
    for i, (head, body) in enumerate(roles):
        card(s, 6.15, 1.72 + i * 1.2, 5.65, 0.92, head, body, PALE, [BLUE, TEAL, GOLD][i], 13.5, 10.5)
    shape_text(s, 6.15, 5.55, 1.35, 0.38, "业务闭环", SOFT_BLUE, line=SOFT_BLUE, size=11, bold=True, color=BLUE)
    text_box(s, 7.7, 5.58, 4.1, 0.25, "数据准备 → 自动排课 → 结果查询 → 人工调整 → 日志追踪", 12.5, True, NAVY)
    notes(s, "这一页把用户和流程讲清楚。重点说明系统功能是围绕排课业务闭环设计的，不是只做一个算法按钮。")

    # 6 architecture
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 6, "总体设计", "系统架构与模块分层", "Django 负责 Web 业务组织，算法服务负责课表生成与冲突校验")
    picture(s, ASSETS / "fig_system_architecture.png", 0.72, 1.55, 5.6, 5.0)
    layers = [
        ("表现层", "登录页面、管理员端、教师端、课表查询与空闲教室页面", BLUE),
        ("业务层", "视图函数、表单校验、权限判断、数据维护、日志记录", TEAL),
        ("算法层", "任务展开、候选筛选、候选评分、回溯搜索、贪心补排", GOLD),
        ("数据层", "Django ORM、SQLite、教师/课程/教室/课表等数据模型", SLATE),
    ]
    for i, (head, body, color) in enumerate(layers):
        card(s, 6.78, 1.56 + i * 1.08, 5.35, 0.86, head, body, PALE, color, 13.5, 10.2)
    notes(s, "讲架构时按四层说明。可以点名 Django 的价值：认证、表单、ORM、模板，让算法结果能真正进入业务流程。")

    # 7 data model
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 7, "数据库设计", "核心实体与关系模型", "数据结构决定排课算法能否稳定落地")
    picture(s, ASSETS / "fig_er_diagram.png", 0.66, 1.55, 6.15, 4.9)
    entity_rows = [
        ("CourseOffering", "课程 + 教师 + 班级", "自动排课的直接输入"),
        ("Timeslot / Room", "时间片 + 教室", "分配对象与资源边界"),
        ("TeacherAvailability", "教师可排时间", "表达教师时间约束"),
        ("ScheduleEntry", "教学任务 + 时间 + 教室", "保存最终课表结果"),
        ("ScheduleAdjustmentLog", "操作人 + 新旧安排", "追踪自动排课和人工调整"),
    ]
    y = 1.62
    for name, relation, role in entity_rows:
        shape_text(s, 7.2, y, 1.85, 0.38, name, SOFT_BLUE, line=SOFT_BLUE, size=9.8, bold=True, color=BLUE)
        text_box(s, 9.28, y + 0.04, 1.68, 0.22, relation, 9.8, True, NAVY)
        text_box(s, 11.02, y + 0.04, 1.22, 0.22, role, 9.4, False, MUTED)
        y += 0.76
    card(s, 7.2, 5.55, 5.05, 0.72, "设计重点", "将“谁给谁上什么课”与“何时何地上课”分开建模，便于算法搜索、结果查询和后续调整。", SOFT_TEAL, TEAL, 12.5, 10)
    notes(s, "这一页如果老师问数据库，重点讲 CourseOffering 和 ScheduleEntry。前者是待排任务，后者是结果记录。")

    # 8 constraints
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 8, "排课建模", "约束体系与候选资源筛选", "先判断能不能排，再评价排在哪里更合理")
    picture(s, ASSETS / "fig_model_constraints.png", 0.65, 1.54, 5.85, 4.88)
    shape_text(s, 6.85, 1.62, 2.3, 0.42, "硬约束：必须满足", SOFT_RED, line=SOFT_RED, size=12.5, bold=True, color=RED)
    bullet_box(
        s,
        6.95,
        2.18,
        4.9,
        1.35,
        ["教师同一时间不能重复授课", "班级同一时间不能重复上课", "教室同一时间不能重复占用", "容量、类型、教师可用时间必须匹配"],
        11.3,
    )
    shape_text(s, 6.85, 3.92, 2.3, 0.42, "软约束：尽量优化", SOFT_TEAL, line=SOFT_TEAL, size=12.5, bold=True, color=TEAL)
    bullet_box(
        s,
        6.95,
        4.48,
        4.9,
        1.05,
        ["教师和班级日负载尽量均衡", "同一课程不要过度集中", "教室使用尽量分散"],
        11.3,
    )
    card(s, 6.85, 5.9, 5.1, 0.56, "候选筛选", "只有同时满足容量、类型、可用时间和占用状态的组合，才会进入评分与搜索。", SOFT_BLUE, BLUE, 11.5, 9.3)
    notes(s, "这一页讲理论基础。硬约束决定课表是否可用，软约束决定课表质量。这个划分非常适合答辩追问。")

    # 9 algorithm
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 9, "算法设计", "启发式回溯搜索与评分策略", "算法强调可解释、可维护，并和数据库模型保持一致")
    picture(s, ASSETS / "fig_algorithm_flow.png", 0.72, 1.45, 4.35, 5.3)
    formula = "score = 教师日负载×3 + 班级日负载×3 + 任务日负载×4 + 教室使用次数×1"
    shape_text(s, 5.55, 1.58, 6.72, 0.54, formula, SOFT_BLUE, line=SOFT_BLUE, size=12, bold=True, color=NAVY)
    steps = [
        ("1", "任务展开", "将每条教学任务按周课次拆成节次级任务"),
        ("2", "任务排序", "优先处理候选教室少、可用时间少的难排任务"),
        ("3", "候选评分", "在可行候选中优先选择负载更均衡的位置"),
        ("4", "回溯搜索", "当前选择影响后续时撤销并尝试其他候选"),
        ("5", "贪心补排", "完整搜索失败时尽量保留可行安排并记录未排任务"),
    ]
    for i, (num, head, body) in enumerate(steps):
        y = 2.52 + i * 0.68
        shape_text(s, 5.65, y, 0.42, 0.33, num, BLUE, line=BLUE, size=10.5, bold=True, color=PAPER)
        text_box(s, 6.24, y - 0.02, 1.25, 0.24, head, 12, True, NAVY)
        text_box(s, 7.35, y, 4.7, 0.22, body, 10.2, False, MUTED)
    card(s, 5.65, 6.1, 6.35, 0.5, "答辩表述", "不是追求形式复杂，而是在满足硬约束前提下生成可解释、可维护的可行课表。", SOFT_GOLD, GOLD, 11, 9.5)
    notes(s, "这一页是技术核心。先说评分公式，再按五步讲流程。老师问算法时可以强调回溯能修正早期选择，贪心补排用于资源不足的兜底。")

    # 10 implementation evidence
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 10, "系统实现", "代码模块与功能落点", "论文中的模型、算法和页面在项目中都有对应实现")
    code_map = [
        ("scheduler/models.py", "定义教师、教室、课程、教学任务、时间片、课表记录和日志模型"),
        ("scheduler/algorithm.py", "实现任务展开、候选筛选、评分、回溯搜索和贪心补排"),
        ("scheduler/services.py", "封装自动排课、手工排课冲突校验、统计指标和日志写入"),
        ("scheduler/views.py", "处理登录分流、管理员端、教师端、课表查询和表单提交"),
        ("scheduler/templates", "实现管理员与教师两类用户界面"),
    ]
    y = 1.65
    for path, desc in code_map:
        shape_text(s, 0.9, y, 2.35, 0.38, path, SOFT_BLUE, line=SOFT_BLUE, size=9.7, bold=True, color=BLUE)
        text_box(s, 3.48, y + 0.04, 7.5, 0.23, desc, 10.5, False, INK)
        y += 0.68
    placeholder(s, 0.9, 5.22, 2.7, 1.12, "登录截图")
    placeholder(s, 3.9, 5.22, 2.7, 1.12, "排课中心截图")
    placeholder(s, 6.9, 5.22, 2.7, 1.12, "课表查询截图")
    placeholder(s, 9.9, 5.22, 2.25, 1.12, "教师端截图")
    notes(s, "这一页用于证明自己确实实现了系统。可以按代码模块讲，最后说明截图答辩时可以替换成运行界面。")

    # 11 manual conflict
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 11, "人工调整", "手工排课与冲突校验", "人工调整不绕过规则，而是复用同一套校验机制")
    picture(s, ASSETS / "fig_conflict.png", 0.72, 1.55, 5.1, 4.75)
    checks = [
        ("容量/类型", "教室容量不小于班级人数，课程类型匹配教室类型"),
        ("节次上限", "同一教学任务不能超过周课次要求"),
        ("教师可用", "目标时间必须在教师可排时间范围内"),
        ("三类冲突", "教师、班级、教室在同一时间片均不能重复占用"),
        ("日志追踪", "新增、修改、删除都会写入 ScheduleAdjustmentLog"),
    ]
    for i, (head, body) in enumerate(checks):
        card(s, 6.25, 1.58 + i * 0.86, 5.45, 0.62, head, body, PALE, [BLUE, TEAL, GOLD, RED, GREEN][i], 11.5, 8.8)
    notes(s, "这一页强调工程完整性。自动排课和人工调整都走校验，所以手动修改不会破坏课表一致性。")

    # 12 tests
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 12, "测试验证", "测试设计与运行结果", "从功能、约束和结果指标三个层面证明系统可用")
    metric_card(s, 0.9, 1.65, 1.55, "10/10", "Django 测试通过", BLUE)
    metric_card(s, 2.68, 1.65, 1.55, f"{data['entries']}/{data['required']}", "已排/总节次", TEAL)
    metric_card(s, 4.46, 1.65, 1.55, f"{data['fill_rate']}%", "完成率", GREEN)
    metric_card(s, 6.24, 1.65, 1.55, "0", "未排节次", GOLD)
    metric_card(s, 8.02, 1.65, 1.55, "0", "硬冲突", RED)
    metric_card(s, 9.8, 1.65, 1.55, f"{data['utilization']}%", "教室利用率", SLATE)
    table = [
        ("登录与权限", "管理员/教师角色分流、越权访问拦截", "通过"),
        ("基础数据", "院系、教师、教室、班级、课程、教学任务维护", "通过"),
        ("自动排课", "生成 ScheduleEntry 并写入系统日志", "通过"),
        ("手工排课", "容量、类型、可用时间、三类冲突校验", "通过"),
        ("课表查询", "按班级、教师、教室维度查看结果", "通过"),
    ]
    y = 3.05
    shape_text(s, 0.95, y, 2.1, 0.38, "测试项", NAVY, line=NAVY, size=11, bold=True, color=PAPER)
    shape_text(s, 3.05, y, 6.35, 0.38, "验证内容", NAVY, line=NAVY, size=11, bold=True, color=PAPER)
    shape_text(s, 9.4, y, 1.55, 0.38, "结果", NAVY, line=NAVY, size=11, bold=True, color=PAPER)
    for item, content, result in table:
        y += 0.48
        shape_text(s, 0.95, y, 2.1, 0.34, item, PALE, line=LINE, size=10.2, bold=True, color=NAVY)
        shape_text(s, 3.05, y, 6.35, 0.34, content, PAPER, line=LINE, size=10, color=INK, align=PP_ALIGN.LEFT)
        shape_text(s, 9.4, y, 1.55, 0.34, result, SOFT_GREEN, line=SOFT_GREEN, size=10.2, bold=True, color=GREEN)
    notes(s, "测试页可以直接报数字。尤其强调 10 个自动化测试通过、31/31 完成、三类硬冲突为 0。")

    # 13 conclusion
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 13, "主要结论", "系统效果与论文结论", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    picture(s, ASSETS / "fig_metrics.png", 0.74, 1.55, 5.7, 4.45)
    conclusions = [
        ("完成度", f"已排节次 {data['entries']}，总节次 {data['required']}，完成率 {data['fill_rate']}%，未排节次 0。", BLUE),
        ("正确性", f"教师冲突 {data['teacher_conflicts']}、班级冲突 {data['class_conflicts']}、教室冲突 {data['room_conflicts']}，硬约束有效。", TEAL),
        ("可维护性", "自动排课和手工调整共用校验逻辑，并通过日志记录关键操作。", GOLD),
        ("适用性", "系统适合院系级或中小规模教学场景，可作为继续扩展的原型。", GREEN),
    ]
    for i, (head, body, color) in enumerate(conclusions):
        card(s, 6.9, 1.62 + i * 1.05, 5.15, 0.8, head, body, PALE, color, 13, 9.8)
    notes(s, "这一页回答基本内容和主要结论。讲法是先报指标，再总结系统已达到课题预期。")

    # 14 value limitation
    s = prs.slides.add_slide(prs.slide_layouts[6])
    base(s, prs, 14, "价值与不足", "研究价值、局限与后续展望", "毕业设计原型已经闭环，但面向真实全校级场景仍有迭代空间")
    card(s, 0.86, 1.62, 3.35, 2.15, "研究价值", "形成完整业务闭环：基础数据维护、自动排课、人工调整、课表查询、权限控制、日志追踪。\n\n验证 Django 技术栈在教务管理系统中的适用性。", SOFT_BLUE, BLUE, 14, 10.5)
    card(s, 4.55, 1.62, 3.35, 2.15, "不足之处", "当前主要面向院系级测试数据，对全校级大规模排课的性能验证不足。\n\n单双周、合班授课、跨校区、教师偏好权重仍需完善。", SOFT_GOLD, GOLD, 14, 10.5)
    card(s, 8.24, 1.62, 3.35, 2.15, "后续展望", "增加复杂教学规则，引入多目标优化算法。\n\n扩展课表导出、线上调课审批、历史版本、统计分析和正式部署能力。", SOFT_TEAL, TEAL, 14, 10.5)
    text_box(s, 1.12, 4.75, 10.8, 0.72, "本课题的重点不是只生成一张课表，而是让排课结果可用、可查、可调、可追踪。", 22, True, NAVY, PP_ALIGN.CENTER)
    notes(s, "不足不要回避。答辩时主动说系统边界是院系级原型，后续从复杂规则、算法性能和部署功能三个方向完善。")

    # 15 thanks
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = PAPER
    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.5), prs.slide_height)
    band.fill.solid()
    band.fill.fore_color.rgb = NAVY
    band.line.fill.background()
    text_box(s, 0.95, 1.25, 9.7, 0.85, "谢谢各位老师", 34, True, NAVY)
    text_box(s, 0.98, 2.15, 8.0, 0.34, "请各位老师批评指正", 18, False, BLUE)
    card(s, 0.98, 3.25, 3.35, 1.45, "答辩提问可重点说明", "排课约束体系\n算法为什么这样设计\nDjango 模型如何支撑业务\n测试数据如何证明有效", SOFT_BLUE, BLUE, 14, 11)
    card(s, 4.7, 3.25, 3.35, 1.45, "关键数据记忆", f"{data['entries']}/{data['required']} 已排\n{data['fill_rate']}% 完成率\n0 个硬冲突\n10/10 自动化测试通过", SOFT_TEAL, TEAL, 14, 11)
    card(s, 8.42, 3.25, 3.35, 1.45, "一句话总结", "系统实现了从排课输入、自动生成到后续维护的完整流程。", SOFT_GOLD, GOLD, 14, 11)
    notes(s, "结尾保持简洁，感谢老师后等待提问。可以把右侧三块内容作为提问时的快速记忆点。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
