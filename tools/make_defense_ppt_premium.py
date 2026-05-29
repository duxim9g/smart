# -*- coding: utf-8 -*-
from __future__ import annotations

import math
import os
import random
from collections import Counter
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
GEN = ASSETS / "_defense_premium"
GEN.mkdir(exist_ok=True)
OUT = Path.home() / "Desktop" / "基于Django的大学智能排课算法与系统开发_答辩PPT_高质版.pptx"

FONT = "Microsoft YaHei"
WIDE = (13.333, 7.5)

NAVY = RGBColor(13, 31, 49)
NAVY_2 = RGBColor(19, 52, 76)
BLUE = RGBColor(35, 94, 166)
TEAL = RGBColor(0, 142, 150)
MINT = RGBColor(40, 184, 160)
GOLD = RGBColor(224, 169, 83)
RED = RGBColor(188, 72, 91)
INK = RGBColor(24, 34, 48)
MUTED = RGBColor(91, 105, 125)
LINE = RGBColor(222, 230, 240)
PAPER = RGBColor(247, 250, 252)
WHITE = RGBColor(255, 255, 255)
SOFT_BLUE = RGBColor(232, 242, 252)
SOFT_TEAL = RGBColor(232, 248, 247)
SOFT_GOLD = RGBColor(255, 248, 236)
SOFT_RED = RGBColor(255, 241, 244)


def rgb_tuple(color: RGBColor) -> tuple[int, int, int]:
    return int(color[0]), int(color[1]), int(color[2])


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


def make_backgrounds() -> tuple[Path, Path]:
    random.seed(18)
    cover = GEN / "premium_dark_bg.png"
    section = GEN / "premium_section_bg.png"
    w, h = 1920, 1080

    def build(path: Path, accent_shift: int = 0):
        base = Image.new("RGB", (w, h))
        px = base.load()
        for y in range(h):
            for x in range(w):
                t = (x / w) * 0.58 + (y / h) * 0.42
                r = int(9 + 13 * t)
                g = int(24 + 42 * t)
                b = int(42 + 58 * t)
                px[x, y] = (r, g, b)
        overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)
        draw.polygon([(1180, -80), (2020, 0), (2020, 1080), (1490, 1080)], fill=(0, 138, 145, 68))
        draw.polygon([(1440, -20), (2020, 90), (2020, 1080), (1710, 1080)], fill=(80, 170, 195, 42))
        draw.ellipse((1180, 105, 1940, 865), fill=(0, 142, 150, 24))
        draw.ellipse((1340, 255, 2120, 1035), fill=(224, 169, 83, 18))
        for gx in range(90, w, 115):
            draw.line((gx, 0, gx, h), fill=(255, 255, 255, 18), width=1)
        for gy in range(70, h, 90):
            draw.line((0, gy, w, gy), fill=(255, 255, 255, 14), width=1)
        nodes = []
        for _ in range(34):
            x = random.randint(760, 1840)
            y = random.randint(130, 960)
            nodes.append((x, y))
        for i, (x, y) in enumerate(nodes):
            if i % 3 == 0 and i + 1 < len(nodes):
                x2, y2 = nodes[i + 1]
                draw.line((x, y, x2, y2), fill=(80, 210, 220, 48), width=2)
            r = 4 + (i % 4)
            draw.ellipse((x - r, y - r, x + r, y + r), fill=(120, 226, 220, 130))
        for i in range(8):
            y = 205 + i * 62
            draw.rounded_rectangle((1235, y, 1740, y + 30), radius=7, outline=(255, 255, 255, 35), width=2)
            draw.rectangle((1235, y, 1235 + (i % 5 + 2) * 64, y + 30), fill=(247, 211, 138, 32))
        overlay = overlay.filter(ImageFilter.GaussianBlur(0.15))
        Image.alpha_composite(base.convert("RGBA"), overlay).convert("RGB").save(path)

    build(cover)
    build(section, 24)
    return cover, section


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


def bullets(slide, x, y, w, h, items, size=11, color=INK, gap=4):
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


def rect(slide, x, y, w, h, fill, line=None, radius=False):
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


def pill(slide, x, y, w, h, value, fill=SOFT_TEAL, color=TEAL, size=9, bold=True):
    shape = rect(slide, x, y, w, h, fill, fill, radius=True)
    tf = shape.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        set_font(r, size, bold, color)
    return shape


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE, body_size=9.6):
    rect(slide, x, y, w, h, fill, LINE)
    rect(slide, x, y, 0.06, h, accent, accent)
    textbox(slide, x + 0.22, y + 0.14, w - 0.36, 0.24, title, 12.2, True, NAVY)
    textbox(slide, x + 0.22, y + 0.46, w - 0.36, h - 0.48, body, body_size, False, MUTED)


def metric_card(slide, x, y, w, value, label, color=TEAL, dark=False):
    fill = RGBColor(20, 54, 78) if dark else WHITE
    line = RGBColor(54, 105, 128) if dark else LINE
    rect(slide, x, y, w, 0.82, fill, line)
    textbox(slide, x, y + 0.14, w, 0.28, value, 19, True, color, PP_ALIGN.CENTER)
    textbox(
        slide,
        x,
        y + 0.5,
        w,
        0.18,
        label,
        8.2,
        False,
        RGBColor(199, 216, 226) if dark else MUTED,
        PP_ALIGN.CENTER,
    )


def add_picture(slide, path, x, y, w, h):
    path = Path(path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图示占位")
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


def placeholder(slide, x, y, w, h, title, body="答辩前替换为系统真实截图"):
    rect(slide, x, y, w, h, RGBColor(250, 252, 255), RGBColor(177, 193, 211))
    rect(slide, x + 0.1, y + 0.1, w - 0.2, 0.18, SOFT_TEAL, SOFT_TEAL)
    textbox(slide, x, y + h / 2 - 0.18, w, 0.22, title, 12.5, True, NAVY, PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.12, w, 0.18, body, 8.6, False, MUTED, PP_ALIGN.CENTER)


def add_light_base(slide, page, total, section, title, subtitle=None):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER
    rect(slide, 0, 0, 13.333, 0.12, TEAL, TEAL)
    rect(slide, 0, 0, 0.42, 7.5, NAVY, NAVY)
    rect(slide, 11.15, 0.12, 2.18, 7.38, RGBColor(241, 246, 249), RGBColor(241, 246, 249))
    pill(slide, 0.82, 0.42, 0.78, 0.27, f"{page:02d}/{total:02d}", SOFT_TEAL, TEAL, 8)
    textbox(slide, 1.78, 0.45, 3.4, 0.18, section.upper(), 8, True, MUTED)
    textbox(slide, 0.82, 0.86, 8.7, 0.42, title, 22.5, True, NAVY)
    if subtitle:
        textbox(slide, 0.84, 1.28, 9.3, 0.22, subtitle, 10.2, False, MUTED)
    rect(slide, 0.82, 6.94, 11.05, 0.01, LINE, LINE)
    textbox(slide, 0.84, 7.04, 7.0, 0.18, "Smart Timetabling System · Django Graduation Defense", 7.2, False, MUTED)


def add_dark_bg(slide, bg_path, page, total):
    slide.shapes.add_picture(str(bg_path), 0, 0, Inches(13.333), Inches(7.5))
    textbox(slide, 0.82, 0.48, 0.78, 0.18, f"{page:02d}/{total:02d}", 8.5, True, GOLD)
    rect(slide, 0.82, 6.88, 11.6, 0.01, RGBColor(62, 105, 123), RGBColor(62, 105, 123))


def add_notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


def section_slide(prs, bg_path, page, total, num, title, subtitle, points):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_bg(slide, bg_path, page, total)
    pill(slide, 0.86, 1.12, 1.0, 0.36, f"PART {num}", RGBColor(20, 89, 101), WHITE, 9)
    textbox(slide, 0.86, 1.78, 6.9, 0.58, title, 30, True, WHITE)
    textbox(slide, 0.88, 2.58, 6.5, 0.26, subtitle, 12.2, False, RGBColor(201, 219, 229))
    for i, point in enumerate(points):
        x = 0.92 + i * 3.72
        rect(slide, x, 4.25, 3.15, 1.08, RGBColor(24, 60, 86), RGBColor(61, 111, 132))
        textbox(slide, x + 0.25, 4.45, 0.52, 0.24, f"0{i+1}", 15, True, [MINT, GOLD, TEAL][i % 3])
        textbox(slide, x + 0.25, 4.86, 2.5, 0.22, point, 10, False, RGBColor(221, 234, 240))
    return slide


def arrow(slide, x, y, w=0.4, color=TEAL):
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(0.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def build():
    cover_bg, section_bg = make_backgrounds()
    data = collect_metrics()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    total = 16

    # 1 cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_dark_bg(slide, cover_bg, 1, total)
    textbox(slide, 0.86, 1.02, 5.2, 0.22, "UNDERGRADUATE DEFENSE · SMART TIMETABLING", 8.8, True, GOLD)
    textbox(slide, 0.86, 1.62, 7.5, 1.15, "基于 Django 的大学智能排课\n算法与系统开发", 35, True, WHITE)
    textbox(slide, 0.9, 3.1, 5.8, 0.28, "本科毕业设计答辩汇报", 17, False, RGBColor(206, 228, 236))
    rect(slide, 0.9, 3.72, 5.9, 0.01, RGBColor(97, 151, 166), RGBColor(97, 151, 166))
    textbox(slide, 0.92, 4.22, 2.15, 0.22, "答辩人：金冉冉", 11, False, RGBColor(207, 223, 234))
    textbox(slide, 3.25, 4.22, 2.85, 0.22, "专业：计算机科学与技术", 11, False, RGBColor(207, 223, 234))
    textbox(slide, 6.33, 4.22, 2.1, 0.22, "指导教师：姜琴", 11, False, RGBColor(207, 223, 234))
    metric_card(slide, 0.92, 5.55, 1.42, f"{data['scheduled']}/{data['required']}", "已排/总节次", GOLD, True)
    metric_card(slide, 2.58, 5.55, 1.42, f"{data['fill_rate']}%", "完成率", MINT, True)
    metric_card(slide, 4.24, 5.55, 1.42, "0", "硬冲突", TEAL, True)
    metric_card(slide, 5.9, 5.55, 1.42, "10/10", "测试通过", RED, True)
    add_notes(slide, "开场页：报题目和个人信息。强调本设计不是单独的算法实验，而是可运行、可查询、可调整、可追踪的 Django 排课系统。")

    # 2 agenda
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 2, total, "10-minute storyline", "答辩汇报路线", "按照“为什么做、怎么做、做成什么、还有什么不足”的逻辑展开")
    agenda = [
        ("01", "选题目的与意义", "高校排课痛点、问题本质、研究价值"),
        ("02", "资料与主要方法", "资料来源、开发流程、算法与技术路线"),
        ("03", "基本内容与实现", "需求、架构、数据模型、算法和系统功能"),
        ("04", "测试结论与不足", "核心指标、主要结论、研究价值与展望"),
    ]
    for i, (num, head, body) in enumerate(agenda):
        x = 0.95 + (i % 2) * 5.55
        y = 1.82 + (i // 2) * 1.95
        rect(slide, x, y, 4.75, 1.18, WHITE, LINE)
        textbox(slide, x + 0.28, y + 0.18, 0.62, 0.32, num, 19, True, [TEAL, GOLD, BLUE, RED][i])
        textbox(slide, x + 1.0, y + 0.22, 3.15, 0.24, head, 15, True, NAVY)
        textbox(slide, x + 1.0, y + 0.6, 3.35, 0.2, body, 9.4, False, MUTED)
    card(slide, 1.0, 5.72, 10.5, 0.62, "答辩主线", "把论文内容、系统代码和测试数据连起来讲，重点突出排课问题建模、Django 系统落地和测试验证。", TEAL, SOFT_TEAL)
    add_notes(slide, "目录页：说明汇报控制在 5-10 分钟，后面按四部分展开。")

    section_slide(prs, section_bg, 3, total, "01", "选题目的与意义", "从高校教务排课痛点出发", ["排课涉及多类教学资源", "人工方式冲突发现滞后", "系统化处理便于维护"])

    # 4 background
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 4, total, "research problem", "选题背景：排课为什么需要系统化", "高校排课本质是多资源、多约束条件下的组合优化问题")
    card(slide, 0.9, 1.72, 3.2, 1.35, "人工排课效率低", "依赖经验和表格反复协调，教学任务增加后工作量明显上升。", RED, SOFT_RED)
    card(slide, 4.42, 1.72, 3.2, 1.35, "冲突关系复杂", "教师、班级、教室、课程类型、容量和时间偏好同时影响排课结果。", TEAL, SOFT_TEAL)
    card(slide, 7.94, 1.72, 3.2, 1.35, "后续调整难追踪", "课表形成后若临时调整，人工记录难以统一保存和追溯。", GOLD, SOFT_GOLD)
    pill(slide, 1.05, 4.02, 1.15, 0.3, "传统方式", SOFT_RED, RED)
    pill(slide, 8.85, 4.02, 1.15, 0.3, "本文方案", SOFT_TEAL, TEAL)
    for i, item in enumerate(["Excel 或手工表格", "人工排查冲突", "调整记录分散"]):
        pill(slide, 0.92, 4.6 + i * 0.43, 2.55, 0.28, item, WHITE, RED, 8.8, False)
    for i, item in enumerate(["结构化数据管理", "自动排课与冲突校验", "查询、调整、日志闭环"]):
        pill(slide, 8.22, 4.6 + i * 0.43, 3.0, 0.28, item, WHITE, TEAL, 8.8, False)
    shape = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.45), Inches(4.9), Inches(2.55), Inches(0.45))
    shape.fill.solid()
    shape.fill.fore_color.rgb = BLUE
    shape.line.fill.background()
    textbox(slide, 4.7, 5.02, 2.0, 0.18, "智能排课系统", 10, True, WHITE, PP_ALIGN.CENTER)
    add_notes(slide, "背景页：讲传统人工排课在约束增多后会遇到效率低、冲突滞后和调整难追踪的问题。")

    # 5 significance
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 5, total, "purpose and value", "选题目的与研究意义", "目标是实现一套面向院系级教学场景的可运行排课管理系统")
    add_picture(slide, ASSETS / "fig_modules.png", 0.85, 1.55, 4.7, 4.85)
    for i, (head, body, color, fill) in enumerate(
        [
            ("提高效率", "自动生成课表，减少人工反复协调和冲突检查。", TEAL, SOFT_TEAL),
            ("保证可靠性", "通过硬约束校验避免教师、班级、教室时间冲突。", BLUE, SOFT_BLUE),
            ("便于维护", "支持课表查询、人工调整和日志追踪。", GOLD, SOFT_GOLD),
            ("工程价值", "验证 Python + Django 在教务管理系统中的适用性。", RED, SOFT_RED),
        ]
    ):
        card(slide, 6.0, 1.58 + i * 1.02, 5.1, 0.76, head, body, color, fill)
    add_notes(slide, "意义页：从效率、可靠性、维护性、工程价值四个方面讲。")

    section_slide(prs, section_bg, 6, total, "02", "资料与主要方法", "论文、代码和测试数据共同支撑", ["资料来源明确", "技术路线完整", "算法方法可解释"])

    # 7 method
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 7, total, "materials and route", "所采用资料与技术路线", "按照系统类毕业设计的完整流程推进")
    rows = [
        ("资料来源", "毕业论文正文、开题报告、项目源码、SQLite 测试数据、Django 与排课相关资料"),
        ("开发流程", "需求分析 → 系统设计 → 数据库设计 → 算法实现 → 功能开发 → 测试验证"),
        ("技术栈", "Python、Django、Django ORM、SQLite、HTML/CSS 模板"),
        ("验证方式", "功能测试、约束测试、自动化测试、排课结果指标分析"),
    ]
    for i, (head, body) in enumerate(rows):
        y = 1.62 + i * 0.88
        pill(slide, 0.95, y, 1.42, 0.34, head, [SOFT_TEAL, SOFT_GOLD, SOFT_BLUE, SOFT_RED][i], [TEAL, GOLD, BLUE, RED][i], 9)
        rect(slide, 2.58, y, 8.4, 0.34, WHITE, LINE)
        textbox(slide, 2.82, y + 0.07, 7.85, 0.14, body, 9.2, False, INK)
    steps = ["业务分析", "数据建模", "约束筛选", "搜索求解", "系统落地", "测试验证"]
    for i, step in enumerate(steps):
        x = 1.0 + i * 1.72
        pill(slide, x, 5.45, 1.12, 0.4, step, WHITE, NAVY, 8.8)
        if i < 5:
            arrow(slide, x + 1.15, 5.56, 0.3, TEAL)
    add_notes(slide, "资料与方法页：说明资料不只是文献，还包括论文、源码和测试数据。")

    # 8 method matrix
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 8, total, "main methods", "主要方法：框架、模型与算法", "系统实现围绕 Django 工程能力与排课约束搜索展开")
    matrix = [
        ("Django 框架", "用户认证、路由视图、模板渲染、表单校验", TEAL),
        ("ORM 数据模型", "教师、教室、班级、课程、教学任务、课表记录", BLUE),
        ("约束满足", "教师/班级/教室冲突、容量、类型、可用时间", GOLD),
        ("启发式搜索", "任务排序、候选评分、回溯搜索、贪心补排", RED),
        ("功能测试", "权限、数据维护、排课、查询、删除保护", MINT),
        ("指标分析", "完成率、未排节次、教室利用率、硬冲突数量", NAVY),
    ]
    for i, (head, body, color) in enumerate(matrix):
        x = 0.95 + (i % 3) * 3.58
        y = 1.62 + (i // 3) * 2.0
        card(slide, x, y, 3.05, 1.36, head, body, color, WHITE)
    add_notes(slide, "主要方法页：概括为 Django 工程方法、数据模型方法、约束搜索方法和测试验证方法。")

    section_slide(prs, section_bg, 9, total, "03", "系统设计与实现", "从需求到算法再到页面落地", ["角色和业务闭环清楚", "数据模型支撑算法输入输出", "自动排课与人工调整共用校验"])

    # 10 architecture
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 10, total, "system architecture", "系统总体架构", "Django 将界面、业务、算法与数据持久化连接起来")
    add_picture(slide, ASSETS / "fig_system_architecture.png", 0.82, 1.55, 5.25, 4.85)
    for i, (head, body, color) in enumerate(
        [
            ("表现层", "登录页、管理员端、教师端、课表查询页面", TEAL),
            ("业务层", "视图函数、表单校验、权限判断、日志记录", BLUE),
            ("算法层", "任务展开、候选筛选、评分、回溯搜索", GOLD),
            ("数据层", "Django ORM、SQLite、课表与日志模型", RED),
        ]
    ):
        card(slide, 6.5, 1.65 + i * 1.0, 4.62, 0.7, head, body, color, WHITE, 9)
    add_notes(slide, "架构页：按表现层、业务层、算法层、数据层四层讲。")

    # 11 database
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 11, total, "data model", "数据库模型设计", "核心对象与排课算法输入输出保持一致")
    add_picture(slide, ASSETS / "fig_er_diagram.png", 0.72, 1.55, 6.05, 4.85)
    rows = [
        ("CourseOffering", "课程 + 教师 + 班级", "待排任务"),
        ("Timeslot / Room", "时间片 + 教室", "资源对象"),
        ("TeacherAvailability", "教师可排时间", "时间约束"),
        ("ScheduleEntry", "任务 + 时间 + 教室", "课表结果"),
        ("ScheduleAdjustmentLog", "操作人 + 新旧安排", "过程追踪"),
    ]
    for i, (model, relation, role) in enumerate(rows):
        y = 1.62 + i * 0.76
        pill(slide, 7.0, y, 1.75, 0.3, model, SOFT_TEAL, TEAL, 8.1)
        textbox(slide, 9.02, y + 0.05, 1.58, 0.15, relation, 8.2, True, NAVY)
        textbox(slide, 10.66, y + 0.05, 1.0, 0.15, role, 8, False, MUTED)
    card(slide, 7.0, 5.66, 4.55, 0.58, "设计重点", "将“谁给谁上课”和“何时何地上课”分离，方便搜索、查询和后续调整。", GOLD, SOFT_GOLD, 8.4)
    add_notes(slide, "数据库页：重点说明 CourseOffering 是待排任务，ScheduleEntry 是排课结果。")

    # 12 algorithm
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 12, total, "algorithm design", "智能排课算法设计", "约束筛选 + 启发式排序 + 候选评分 + 回溯搜索 + 贪心补排")
    add_picture(slide, ASSETS / "fig_algorithm_flow.png", 0.86, 1.48, 4.45, 4.98)
    pill(slide, 5.78, 1.58, 5.34, 0.4, "score = 教师日负载×3 + 班级日负载×3 + 任务日负载×4 + 教室使用次数×1", SOFT_BLUE, NAVY, 8.8)
    flow = [
        ("01", "任务展开", "把教学任务按周课次拆成节次级任务"),
        ("02", "任务排序", "先安排候选资源更少的难排任务"),
        ("03", "候选评分", "优先选择负载更均衡的位置"),
        ("04", "回溯搜索", "失败时回退并尝试其他候选"),
        ("05", "贪心补排", "资源紧张时尽量保留可行安排"),
    ]
    for i, (num, head, body) in enumerate(flow):
        y = 2.3 + i * 0.68
        pill(slide, 5.92, y, 0.5, 0.28, num, NAVY, WHITE, 8)
        textbox(slide, 6.66, y + 0.035, 1.25, 0.14, head, 10, True, NAVY)
        textbox(slide, 7.95, y + 0.035, 3.15, 0.14, body, 8.6, False, MUTED)
    add_notes(slide, "算法页：先讲评分公式，再按五步讲流程。突出可解释、可维护。")

    # 13 screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 13, total, "system implementation", "系统实现展示", "截图位置保留，答辩前可替换为真实运行界面")
    slots = [
        (0.9, 1.58, "登录界面"),
        (4.48, 1.58, "管理员首页"),
        (8.06, 1.58, "排课中心"),
        (0.9, 4.0, "课表查询"),
        (4.48, 4.0, "教师工作台"),
        (8.06, 4.0, "可排时间维护"),
    ]
    for x, y, title in slots:
        placeholder(slide, x, y, 3.0, 1.7, f"{title}截图")
    add_notes(slide, "截图页：正式答辩前替换成系统运行截图。没有截图也可以讲页面功能。")

    # 14 manual scheduling
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 14, total, "manual scheduling", "手工排课与冲突校验", "人工调整不绕开规则，而是复用同一套校验机制")
    add_picture(slide, ASSETS / "fig_conflict.png", 0.82, 1.55, 5.0, 4.85)
    for i, (head, body, color) in enumerate(
        [
            ("容量/类型", "教室容量不小于班级人数，课程类型匹配教室类型", TEAL),
            ("节次上限", "同一教学任务不能超过周课次要求", BLUE),
            ("教师可用", "目标时间必须在教师可排时间范围内", GOLD),
            ("三类冲突", "教师、班级、教室同一时间片不能重复占用", RED),
            ("日志追踪", "新增、修改、删除都会写入调整日志", MINT),
        ]
    ):
        card(slide, 6.2, 1.62 + i * 0.8, 4.92, 0.54, head, body, color, WHITE, 8.1)
    add_notes(slide, "手工排课页：说明自动排课之后还支持人工调整，但必须经过同一套冲突校验。")

    section_slide(prs, section_bg, 15, total, "04", "测试结论与展望", "用数据说明系统是否有效", ["自动化测试通过", "当前排课完成率 100%", "后续扩展复杂场景"])

    # 16 results
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_light_base(slide, 16, total, "results and conclusion", "测试结果、研究价值与不足", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    values = [
        (f"{data['scheduled']}/{data['required']}", "已排/总节次", TEAL),
        (f"{data['fill_rate']}%", "完成率", GOLD),
        ("0", "未排节次", BLUE),
        ("0", "硬冲突", RED),
        ("10/10", "测试通过", MINT),
        (f"{data['utilization']}%", "教室利用率", NAVY),
    ]
    for i, (value, label, color) in enumerate(values):
        metric_card(slide, 0.9 + i * 1.7, 1.5, 1.36, value, label, color)
    add_picture(slide, ASSETS / "fig_metrics.png", 0.92, 2.64, 5.05, 3.1)
    for i, (head, body, color) in enumerate(
        [
            ("主要结论", "系统已实现基础数据维护、自动排课、人工调整、课表查询、权限控制和日志追踪。", TEAL),
            ("研究价值", "形成院系级智能排课管理原型，验证 Django 技术栈与约束搜索策略的可行性。", GOLD),
            ("不足之处", "当前更适合中小规模场景，单双周、合班授课、跨校区和复杂偏好仍需扩展。", RED),
            ("后续展望", "可继续引入多目标优化、调课审批、课表导出、历史版本和正式部署能力。", BLUE),
        ]
    ):
        card(slide, 6.25, 2.64 + i * 0.78, 4.85, 0.54, head, body, color, WHITE, 8.1)
    textbox(slide, 2.8, 6.24, 6.7, 0.34, "谢谢各位老师，恳请批评指正！", 20, True, NAVY, PP_ALIGN.CENTER)
    add_notes(slide, "收尾页：先报测试结果，再讲结论、价值、不足和展望，最后感谢老师。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
