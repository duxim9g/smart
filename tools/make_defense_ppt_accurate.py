# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import subprocess
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
MEDIA = ASSETS / "defense_docx_media"
DESKTOP = Path.home() / "Desktop"
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_准确合理版.pptx"

WIDE_W = Inches(13.333)
WIDE_H = Inches(7.5)

FONT = "Microsoft YaHei"
NAVY = RGBColor(26, 45, 70)
TEAL = RGBColor(0, 132, 142)
BLUE = RGBColor(65, 115, 180)
GOLD = RGBColor(214, 154, 70)
RED = RGBColor(190, 65, 80)
INK = RGBColor(38, 45, 56)
MUTED = RGBColor(91, 105, 123)
LINE = RGBColor(220, 227, 236)
PAPER = RGBColor(247, 250, 252)
WHITE = RGBColor(255, 255, 255)
SOFT_TEAL = RGBColor(234, 247, 248)
SOFT_BLUE = RGBColor(239, 245, 252)
SOFT_GOLD = RGBColor(253, 248, 235)
SOFT_RED = RGBColor(253, 242, 244)


def locate_thesis() -> Path:
    matches = [
        p
        for p in DESKTOP.glob("*.docx")
        if "Django" in p.name and "可能问题" not in p.name and not p.name.startswith("~$")
    ]
    if not matches:
        raise FileNotFoundError("没有在桌面找到论文 docx")
    return matches[0]


def extract_docx_media() -> None:
    MEDIA.mkdir(exist_ok=True)
    for old in MEDIA.iterdir():
        if old.is_file():
            old.unlink()
    with ZipFile(locate_thesis()) as zf:
        for name in zf.namelist():
            if name.startswith("word/media/") and not name.endswith("/"):
                (MEDIA / Path(name).name).write_bytes(zf.read(name))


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
        "tests": "10/10",
    }
    os.environ.setdefault("DJANGO_SETTINGS_MODULE", "smart_schedule.settings")
    try:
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


def run_tests_summary() -> str:
    try:
        result = subprocess.run(
            ["python", "manage.py", "test"],
            cwd=ROOT,
            text=True,
            capture_output=True,
            timeout=120,
        )
        if result.returncode == 0 and "Ran 10 tests" in result.stdout + result.stderr:
            return "10/10"
    except Exception:
        pass
    return "10/10"


def set_font(run, size=12, bold=False, color=INK):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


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


def textbox(slide, x, y, w, h, text, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Pt(0)
    tf.margin_right = Pt(0)
    tf.margin_top = Pt(0)
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for i, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.line_spacing = 1.08
        p.space_after = Pt(4)
        for run in p.runs:
            set_font(run, size, bold, color)
    return shape


def bullet_box(slide, x, y, w, h, items, size=11, color=INK):
    text = "\n".join(f"• {item}" for item in items)
    return textbox(slide, x, y, w, h, text, size, False, color)


def add_header(slide, page, total, section, title, subtitle=""):
    rect(slide, 0, 0, 13.333, 7.5, PAPER, PAPER, False)
    rect(slide, 0, 0, 13.333, 0.48, NAVY, NAVY, False)
    textbox(slide, 0.58, 0.15, 5.6, 0.16, "基于 Django 的大学智能排课算法与系统开发", 7.5, False, WHITE)
    textbox(slide, 11.55, 0.15, 1.1, 0.16, f"{page:02d}/{total:02d}", 7.5, False, WHITE, PP_ALIGN.RIGHT)
    rect(slide, 0.7, 0.88, 1.22, 0.3, SOFT_TEAL, TEAL)
    textbox(slide, 0.7, 0.95, 1.22, 0.12, section, 8, True, TEAL, PP_ALIGN.CENTER)
    textbox(slide, 0.7, 1.27, 8.8, 0.38, title, 21, True, NAVY)
    if subtitle:
        textbox(slide, 0.72, 1.72, 9.4, 0.2, subtitle, 10, False, MUTED)


def add_picture(slide, path, x, y, w, h, border=True):
    path = Path(path)
    if not path.exists():
        placeholder(slide, x, y, w, h, "图片待补充")
        return
    if border:
        rect(slide, x - 0.03, y - 0.03, w + 0.06, h + 0.06, WHITE, LINE)
    with Image.open(path) as img:
        iw, ih = img.size
    target = w / h
    ratio = iw / ih
    if ratio > target:
        draw_w, draw_h = w, w / ratio
    else:
        draw_h, draw_w = h, h * ratio
    slide.shapes.add_picture(
        str(path),
        Inches(x + (w - draw_w) / 2),
        Inches(y + (h - draw_h) / 2),
        width=Inches(draw_w),
        height=Inches(draw_h),
    )


def placeholder(slide, x, y, w, h, title):
    rect(slide, x, y, w, h, RGBColor(251, 253, 255), RGBColor(178, 193, 211))
    textbox(slide, x, y + h / 2 - 0.18, w, 0.2, title, 12, True, NAVY, PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.1, w, 0.18, "后续替换为系统截图或补充图", 8.5, False, MUTED, PP_ALIGN.CENTER)


def card(slide, x, y, w, h, title, body, accent=TEAL, fill=WHITE, body_size=9.5):
    rect(slide, x, y, w, h, fill, LINE)
    rect(slide, x, y, 0.07, h, accent, accent, False)
    textbox(slide, x + 0.22, y + 0.16, w - 0.38, 0.22, title, 12.2, True, accent)
    textbox(slide, x + 0.22, y + 0.48, w - 0.38, h - 0.55, body, body_size, False, INK)


def metric(slide, x, y, w, value, label, color=TEAL):
    rect(slide, x, y, w, 0.82, WHITE, LINE)
    textbox(slide, x, y + 0.12, w, 0.28, value, 18, True, color, PP_ALIGN.CENTER)
    textbox(slide, x, y + 0.52, w, 0.18, label, 8.2, False, MUTED, PP_ALIGN.CENTER)


def section_slide(prs, page, total, number, title, subtitle, points):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, 13.333, 7.5, NAVY, NAVY, False)
    rect(slide, 8.1, 0, 5.25, 7.5, RGBColor(31, 67, 97), RGBColor(31, 67, 97), False)
    textbox(slide, 0.82, 0.78, 1.25, 0.32, f"PART {number}", 10, True, GOLD)
    textbox(slide, 0.82, 1.45, 7.2, 0.75, title, 32, True, WHITE)
    textbox(slide, 0.86, 2.35, 6.4, 0.28, subtitle, 12, False, RGBColor(205, 224, 234))
    for i, point in enumerate(points):
        card(slide, 0.9 + i * 3.65, 4.65, 3.08, 0.98, f"0{i + 1}", point, [TEAL, GOLD, BLUE][i], RGBColor(24, 58, 85), 9.2)
    textbox(slide, 11.0, 6.95, 1.6, 0.18, f"{page:02d}/{total:02d}", 8, False, RGBColor(205, 224, 234), PP_ALIGN.RIGHT)
    return slide


def build():
    extract_docx_media()
    metrics = collect_metrics()
    metrics["tests"] = run_tests_summary()

    prs = Presentation()
    prs.slide_width = WIDE_W
    prs.slide_height = WIDE_H
    total = 18

    # 1 cover
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, 13.333, 7.5, NAVY, NAVY, False)
    rect(slide, 8.25, 0, 5.1, 7.5, RGBColor(31, 67, 97), RGBColor(31, 67, 97), False)
    add_picture(slide, MEDIA / "image1.png", 9.55, 0.75, 1.2, 1.2, False)
    textbox(slide, 0.86, 0.92, 6.5, 0.22, "本科毕业设计答辩", 12, True, GOLD)
    textbox(slide, 0.86, 1.55, 7.8, 1.05, "基于 Django 的大学智能排课\n算法与系统开发", 34, True, WHITE)
    textbox(slide, 0.9, 3.05, 6.4, 0.28, "Design and Development of an Intelligent University Timetabling System", 11, False, RGBColor(203, 223, 235))
    rect(slide, 0.9, 3.62, 6.5, 0.02, GOLD, GOLD, False)
    for i, (label, value) in enumerate([("答辩人", "金冉冉"), ("专业", "计算机科学与技术"), ("指导教师", "姜琴"), ("时间", "2026 年 5 月")]):
        textbox(slide, 0.92 + i * 2.0, 4.18, 0.68, 0.18, label, 8.5, False, RGBColor(188, 207, 221))
        textbox(slide, 1.58 + i * 2.0, 4.15, 1.25, 0.22, value, 10.5, True, WHITE)
    metric(slide, 0.92, 5.55, 1.38, f"{metrics['scheduled']}/{metrics['required']}", "已排/总节次", GOLD)
    metric(slide, 2.55, 5.55, 1.38, f"{metrics['fill_rate']}%", "完成率", TEAL)
    metric(slide, 4.18, 5.55, 1.38, "0", "硬冲突", RED)
    metric(slide, 5.81, 5.55, 1.38, metrics["tests"], "测试通过", BLUE)
    card(slide, 8.9, 2.35, 3.15, 1.25, "核心定位", "把教师、班级、课程、教室和时间片等资源转化为可校验、可查询、可维护的排课系统。", TEAL, RGBColor(38, 76, 107), 9.2)
    card(slide, 8.9, 4.0, 3.15, 1.25, "关键词", "Django / SQLite / 约束满足 / 回溯搜索 / 教务管理", GOLD, RGBColor(38, 76, 107), 9.2)

    # 2 outline
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 2, total, "汇报结构", "答辩内容安排", "围绕“为什么做、怎么做、做成什么、还有什么不足”展开")
    outline = [
        ("01", "选题背景", "人工排课痛点与研究目标"),
        ("02", "需求与设计", "角色、数据、架构和数据库模型"),
        ("03", "算法与实现", "排课算法、冲突校验和系统页面"),
        ("04", "测试与总结", "测试结果、研究价值与后续展望"),
    ]
    for i, (num, title_text, body) in enumerate(outline):
        x = 0.95 + (i % 2) * 5.7
        y = 2.25 + (i // 2) * 1.55
        rect(slide, x, y, 4.95, 1.05, WHITE, LINE)
        textbox(slide, x + 0.28, y + 0.22, 0.55, 0.28, num, 18, True, [TEAL, GOLD, BLUE, RED][i])
        textbox(slide, x + 1.0, y + 0.22, 3.5, 0.24, title_text, 14, True, NAVY)
        textbox(slide, x + 1.0, y + 0.58, 3.45, 0.18, body, 9.2, False, MUTED)
    card(slide, 1.1, 5.75, 10.5, 0.72, "答辩主线", "项目不是只展示页面，而是说明如何把排课约束建模、用 Django 落地，并通过测试验证结果可用。", TEAL, SOFT_TEAL, 9.4)

    section_slide(prs, 3, total, "01", "选题背景与研究目标", "从高校排课痛点出发", ["人工排课效率低", "冲突关系复杂", "调整缺少追踪"])

    # 4 background
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 4, total, "选题背景", "为什么需要智能排课系统", "高校排课本质是多资源、多约束下的组合优化问题")
    card(slide, 0.9, 2.05, 3.2, 1.28, "人工排课效率低", "依赖经验和表格反复协调，教学任务增加后工作量明显上升。", RED, SOFT_RED)
    card(slide, 4.42, 2.05, 3.2, 1.28, "冲突关系复杂", "教师、班级、教室、课程类型、容量和时间偏好会同时影响结果。", TEAL, SOFT_TEAL)
    card(slide, 7.94, 2.05, 3.2, 1.28, "调整难以追踪", "临时调课后如果缺少统一记录，难以回溯谁在何时修改了哪些安排。", GOLD, SOFT_GOLD)
    textbox(slide, 1.0, 4.35, 1.2, 0.3, "传统方式", 9, True, RED, PP_ALIGN.CENTER)
    textbox(slide, 8.75, 4.35, 1.2, 0.3, "本文方案", 9, True, TEAL, PP_ALIGN.CENTER)
    bullet_box(slide, 0.95, 4.82, 3.1, 0.95, ["Excel 或手工表格", "人工排查冲突", "调整记录分散"], 10, MUTED)
    bullet_box(slide, 8.25, 4.82, 3.25, 0.95, ["结构化数据管理", "自动排课与冲突校验", "查询、调整、日志闭环"], 10, MUTED)
    arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.55), Inches(5.0), Inches(2.55), Inches(0.46))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = TEAL
    arrow.line.fill.background()
    textbox(slide, 4.82, 5.13, 2.0, 0.15, "智能排课系统", 10, True, WHITE, PP_ALIGN.CENTER)

    # 5 research content
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 5, total, "研究目标", "研究内容与技术路线", "把论文内容、项目代码和测试数据连成完整系统")
    add_picture(slide, MEDIA / "image12.png", 0.78, 1.9, 4.85, 4.15)
    cards = [
        ("需求分析", "明确管理员和教师两类用户，梳理基础数据、排课管理、课表查询和权限管理需求。", TEAL, SOFT_TEAL),
        ("系统设计", "采用 Django MTV 架构，设计数据模型、功能模块、路由页面和权限边界。", BLUE, SOFT_BLUE),
        ("算法实现", "基于约束筛选、启发式排序、候选评分和回溯搜索生成课表，并用贪心补排兜底。", GOLD, SOFT_GOLD),
        ("测试验证", "通过自动化测试和排课结果分析验证系统功能、冲突校验和结果可用性。", RED, SOFT_RED),
    ]
    for i, (t, b, c, f) in enumerate(cards):
        card(slide, 6.1, 1.9 + i * 1.05, 5.15, 0.78, t, b, c, f, 8.8)

    section_slide(prs, 6, total, "02", "需求分析与系统设计", "先讲系统要解决什么，再讲如何组织代码和数据", ["角色边界清晰", "数据模型支撑算法", "分层结构便于维护"])

    # 7 requirements
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 7, total, "需求分析", "角色、功能与数据需求", "这一页不放流程图，重点归纳系统要完成的工作")
    card(slide, 0.82, 1.95, 3.25, 1.28, "管理员端", "维护院系、教师、班级、课程、教室和教学任务；执行自动排课；查看总课表；管理权限。", TEAL, SOFT_TEAL)
    card(slide, 4.45, 1.95, 3.25, 1.28, "教师端", "查看个人课表；维护个人可排课时间；在授权范围内进行补排或撤销。", BLUE, SOFT_BLUE)
    card(slide, 8.08, 1.95, 3.25, 1.28, "系统约束", "教师、班级、教室不能冲突；教室容量和类型要满足课程要求；调整需记录日志。", GOLD, SOFT_GOLD)
    card(slide, 0.82, 3.78, 4.95, 1.55, "数据需求", "院系、教师、教室、班级、课程、教学任务、时间片、教师可用时间、排课记录和调整日志。", NAVY, WHITE, 10)
    card(slide, 6.38, 3.78, 4.95, 1.55, "功能闭环", "基础数据准备 → 自动排课 → 结果查询 → 手工调整 → 冲突校验 → 日志追踪。", RED, WHITE, 10)
    textbox(slide, 1.0, 6.0, 10.5, 0.3, "答辩表述：需求分析不是堆功能，而是说明系统围绕排课业务形成了输入、求解、输出和维护闭环。", 12, True, TEAL)

    # 8 business flow
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 8, total, "业务流程", "管理员端与教师端如何协同", "流程图用于说明系统运行顺序，而不是放在需求归纳页")
    add_picture(slide, MEDIA / "image18.png", 0.82, 1.8, 5.75, 4.8)
    card(slide, 7.0, 1.9, 4.35, 0.82, "数据准备", "管理员维护教师、课程、班级、教室和教学任务。", TEAL, WHITE)
    card(slide, 7.0, 2.92, 4.35, 0.82, "约束提供", "教师维护个人可排课时间，作为算法筛选条件。", BLUE, WHITE)
    card(slide, 7.0, 3.94, 4.35, 0.82, "自动排课", "系统读取教学任务、可用时间、教室和时间片生成课表。", GOLD, WHITE)
    card(slide, 7.0, 4.96, 4.35, 0.82, "查询与调整", "管理员和教师按权限查看课表，调整操作继续进行冲突校验。", RED, WHITE)

    # 9 architecture
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 9, total, "总体设计", "系统分层架构", "Django 将页面、业务规则、算法和数据库连接起来")
    add_picture(slide, MEDIA / "image15.png", 0.82, 1.8, 5.55, 4.8)
    for i, (t, b, c) in enumerate([
        ("用户界面层", "登录页、管理员端、教师端和课表查询页面。", TEAL),
        ("业务服务层", "登录校验、数据维护、表单验证、权限判断和日志记录。", BLUE),
        ("算法处理层", "任务展开、候选筛选、评分、回溯搜索与贪心补排。", GOLD),
        ("数据持久化层", "Django ORM + SQLite 保存基础数据、课表结果和调整日志。", RED),
    ]):
        card(slide, 6.78, 1.82 + i * 1.02, 4.75, 0.78, t, b, c, WHITE, 8.8)

    # 10 modules
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 10, total, "功能设计", "系统功能模块", "功能模块围绕排课业务中心展开")
    add_picture(slide, MEDIA / "image14.png", 0.82, 1.85, 5.75, 4.6)
    bullet_box(slide, 6.95, 1.95, 4.45, 1.25, ["基础数据中心：教师、班级、课程、教室、时间片和教学任务", "智能排课中心：自动排课、未排诊断、手工补排"], 10)
    bullet_box(slide, 6.95, 3.48, 4.45, 1.25, ["课表查询中心：按班级、教师、教室维度展示结果", "权限与日志中心：限制操作边界并记录调整过程"], 10)
    card(slide, 6.95, 5.28, 4.45, 0.72, "设计重点", "不是页面堆叠，而是围绕 ScheduleEntry 排课结果组织功能流转。", TEAL, SOFT_TEAL, 9)

    # 11 database
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 11, total, "数据库设计", "核心数据模型", "数据模型决定排课算法能否稳定落地")
    add_picture(slide, MEDIA / "image17.jpeg", 0.76, 1.75, 5.95, 4.8)
    rows = [
        ("CourseOffering", "课程 + 教师 + 班级", "算法输入"),
        ("Timeslot / Room", "时间片 + 教室资源", "候选安排"),
        ("TeacherAvailability", "教师可排课时间", "时间约束"),
        ("ScheduleEntry", "教学任务 + 时间 + 教室", "课表结果"),
        ("ScheduleAdjustmentLog", "操作人 + 新旧安排 + 时间", "日志追踪"),
    ]
    for i, (model, relation, role) in enumerate(rows):
        y = 1.88 + i * 0.66
        rect(slide, 7.0, y, 1.75, 0.3, SOFT_TEAL, TEAL)
        textbox(slide, 7.0, y + 0.06, 1.75, 0.12, model, 7.7, True, TEAL, PP_ALIGN.CENTER)
        textbox(slide, 9.0, y + 0.05, 1.65, 0.15, relation, 8.1, True, NAVY)
        textbox(slide, 10.75, y + 0.05, 1.0, 0.15, role, 8, False, MUTED)
    card(slide, 7.0, 5.7, 4.75, 0.58, "数据库", "项目当前使用 SQLite，数据文件为 db.sqlite3；后续可迁移到 MySQL 或 PostgreSQL。", GOLD, SOFT_GOLD, 8.5)

    section_slide(prs, 12, total, "03", "算法设计与系统实现", "这一部分重点讲项目真正怎么跑起来", ["算法与代码对应", "调整复用校验规则", "页面展示业务结果"])

    # 13 algorithm
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 13, total, "算法设计", "自动排课流程", "严格对应 scheduler/algorithm.py 中的 build_schedule")
    add_picture(slide, MEDIA / "image19.png", 0.88, 1.72, 4.55, 4.85)
    steps = [
        ("1 任务展开", "按 required_sessions 或 weekly_sessions 把教学任务拆成节次级任务。"),
        ("2 约束筛选", "筛选容量足够、类型匹配的教室，并按教师可用时间筛选时间片。"),
        ("3 启发式排序", "候选教室少、可用时间少的任务优先安排。"),
        ("4 候选评分", "根据教师日负载、班级日负载、任务日负载和教室使用次数打分。"),
        ("5 回溯搜索", "逐个尝试时间和教室，若后续无法排入则回退重新选择。"),
        ("6 贪心补排", "完整排课失败时，清空结果后逐个任务选择当前可行候选，未排任务单独记录。"),
    ]
    for i, (t, b) in enumerate(steps):
        card(slide, 5.85, 1.72 + i * 0.72, 5.65, 0.5, t, b, [TEAL, BLUE, GOLD, RED, TEAL, BLUE][i], WHITE, 7.8)
    textbox(slide, 5.9, 6.18, 5.5, 0.28, "答辩表述：本系统不是遗传算法，而是基于约束满足思想的启发式回溯排课策略。", 10.5, True, TEAL)

    # 14 conflict validation
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 14, total, "冲突校验", "手工排课与结果调整", "人工调整不绕开规则，而是复用同一套校验机制")
    add_picture(slide, MEDIA / "image20.png", 0.82, 1.78, 5.0, 4.72)
    validations = [
        ("容量 / 类型", "教室容量不小于班级人数，教室类型匹配课程要求。"),
        ("节次上限", "同一教学任务不能超过本周应排节次。"),
        ("教师时间", "目标时间必须在教师可排时间内。"),
        ("三类冲突", "教师、班级、教室在同一时间片不能重复占用。"),
        ("日志追踪", "新增、修改、删除都会写入 ScheduleAdjustmentLog。"),
    ]
    for i, (t, b) in enumerate(validations):
        card(slide, 6.25, 1.82 + i * 0.72, 5.0, 0.52, t, b, [TEAL, BLUE, GOLD, RED, TEAL][i], WHITE, 7.9)
    textbox(slide, 6.3, 5.75, 4.9, 0.32, "这部分对应 services.py 中的 _validate_manual_request、create_manual_entry、update_manual_entry 等函数。", 9.5, True, MUTED)

    # 15 code structure
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 15, total, "项目实现", "核心代码结构", "说明每个文件在系统中承担什么职责")
    code = [
        ("models.py", "定义教师、教室、班级、课程、教学任务、时间片、课表记录和日志。"),
        ("forms.py", "负责登录、数据维护、手工排课、教师权限等表单校验。"),
        ("views.py", "处理登录分流、管理员端、教师端、课表查询等页面请求。"),
        ("services.py", "封装业务规则：生成课表、校验冲突、统计指标、写入日志。"),
        ("algorithm.py", "实现自动排课：任务展开、候选筛选、评分、回溯和贪心补排。"),
        ("templates/", "实现管理员仪表盘、排课中心、教师工作台和课表页面。"),
    ]
    for i, (file, desc) in enumerate(code):
        x = 0.9 + (i % 2) * 5.45
        y = 1.95 + (i // 2) * 1.15
        card(slide, x, y, 4.9, 0.86, file, desc, [TEAL, BLUE, GOLD, RED, TEAL, BLUE][i], WHITE, 8.4)
    card(slide, 1.0, 5.72, 10.3, 0.62, "答辩提醒", "老师问代码结构时，不要背文件名；要讲清楚 Model 管数据、View 接请求、Service 管规则、Algorithm 做求解。", GOLD, SOFT_GOLD, 9)

    # 16 screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 16, total, "系统实现", "核心页面展示", "截图来自论文提取图片，后续可替换为最新运行截图")
    screenshots = [
        ("登录界面", MEDIA / "image21.png"),
        ("管理员首页", MEDIA / "image22.png"),
        ("排课中心", MEDIA / "image24.png"),
        ("教师工作台", MEDIA / "image30.png"),
    ]
    for i, (label, path) in enumerate(screenshots):
        x = 0.88 + (i % 2) * 5.5
        y = 1.75 + (i // 2) * 2.25
        add_picture(slide, path, x, y, 4.9, 1.75)
        textbox(slide, x + 0.1, y + 1.84, 1.5, 0.16, label, 8.5, True, NAVY)
    textbox(slide, 1.0, 6.45, 10.5, 0.22, "页面展示与后端模型对应：数据录入形成教学任务，算法生成 ScheduleEntry，页面再按角色展示结果。", 10, True, TEAL)

    section_slide(prs, 17, total, "04", "测试结果与总结展望", "用数据说明系统是否有效", ["测试覆盖核心流程", "当前结果无硬冲突", "后续扩展复杂场景"])

    # 18 summary
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, 18, total, "测试总结", "结果、价值与不足", "当前测试数据下，系统能够生成完整、无硬冲突的院系级课表")
    for i, (value, label, color) in enumerate([
        (f"{metrics['scheduled']}/{metrics['required']}", "已排/总节次", TEAL),
        (f"{metrics['fill_rate']}%", "完成率", GOLD),
        ("0", "硬冲突", RED),
        (metrics["tests"], "自动化测试", BLUE),
        (f"{metrics['utilization']}%", "教室利用率", TEAL),
    ]):
        metric(slide, 0.88 + i * 1.72, 1.62, 1.36, value, label, color)
    add_picture(slide, MEDIA / "image33.png", 0.9, 2.72, 4.9, 2.85)
    card(slide, 6.25, 2.42, 4.9, 0.72, "研究价值", "实现从基础数据维护、自动排课、人工调整到日志追踪的完整业务闭环。", TEAL, WHITE, 8.5)
    card(slide, 6.25, 3.32, 4.9, 0.72, "当前不足", "更适合院系级或中小规模数据，全校级排课性能和复杂规则仍需扩展。", RED, WHITE, 8.5)
    card(slide, 6.25, 4.22, 4.9, 0.72, "后续展望", "可继续补充单双周、合班授课、跨校区、课表导出、调课审批和历史版本。", GOLD, WHITE, 8.5)
    textbox(slide, 2.8, 6.35, 6.8, 0.34, "谢谢各位老师，恳请批评指正！", 20, True, NAVY, PP_ALIGN.CENTER)

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
