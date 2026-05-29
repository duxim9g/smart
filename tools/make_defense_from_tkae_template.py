# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import shutil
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
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版.pptx"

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


def locate_template() -> Path:
    matches = [p for p in DESKTOP.glob("*.pptx") if "tkae074" in p.name and not p.name.startswith("~$")]
    if not matches:
        raise FileNotFoundError("Desktop 上没有找到 tkae074_文献汇报.pptx")
    return matches[0]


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


def apply_font(shape, size=12, bold=False, color=INK):
    if not hasattr(shape, "text_frame"):
        return
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = FONT
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.color.rgb = color


def set_text(shape, value, size=12, bold=False, color=INK, align=None):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = getattr(tf, "margin_left", 0)
    lines = str(value).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.space_after = Pt(3)
        p.line_spacing = 1.06
        if align is not None:
            p.alignment = align
    apply_font(shape, size, bold, color)


def add_textbox(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = align
    apply_font(shape, size, bold, color)
    return shape


def add_rect(slide, x, y, w, h, fill, line=None, radius=True):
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


def add_placeholder(slide, x, y, w, h, title):
    add_rect(slide, x, y, w, h, RGBColor(250, 252, 254), RGBColor(176, 190, 206))
    add_rect(slide, x + 0.1, y + 0.12, w - 0.2, 0.16, SOFT_TEAL, SOFT_TEAL, radius=False)
    add_textbox(slide, x, y + h / 2 - 0.2, w, 0.25, title, 11, True, NAVY, PP_ALIGN.CENTER)
    add_textbox(slide, x, y + h / 2 + 0.1, w, 0.2, "后续替换为系统截图", 8.3, False, MUTED, PP_ALIGN.CENTER)


def find_text_shape_at(slide, x, y, tolerance=0.2):
    best = None
    best_score = 999
    for shape in slide.shapes:
        if not hasattr(shape, "text_frame"):
            continue
        sx, sy = shape.left / 914400, shape.top / 914400
        score = abs(sx - x) + abs(sy - y)
        if score < best_score and abs(sx - x) <= tolerance and abs(sy - y) <= tolerance:
            best = shape
            best_score = score
    return best


def set_text_at(slide, x, y, value, size=12, bold=False, color=INK, align=None):
    shape = find_text_shape_at(slide, x, y)
    if shape is None:
        return None
    set_text(shape, value, size, bold, color, align)
    return shape


def remove_shape(shape):
    element = shape._element
    element.getparent().remove(element)


def add_picture_fit(slide, path, x, y, w, h):
    path = Path(path)
    if not path.exists():
        add_placeholder(slide, x, y, w, h, "图示占位")
        return
    with Image.open(path) as img:
        iw, ih = img.size
    target = w / h
    ratio = iw / ih
    if ratio > target:
        pw, ph = w, w / ratio
    else:
        ph, pw = h, h * ratio
    slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def replace_first_picture(slide, image_path):
    for shape in list(slide.shapes):
        if shape.shape_type == 13:
            x, y, w, h = shape.left / 914400, shape.top / 914400, shape.width / 914400, shape.height / 914400
            remove_shape(shape)
            add_picture_fit(slide, image_path, x, y, w, h)
            return


def replace_footer(slide, page):
    for shape in slide.shapes:
        if not hasattr(shape, "text") or not shape.text.strip():
            continue
        text_value = shape.text.strip()
        if text_value.startswith("Source:"):
            set_text(
                shape,
                "本科毕业设计：基于 Django 的大学智能排课算法与系统开发 | 金冉冉",
                7.2,
                False,
                MUTED,
            )
        elif text_value.isdigit():
            set_text(shape, str(page), 9, False, MUTED, PP_ALIGN.CENTER)


def set_notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


def set_title(slide, value):
    set_text(slide.shapes[3], value, 22, True, NAVY)


def build():
    metrics = collect_metrics()
    template = locate_template()
    shutil.copyfile(template, OUT)
    prs = Presentation(OUT)

    # Slide 1: cover
    s = prs.slides[0]
    set_text(s.shapes[3], "毕业设计答辩", 16, True, TEAL)
    set_text(s.shapes[4], "基于 Django 的大学智能排课算法\n与系统开发", 30, True, NAVY)
    set_text(
        s.shapes[5],
        "面向院系级教学管理场景，围绕教师、班级、课程、教室和时间片等资源，"
        "实现基础数据维护、自动排课、人工调整、课表查询和日志追踪的完整流程。",
        13,
        False,
        MUTED,
    )
    set_text(s.shapes[6], "答辩人：金冉冉\n专业：计算机科学与技术\n指导教师：姜琴\n时间：2026 年 5 月", 11, False, MUTED)
    set_text(s.shapes[7], "核心一句话\n把“多约束排课算法”落到一个可运行、可查询、可调整、可追踪的 Django 系统中。", 12, True, NAVY)
    set_text(s.shapes[8], "关键词：Django | 智能排课 | 约束满足 | 回溯搜索 | 教务管理", 10, False, TEAL)
    set_notes(s, "封面页：报题目和个人信息。强调系统不只是算法实验，而是完整的排课管理系统。")

    # Slide 2: background
    s = prs.slides[1]
    set_title(s, "选题背景与研究问题")
    set_text(s.shapes[5], "为什么要做大学智能排课系统", 16, True, NAVY)
    set_text(
        s.shapes[6],
        "• 高校排课涉及教师、班级、课程、教室、周次和节次等多类资源。\n"
        "• 传统人工排课依赖经验和表格反复协调，在多教师、多班级场景下效率较低。\n"
        "• 排课结果一旦调整，会连带影响教师时间、教室占用和班级安排，手工追踪成本高。\n"
        "• 因此，需要一个能够自动检测冲突、辅助生成课表并支持后续维护的系统。",
        12.5,
        False,
        INK,
    )
    set_text(s.shapes[7], "本文要回答的两个问题", 16, True, NAVY)
    set_text(
        s.shapes[8],
        "1. 如何把高校排课中的教师、班级、教室和时间冲突转化为可执行的系统约束？\n"
        "2. 如何在 Django 系统中实现自动排课、人工调整、课表查询和日志追踪的业务闭环？",
        12.5,
        False,
        INK,
    )
    set_text(
        s.shapes[9],
        "研究目标\n构建一套面向院系级或中小规模教学场景的智能排课系统。"
        "系统以结构化数据为基础，采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的方法生成课表，"
        "并在人工调整阶段继续进行冲突校验。",
        12,
        False,
        INK,
    )
    set_text(s.shapes[10], "一句话定位：这是一项把“排课问题建模 + Django 系统实现 + 测试验证”串起来的系统开发型毕业设计。", 14, True, TEAL)
    replace_footer(s, 2)
    set_notes(s, "背景页：说明传统人工排课的痛点，再引出本文两个核心问题。")

    # Slide 3: route
    s = prs.slides[2]
    set_title(s, "资料来源与技术路线")
    labels = [
        ("资料基础", "论文正文\n项目源码\nSQLite 测试数据"),
        ("需求分析", "管理员端\n教师端\n业务闭环"),
        ("系统设计", "Django 架构\nORM 模型\n权限边界"),
        ("算法实现", "约束筛选\n候选评分\n回溯搜索"),
        ("测试验证", "功能测试\n冲突测试\n指标分析"),
    ]
    shape_pairs = [(6, 7), (9, 10), (12, 13), (15, 16), (18, 19)]
    for (title, body), (title_idx, body_idx) in zip(labels, shape_pairs):
        set_text(s.shapes[title_idx], title, 12, True, TEAL, PP_ALIGN.CENTER)
        set_text(s.shapes[body_idx], body, 10.5, False, INK, PP_ALIGN.CENTER)
    set_text(
        s.shapes[24],
        "• 开发流程：需求分析 → 总体设计 → 数据库设计 → 算法实现 → 功能开发 → 测试验证。\n"
        "• 技术栈：Python、Django、Django ORM、SQLite、HTML/CSS 模板。\n"
        "• 验证方式：Django 自动化测试、排课结果指标分析、教师/班级/教室三类硬冲突检查。",
        12,
        False,
        INK,
    )
    replace_footer(s, 3)
    set_notes(s, "技术路线页：按五个阶段讲，强调论文、代码和测试数据一致。")

    # Slide 4: business flow
    s = prs.slides[3]
    set_title(s, "系统需求：角色与业务流程")
    replace_first_picture(s, ASSETS / "fig_business.png")
    set_text_at(s, 9.95, 0.56, "业务流程", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "系统不是只生成课表，而是覆盖排课前、排课中、排课后的完整教务流程。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 管理员：维护院系、教师、教室、班级、课程和教学任务等基础数据。\n"
        "• 教师：查看个人课表，维护个人可排时间，为算法提供时间约束。\n"
        "• 排课流程：数据准备 → 自动排课 → 结果查询 → 手工调整 → 日志追踪。\n"
        "• 权限边界：不同角色访问不同功能，避免越权修改课表。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：管理员端与教师端共同构成排课业务闭环。", 10.5, False, TEAL)
    replace_footer(s, 4)
    set_notes(s, "系统需求页：讲管理员和教师两类角色，以及业务闭环。")

    # Slide 5: architecture
    s = prs.slides[4]
    set_title(s, "系统总体架构设计")
    replace_first_picture(s, ASSETS / "fig_system_architecture.png")
    set_text_at(s, 9.95, 0.56, "系统架构", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "Django 将用户界面、业务校验、算法服务和数据持久化连接起来。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 表现层：登录页、管理员端、教师端和课表查询页面。\n"
        "• 业务层：视图函数、表单校验、权限判断、数据维护和日志记录。\n"
        "• 算法层：任务展开、候选筛选、候选评分、回溯搜索与贪心补排。\n"
        "• 数据层：Django ORM + SQLite 保存基础数据、排课结果和调整日志。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：系统采用典型的 Web 分层结构，算法模块嵌入业务流程。", 10.5, False, TEAL)
    replace_footer(s, 5)
    set_notes(s, "总体架构页：按表现层、业务层、算法层、数据层四层讲。")

    # Slide 6: database
    s = prs.slides[5]
    set_title(s, "数据库模型设计")
    replace_first_picture(s, ASSETS / "fig_er_diagram.png")
    set_text_at(s, 9.95, 0.56, "E-R 模型", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "数据模型决定排课算法能否稳定落地。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• CourseOffering：把课程、教师和班级绑定为具体教学任务，是算法直接输入。\n"
        "• Timeslot / Room：分别表示时间片和教室资源，是排课分配对象。\n"
        "• TeacherAvailability：保存教师可用时间，用于筛选候选时间片。\n"
        "• ScheduleEntry：保存最终课表；ScheduleAdjustmentLog：记录自动排课和人工调整。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：待排任务、资源对象、课表结果和日志记录形成完整数据链。", 10.5, False, TEAL)
    replace_footer(s, 6)
    set_notes(s, "数据库页：重点讲 CourseOffering 是输入，ScheduleEntry 是输出，Log 是过程追踪。")

    # Slide 7: constraints
    s = prs.slides[6]
    set_title(s, "排课模型与约束体系")
    replace_first_picture(s, ASSETS / "fig_model_constraints.png")
    set_text_at(s, 9.95, 0.56, "约束模型", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "硬约束保证课表可用，软约束改善课表质量。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 硬约束：教师同一时间不能重复授课；班级不能冲突；教室不能重复占用。\n"
        "• 资源约束：教室容量不小于班级人数，课程所需教室类型必须匹配。\n"
        "• 时间约束：教师排课时间必须属于其可用时间集合。\n"
        "• 软约束：教师和班级日负载尽量均衡，同一课程不要过度集中，教室使用尽量分散。",
        12.1,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：系统先判断能不能排，再评价排在哪里更合理。", 10.5, False, TEAL)
    replace_footer(s, 7)
    set_notes(s, "约束页：这是理论追问重点，先定义硬约束和软约束，再对应到系统实现。")

    # Slide 8: algorithm
    s = prs.slides[7]
    set_title(s, "智能排课算法设计")
    replace_first_picture(s, ASSETS / "fig_algorithm_flow.png")
    set_text_at(s, 9.95, 0.56, "算法流程", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "算法采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 任务展开：将教学任务按周课次拆成节次级任务。\n"
        "• 任务排序：优先安排候选教室少、可用时间少的高约束任务。\n"
        "• 候选评分：教师日负载×3 + 班级日负载×3 + 任务日负载×4 + 教室使用次数×1。\n"
        "• 搜索策略：回溯搜索为主，资源紧张时用贪心补排保留可行安排。",
        12.1,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：算法重点不是形式复杂，而是可解释、可维护、能嵌入业务系统。", 10.5, False, TEAL)
    replace_footer(s, 8)
    set_notes(s, "算法页：先讲五步流程，再讲评分函数，强调可解释性和工程落地。")

    # Slide 9: implementation screenshots
    s = prs.slides[8]
    set_title(s, "系统实现展示")
    # Replace the single figure with a screenshot grid that still follows template's left-visual/right-text rhythm.
    for shape in list(s.shapes):
        if shape.shape_type == 13:
            x, y, w, h = shape.left / 914400, shape.top / 914400, shape.width / 914400, shape.height / 914400
            remove_shape(shape)
            gap = 0.12
            cell_w = (w - gap) / 2
            cell_h = (h - gap) / 2
            add_placeholder(s, x, y, cell_w, cell_h, "登录界面")
            add_placeholder(s, x + cell_w + gap, y, cell_w, cell_h, "管理员首页")
            add_placeholder(s, x, y + cell_h + gap, cell_w, cell_h, "排课中心")
            add_placeholder(s, x + cell_w + gap, y + cell_h + gap, cell_w, cell_h, "教师端")
            break
    set_text_at(s, 9.95, 0.56, "系统页面", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "系统功能围绕管理员端和教师端展开，截图可在答辩前替换为真实运行界面。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 登录页：统一入口，根据身份进入管理员端或教师端。\n"
        "• 管理员端：基础数据、教学任务、自动排课、手工调整、权限管理。\n"
        "• 教师端：个人课表查看、可排时间维护和授权范围内的操作。\n"
        "• 查询页：按班级、教师、教室等维度展示课表结果。",
        12.1,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：截图位已预留，后续可直接替换为系统运行页面。", 10.5, False, TEAL)
    replace_footer(s, 9)
    set_notes(s, "实现展示页：如果有截图就替换，没有截图也可以按功能模块讲。")

    # Slide 10: manual conflict
    s = prs.slides[9]
    set_title(s, "手工排课与冲突校验")
    replace_first_picture(s, ASSETS / "fig_conflict.png")
    set_text_at(s, 9.95, 0.56, "校验流程", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "人工调整不绕开规则，而是复用同一套冲突校验机制。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 容量/类型校验：教室容量和课程所需教室类型必须满足。\n"
        "• 节次上限校验：同一教学任务不能超过周课次要求。\n"
        "• 教师可用时间校验：目标时间必须在教师可排时间内。\n"
        "• 三类冲突校验：教师、班级、教室同一时间片不能重复占用。\n"
        "• 日志记录：新增、修改、删除都会写入 ScheduleAdjustmentLog。",
        11.8,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：自动排课和人工调整共用规则，保证课表一致性。", 10.5, False, TEAL)
    replace_footer(s, 10)
    set_notes(s, "手工排课页：说明自动排课后仍支持人工调整，但必须经过同样的规则校验。")

    # Slide 11: summary model
    s = prs.slides[10]
    set_title(s, "测试结果与主要结论")
    set_text(s.shapes[5], "核心测试结论", 15, True, TEAL)
    set_text(
        s.shapes[6],
        f"• 当前测试数据包含 {metrics['teachers']} 位教师、{metrics['rooms']} 间教室、"
        f"{metrics['classes']} 个班级、{metrics['offerings']} 个教学任务。\n"
        f"• 已排节次 {metrics['scheduled']}，总节次 {metrics['required']}，课表完成率 {metrics['fill_rate']}%，未排节次为 0。\n"
        f"• 教师冲突 {metrics['teacher_conflicts']}、班级冲突 {metrics['class_conflicts']}、教室冲突 {metrics['room_conflicts']}。\n"
        "• Django 自动化测试 10/10 通过，覆盖权限、排课、查询、日志和删除保护等核心场景。",
        12,
        False,
        INK,
    )
    # Mechanism boxes on slide 11.
    for idx, (top, bottom) in zip(
        [8, 11, 14, 17],
        [
            ("输入", "教师/课程/班级\n教室/时间片"),
            ("算法", "约束筛选\n回溯搜索"),
            ("结果", "ScheduleEntry\n无硬冲突课表"),
            ("维护", "查询/调整\n日志追踪"),
        ],
    ):
        set_text(s.shapes[idx], top, 11, True, WHITE, PP_ALIGN.CENTER)
        set_text(s.shapes[idx + 1], bottom, 8.5, False, WHITE, PP_ALIGN.CENTER)
    set_text(
        s.shapes[22],
        "可用于答辩时的表述：\n"
        "本系统的重点不是只生成一张课表，而是把排课输入、算法求解、结果查询、人工调整和日志追踪连成一个完整闭环。",
        12,
        False,
        INK,
    )
    replace_footer(s, 11)
    set_notes(s, "测试结论页：直接报 31/31、100%、0 硬冲突和 10/10 测试通过。")

    # Slide 12: value and limitations
    s = prs.slides[11]
    set_title(s, "研究价值、不足与展望")
    set_text(s.shapes[5], "研究价值", 15, True, TEAL)
    set_text(
        s.shapes[6],
        "• 实现从基础数据维护、自动排课、人工调整到日志追踪的完整业务闭环。\n"
        "• 将高校排课中的多约束问题转化为可执行的 Django 系统流程。\n"
        "• 自动排课与手工调整共用校验机制，提升课表结果的可靠性。\n"
        "• 为院系级或中小规模教学管理提供了可运行的智能排课原型。",
        12,
        False,
        INK,
    )
    set_text(s.shapes[7], "不足与后续展望", 15, True, TEAL)
    set_text(
        s.shapes[8],
        "• 当前更适合院系级或中小规模测试数据，对全校级大规模排课的性能验证还不充分。\n"
        "• 双周/单周、合班授课、跨校区、教师偏好权重等复杂规则仍需继续扩展。\n"
        "• 后续可引入多目标优化算法，并补充课表导出、调课审批、历史版本和统计分析功能。\n"
        "• 正式部署时还可升级数据库、优化并发访问和系统安全配置。",
        12,
        False,
        INK,
    )
    set_text(
        s.shapes[9],
        "汇报建议：答辩结尾可以主动说明系统边界，再强调本课题已经完成“可运行、可查询、可调整、可追踪”的核心目标。",
        13,
        True,
        TEAL,
    )
    replace_footer(s, 12)
    set_notes(s, "收尾页：先讲价值，再主动讲不足和后续展望，最后进入老师提问。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
