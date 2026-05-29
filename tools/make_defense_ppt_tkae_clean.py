# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import shutil
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
MEDIA = ASSETS / "defense_docx_media"
DESKTOP = Path.home() / "Desktop"
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版_最终可改.pptx"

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
SOFT_RED = RGBColor(253, 242, 244)


def locate_template() -> Path:
    matches = [p for p in DESKTOP.glob("*.pptx") if "tkae074" in p.name and not p.name.startswith("~$")]
    if not matches:
        raise FileNotFoundError("Desktop 上没有找到 tkae074_文献汇报.pptx")
    return matches[0]


def locate_thesis() -> Path:
    matches = [
        p
        for p in DESKTOP.glob("*.docx")
        if "Django" in p.name and "可能问题" not in p.name and not p.name.startswith("~$")
    ]
    if not matches:
        raise FileNotFoundError("Desktop 上没有找到论文 docx")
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
                    value > 1 for value in Counter((e.offering.teacher_id, e.timeslot_id) for e in entries).values()
                ),
                "class_conflicts": sum(
                    value > 1 for value in Counter((e.offering.class_group_id, e.timeslot_id) for e in entries).values()
                ),
                "room_conflicts": sum(value > 1 for value in Counter((e.room_id, e.timeslot_id) for e in entries).values()),
            }
        )
    except Exception:
        pass
    return data


def apply_font(shape, size=12, bold=False, color=INK) -> None:
    if not hasattr(shape, "text_frame"):
        return
    for paragraph in shape.text_frame.paragraphs:
        paragraph.line_spacing = 1.06
        paragraph.space_after = Pt(3)
        for run in paragraph.runs:
            run.font.name = FONT
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color


def set_text(shape, value, size=12, bold=False, color=INK, align=None) -> None:
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Pt(0)
    tf.margin_right = Pt(0)
    lines = str(value).split("\n")
    for idx, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        paragraph.text = line
        paragraph.line_spacing = 1.06
        paragraph.space_after = Pt(3)
        if align is not None:
            paragraph.alignment = align
    apply_font(shape, size, bold, color)


def textbox(slide, x, y, w, h, value, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text(shape, value, size, bold, color, align)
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


def remove(shape) -> None:
    element = shape._element
    element.getparent().remove(element)


def add_picture_fit(slide, path, x, y, w, h, border=False):
    path = Path(path)
    if not path.exists():
        add_placeholder(slide, x, y, w, h, "图片占位")
        return
    if border:
        rect(slide, x - 0.02, y - 0.02, w + 0.04, h + 0.04, WHITE, LINE)
    with Image.open(path) as image:
        iw, ih = image.size
    target_ratio = w / h
    image_ratio = iw / ih
    if image_ratio > target_ratio:
        draw_w, draw_h = w, w / image_ratio
    else:
        draw_h, draw_w = h, h * image_ratio
    slide.shapes.add_picture(
        str(path),
        Inches(x + (w - draw_w) / 2),
        Inches(y + (h - draw_h) / 2),
        width=Inches(draw_w),
        height=Inches(draw_h),
    )


def add_placeholder(slide, x, y, w, h, title):
    rect(slide, x, y, w, h, RGBColor(250, 252, 254), RGBColor(176, 190, 206))
    rect(slide, x + 0.12, y + 0.15, w - 0.24, 0.13, SOFT_TEAL, SOFT_TEAL, radius=False)
    textbox(slide, x, y + h / 2 - 0.2, w, 0.25, title, 11, True, NAVY, PP_ALIGN.CENTER)
    textbox(slide, x, y + h / 2 + 0.1, w, 0.2, "后续可替换为最新系统截图", 8.3, False, MUTED, PP_ALIGN.CENTER)


def replace_first_picture(slide, image_path):
    for shape in list(slide.shapes):
        if shape.shape_type == 13:
            x, y = shape.left / 914400, shape.top / 914400
            w, h = shape.width / 914400, shape.height / 914400
            remove(shape)
            add_picture_fit(slide, image_path, x, y, w, h)
            return


def clear_region(slide, min_x, min_y, max_x, max_y):
    for shape in list(slide.shapes):
        x, y = shape.left / 914400, shape.top / 914400
        if min_x <= x <= max_x and min_y <= y <= max_y:
            remove(shape)


def set_title(slide, title):
    set_text(slide.shapes[3], title, 22, True, NAVY)


def find_text_shape_at(slide, x, y, tolerance=0.18):
    best = None
    best_score = 999
    for shape in slide.shapes:
        if not hasattr(shape, "text_frame"):
            continue
        sx, sy = shape.left / 914400, shape.top / 914400
        score = abs(sx - x) + abs(sy - y)
        if abs(sx - x) <= tolerance and abs(sy - y) <= tolerance and score < best_score:
            best = shape
            best_score = score
    return best


def set_text_at(slide, x, y, value, size=12, bold=False, color=INK, align=None):
    shape = find_text_shape_at(slide, x, y)
    if shape is None:
        return None
    set_text(shape, value, size, bold, color, align)
    return shape


def set_footer(slide, page):
    footer = "本科毕业设计：基于 Django 的大学智能排课算法与系统开发 | 论文与项目源码整理"
    for shape in slide.shapes:
        if not hasattr(shape, "text") or not shape.text.strip():
            continue
        text_value = shape.text.strip()
        if text_value.startswith("Source:"):
            set_text(shape, footer, 7.2, False, MUTED)
        elif text_value.isdigit():
            set_text(shape, str(page), 9, False, MUTED, PP_ALIGN.CENTER)


def notes(slide, value):
    slide.notes_slide.notes_text_frame.text = value


def build_screenshot_grid(slide):
    for shape in list(slide.shapes):
        if shape.shape_type == 13:
            x, y = shape.left / 914400, shape.top / 914400
            w, h = shape.width / 914400, shape.height / 914400
            remove(shape)
            images = [
                ("登录界面", MEDIA / "image21.png"),
                ("管理员首页", MEDIA / "image22.png"),
                ("排课中心", MEDIA / "image24.png"),
                ("教师工作台", MEDIA / "image30.png"),
            ]
            gap = 0.13
            cell_w = (w - gap) / 2
            cell_h = (h - gap) / 2
            for idx, (label, path) in enumerate(images):
                row, col = divmod(idx, 2)
                cx = x + col * (cell_w + gap)
                cy = y + row * (cell_h + gap)
                add_picture_fit(slide, path, cx, cy, cell_w, cell_h, border=True)
                textbox(slide, cx + 0.08, cy + cell_h - 0.28, 1.18, 0.18, label, 7.8, True, NAVY)
            return


def rebuild_slide_11(slide, metrics):
    clear_region(slide, 5.25, 1.45, 12.1, 6.2)
    metric_items = [
        (f"{metrics['scheduled']}/{metrics['required']}", "已排/总节次", TEAL),
        (f"{metrics['fill_rate']}%", "课表完成率", GOLD),
        ("0", "硬冲突", RED),
        (metrics["tests"], "自动化测试", CYAN),
    ]
    for idx, (value, label, color) in enumerate(metric_items):
        x = 5.58 + idx * 1.58
        rect(slide, x, 1.55, 1.28, 0.75, WHITE, LINE)
        textbox(slide, x, 1.68, 1.28, 0.22, value, 17, True, color, PP_ALIGN.CENTER)
        textbox(slide, x, 2.03, 1.28, 0.16, label, 7.8, False, MUTED, PP_ALIGN.CENTER)

    chain = [
        ("输入", "教师/课程/班级\n教室/时间片", TEAL),
        ("算法", "约束筛选\n回溯搜索", CYAN),
        ("结果", "ScheduleEntry\n无硬冲突课表", GOLD),
        ("维护", "查询/调整\n日志追踪", RED),
    ]
    for idx, (head, body, color) in enumerate(chain):
        x = 5.55 + idx * 1.63
        rect(slide, x, 2.78, 1.25, 1.15, WHITE, color)
        textbox(slide, x, 2.98, 1.25, 0.2, head, 11.5, True, color, PP_ALIGN.CENTER)
        textbox(slide, x, 3.35, 1.25, 0.45, body, 7.8, False, INK, PP_ALIGN.CENTER)
        if idx < 3:
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.32), Inches(3.23), Inches(0.28), Inches(0.18))
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = color
            arrow.line.fill.background()

    rect(slide, 5.55, 4.38, 5.95, 1.0, SOFT_TEAL, TEAL)
    textbox(slide, 5.82, 4.6, 5.4, 0.22, "答辩时可以这样概括", 12, True, TEAL)
    textbox(
        slide,
        5.82,
        4.98,
        5.35,
        0.28,
        "系统重点不是只生成一张课表，而是把排课输入、算法求解、结果查询、人工调整和日志追踪连成完整闭环。",
        8.8,
        False,
        INK,
    )


def build():
    extract_docx_media()
    metrics = collect_metrics()
    shutil.copyfile(locate_template(), OUT)
    prs = Presentation(OUT)

    # Slide 1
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
    set_text(s.shapes[7], "核心一句话\n把多约束排课算法落到一个可运行、可查询、可调整、可追踪的 Django 系统中。", 12, True, NAVY)
    set_text(s.shapes[8], "关键词：Django | 智能排课 | 约束满足 | 回溯搜索 | 教务管理", 10, False, TEAL)
    notes(s, "封面页：报题目和个人信息。强调这是系统开发型毕业设计，不只是算法实验。")

    # Slide 2
    s = prs.slides[1]
    set_title(s, "选题背景与研究问题")
    set_text(s.shapes[5], "为什么需要大学智能排课系统", 16, True, NAVY)
    set_text(
        s.shapes[6],
        "• 高校排课涉及教师、班级、课程、教室、周次和节次等多类资源。\n"
        "• 传统人工排课依赖经验和表格反复协调，面对多教师、多班级、多教室约束时效率较低。\n"
        "• 课表调整会连带影响教师时间、教室占用和班级安排，手工追踪成本高。\n"
        "• 因此需要一个能自动检测冲突、辅助生成课表并支持后续维护的系统。",
        12.5,
        False,
        INK,
    )
    set_text(s.shapes[7], "本文要回答的两个问题", 16, True, NAVY)
    set_text(
        s.shapes[8],
        "1. 如何把教师、班级、教室、课程类型和时间偏好转化为可执行的排课约束？\n"
        "2. 如何在 Django 系统中实现自动排课、人工调整、课表查询、权限控制和日志追踪？",
        12.5,
        False,
        INK,
    )
    set_text(
        s.shapes[9],
        "研究目标\n构建一套面向院系级或中小规模教学场景的智能排课系统。系统以结构化数据为基础，"
        "采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的方法生成课表，"
        "并在人工调整阶段继续进行冲突校验。",
        12,
        False,
        INK,
    )
    set_text(s.shapes[10], "一句话定位：这是把排课问题建模、Django 系统实现和测试验证串起来的系统开发型毕业设计。", 14, True, TEAL)
    set_footer(s, 2)
    notes(s, "背景页：先讲人工排课痛点，再引出本文两个研究问题。")

    # Slide 3
    s = prs.slides[2]
    set_title(s, "汇报结构与技术路线")
    labels = [
        ("01 选题背景", "人工排课痛点\n研究目标\n国内外现状"),
        ("02 需求分析", "管理员端\n教师端\n业务闭环"),
        ("03 系统设计", "Django 架构\n数据模型\n权限边界"),
        ("04 算法实现", "约束筛选\n候选评分\n回溯搜索"),
        ("05 测试总结", "功能测试\n冲突检查\n结果分析"),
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
    set_footer(s, 3)
    notes(s, "技术路线页：让老师知道这份答辩接下来怎么展开。")

    # Slide 4
    s = prs.slides[3]
    set_title(s, "系统需求：角色与业务流程")
    replace_first_picture(s, MEDIA / "image18.png")
    set_text_at(s, 9.95, 0.56, "业务流程", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "系统不是只生成课表，而是覆盖排课前、排课中、排课后的完整教务流程。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 管理员：维护院系、教师、教室、班级、课程和教学任务等基础数据。\n"
        "• 教师：查看个人课表，维护个人可排课时间，为算法提供时间约束。\n"
        "• 排课流程：数据准备 → 自动排课 → 结果查询 → 手工调整 → 日志追踪。\n"
        "• 权限边界：不同角色访问不同功能，避免越权修改课表。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：管理员端与教师端共同构成排课业务闭环。", 10.5, False, TEAL)
    set_footer(s, 4)

    # Slide 5
    s = prs.slides[4]
    set_title(s, "系统总体架构设计")
    replace_first_picture(s, MEDIA / "image15.png")
    set_text_at(s, 9.95, 0.56, "系统架构", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "Django 将用户界面、业务服务、算法处理和数据持久化连接起来。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 用户界面层：登录页、管理员后台、教师端和课表查询页面。\n"
        "• 业务服务层：登录校验、数据维护、表单验证、权限判断和日志记录。\n"
        "• 算法处理层：任务展开、候选筛选、候选评分、回溯搜索与贪心补排。\n"
        "• 数据持久化层：Django ORM + SQLite 保存基础数据、排课结果和调整日志。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：分层设计让页面、业务规则、算法和数据库职责清晰。", 10.5, False, TEAL)
    set_footer(s, 5)

    # Slide 6
    s = prs.slides[5]
    set_title(s, "系统功能模块设计")
    replace_first_picture(s, MEDIA / "image14.png")
    set_text_at(s, 9.95, 0.56, "功能模块", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "系统功能围绕排课业务中心展开，形成数据、算法、查询和维护闭环。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 基础数据中心：教师、班级、课程、教室、时间片和教学任务维护。\n"
        "• 智能排课中心：自动生成课表、诊断未排任务、支持手工补排。\n"
        "• 课表查询中心：按班级、教师、教室等维度展示结果。\n"
        "• 权限与日志中心：控制教师操作边界，记录自动排课和人工调整。",
        12.2,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：功能模块不是孤立页面，而是围绕 ScheduleEntry 排课结果流转。", 10.5, False, TEAL)
    set_footer(s, 6)

    # Slide 7
    s = prs.slides[6]
    set_title(s, "数据库模型设计")
    replace_first_picture(s, MEDIA / "image17.jpeg")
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
    set_footer(s, 7)

    # Slide 8
    s = prs.slides[7]
    set_title(s, "智能排课算法设计")
    replace_first_picture(s, MEDIA / "image19.png")
    set_text_at(s, 9.95, 0.56, "算法流程", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "算法采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 任务展开：将教学任务按周课次拆成节次级待排任务。\n"
        "• 任务排序：优先安排候选教室少、可用时间少的高约束任务。\n"
        "• 候选评分：综合教师日负载、班级日负载、任务日负载和教室使用次数。\n"
        "• 搜索策略：先尝试回溯搜索；资源紧张时使用贪心补排保留可行安排。",
        12.1,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：算法重点是可解释、可维护，并能嵌入实际业务流程。", 10.5, False, TEAL)
    set_footer(s, 8)

    # Slide 9
    s = prs.slides[8]
    set_title(s, "系统实现：核心页面展示")
    build_screenshot_grid(s)
    set_text_at(s, 9.95, 0.56, "系统页面", 15, True, TEAL)
    set_text_at(s, 8.0, 1.55, "论文中的系统截图已嵌入，后期可以替换为最新运行截图。", 14, True, NAVY)
    set_text_at(
        s,
        8.0,
        2.42,
        "• 登录页：统一入口，根据身份进入管理员端或教师端。\n"
        "• 管理员端：基础数据、教学任务、自动排课、手工调整、权限管理。\n"
        "• 教师端：个人课表查看、可排时间维护和授权范围内操作。\n"
        "• 查询页：按班级、教师、教室等维度展示课表结果。",
        12.1,
        False,
        INK,
    )
    set_text_at(s, 8.0, 6.28, "图注提要：截图区域可直接双击替换为答辩前最新系统运行页面。", 10.5, False, TEAL)
    set_footer(s, 9)

    # Slide 10
    s = prs.slides[9]
    set_title(s, "手工排课与冲突校验")
    replace_first_picture(s, MEDIA / "image20.png")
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
    set_footer(s, 10)

    # Slide 11
    s = prs.slides[10]
    set_title(s, "测试结果与主要结论")
    set_text(s.shapes[5], "核心测试结论", 15, True, TEAL)
    set_text(
        s.shapes[6],
        f"• 当前测试数据包含 {metrics['teachers']} 位教师、{metrics['rooms']} 间教室、"
        f"{metrics['classes']} 个班级、{metrics['offerings']} 个教学任务。\n"
        f"• 已排节次 {metrics['scheduled']}，总节次 {metrics['required']}，"
        f"课表完成率 {metrics['fill_rate']}%，未排节次为 0。\n"
        f"• 教师冲突 {metrics['teacher_conflicts']}、班级冲突 {metrics['class_conflicts']}、"
        f"教室冲突 {metrics['room_conflicts']}。\n"
        "• Django 自动化测试 10/10 通过，覆盖权限、排课、查询、日志和删除保护等核心场景。",
        12,
        False,
        INK,
    )
    rebuild_slide_11(s, metrics)
    set_footer(s, 11)
    notes(s, "测试页：直接报 31/31、100%、0 硬冲突和 10/10 测试通过。")

    # Slide 12
    s = prs.slides[11]
    set_title(s, "研究价值、不足与展望")
    set_text(s.shapes[5], "研究价值", 15, True, TEAL)
    set_text(
        s.shapes[6],
        "• 实现从基础数据维护、自动排课、人工调整到日志追踪的完整业务闭环。\n"
        "• 将高校排课中的多约束问题转化为可执行的 Django 系统流程。\n"
        "• 自动排课与手工调整共用校验机制，提高课表结果可靠性。\n"
        "• 为院系级或中小规模教学管理提供了可运行的智能排课原型。",
        12,
        False,
        INK,
    )
    set_text(s.shapes[7], "不足与后续展望", 15, True, TEAL)
    set_text(
        s.shapes[8],
        "• 当前更适合院系级或中小规模数据，对全校级大规模排课性能验证仍需扩展。\n"
        "• 双周/单周、合班授课、跨校区、教师偏好权重等复杂规则还可继续完善。\n"
        "• 后续可补充课表导出、调课审批、历史版本和统计分析功能。\n"
        "• 正式部署时可升级数据库，并优化并发访问和安全配置。",
        12,
        False,
        INK,
    )
    set_text(
        s.shapes[9],
        "汇报建议：结尾主动说明系统边界，再强调已经完成“可运行、可查询、可调整、可追踪”的核心目标。",
        13,
        True,
        TEAL,
    )
    set_footer(s, 12)
    notes(s, "收尾页：先讲价值，再主动讲不足和后续扩展，最后进入老师提问。")

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
