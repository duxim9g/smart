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
MEDIA = ROOT / "thesis_assets" / "official_docx_media"
OUT = Path.home() / "Desktop" / "基于Django的大学智能排课算法与系统开发_本科答辩PPT_tkae风格_论文正式图.pptx"

FONT = "Microsoft YaHei"
TITLE_FONT = "Microsoft YaHei"

NAVY = RGBColor(12, 34, 58)
NAVY_2 = RGBColor(22, 56, 88)
BLUE = RGBColor(42, 112, 190)
TEAL = RGBColor(0, 141, 150)
GOLD = RGBColor(215, 160, 72)
RED = RGBColor(190, 67, 88)
INK = RGBColor(25, 35, 50)
MUTED = RGBColor(89, 103, 121)
LIGHT = RGBColor(247, 250, 253)
LINE = RGBColor(225, 232, 241)
WHITE = RGBColor(255, 255, 255)
SOFT_TEAL = RGBColor(232, 248, 247)
SOFT_BLUE = RGBColor(232, 242, 252)
SOFT_GOLD = RGBColor(255, 248, 235)
SOFT_RED = RGBColor(255, 241, 244)

W = 13.333
H = 7.5


def media(name: str) -> Path:
    return MEDIA / name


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
        "hard_conflicts": 0,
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
        hard_conflicts = (
            sum(v > 1 for v in Counter((e.offering.teacher_id, e.timeslot_id) for e in entries).values())
            + sum(v > 1 for v in Counter((e.offering.class_group_id, e.timeslot_id) for e in entries).values())
            + sum(v > 1 for v in Counter((e.room_id, e.timeslot_id) for e in entries).values())
        )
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
                "hard_conflicts": hard_conflicts,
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
    for run in p.runs:
        set_run(run, size, bold, color)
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


def pill(slide, x, y, w, h, value, fill=SOFT_TEAL, color=TEAL, size=8.8):
    shape = rect(slide, x, y, w, h, fill, fill, True)
    tf = shape.text_frame
    tf.clear()
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = value
    p.alignment = PP_ALIGN.CENTER
    for run in p.runs:
        set_run(run, size, True, color)
    return shape


def bullet_box(slide, x, y, w, h, items, size=10.4, color=INK):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.03)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = "• " + item
        p.space_after = Pt(5)
        p.line_spacing = 1.08
        for run in p.runs:
            set_run(run, size, False, color)
    return box


def fit_picture(slide, path, x, y, w, h, border=True):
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
        dw = w
        dh = w / img_ratio
    else:
        dh = h
        dw = h * img_ratio
    dx = x + (w - dw) / 2
    dy = y + (h - dh) / 2
    slide.shapes.add_picture(str(path), Inches(dx), Inches(dy), width=Inches(dw), height=Inches(dh))


def placeholder(slide, x, y, w, h, title):
    rect(slide, x, y, w, h, RGBColor(250, 252, 254), RGBColor(180, 193, 210), True)
    text(slide, x, y + h / 2 - 0.15, w, 0.22, title, 11, True, NAVY, PP_ALIGN.CENTER)
    text(slide, x, y + h / 2 + 0.16, w, 0.18, "答辩前可替换为最新系统截图", 8.3, False, MUTED, PP_ALIGN.CENTER)


def footer(slide, page, source="Source: 论文《基于Django的大学智能排课算法与系统开发》及项目源码"):
    text(slide, 0.72, 7.12, 9.0, 0.16, source, 7.2, False, RGBColor(124, 136, 153))
    text(slide, 12.0, 7.08, 0.55, 0.18, str(page), 9, False, RGBColor(124, 136, 153), PP_ALIGN.RIGHT)


def base(slide, page, title, subtitle="", tag=""):
    rect(slide, 0, 0, W, H, LIGHT, LIGHT, False)
    rect(slide, 0, 0, W, 0.18, NAVY, NAVY, False)
    if tag:
        pill(slide, 0.72, 0.55, 1.05, 0.28, tag, SOFT_TEAL, TEAL, 8.2)
    text(slide, 0.72, 0.88, 7.9, 0.38, title, 22, True, NAVY)
    if subtitle:
        text(slide, 0.74, 1.34, 8.6, 0.22, subtitle, 9.8, False, MUTED)
    footer(slide, page)


def figure_slide(prs, page, tag, title, figure_label, lead, bullets, image, caption):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, page, title, lead, tag)
    text(slide, 0.82, 1.88, 1.0, 0.22, figure_label, 11, True, TEAL)
    bullet_box(slide, 0.82, 2.3, 4.65, 2.65, bullets, 10.2, INK)
    rect(slide, 0.82, 5.25, 4.65, 0.62, WHITE, LINE, True)
    text(slide, 1.03, 5.42, 4.18, 0.18, caption, 8.5, False, MUTED)
    fit_picture(slide, image, 5.85, 1.72, 6.65, 4.95)
    return slide


def metric_card(slide, x, y, w, value, label, color):
    rect(slide, x, y, w, 0.76, WHITE, LINE, True)
    text(slide, x, y + 0.1, w, 0.28, value, 18, True, color, PP_ALIGN.CENTER)
    text(slide, x, y + 0.45, w, 0.18, label, 7.9, False, MUTED, PP_ALIGN.CENTER)


def build():
    data = collect_metrics()
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)

    # 1 cover, inspired by the reference PPT cover: strong dark title field + concise research positioning.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, W, H, NAVY, NAVY, False)
    rect(slide, 8.8, 0, 4.55, H, NAVY_2, NAVY_2, False)
    for i in range(8):
        rect(slide, 9.15 + i * 0.33, 1.0 + i * 0.52, 1.9, 0.012, RGBColor(92, 140, 164), None, False)
    fit_picture(slide, media("image1.png"), 10.0, 0.72, 1.18, 1.18, False)
    text(slide, 0.78, 0.78, 2.4, 0.28, "毕业设计答辩", 14, True, GOLD)
    text(slide, 0.78, 1.48, 7.4, 1.08, "基于 Django 的大学智能排课\n算法与系统开发", 34, True, WHITE)
    text(slide, 0.82, 2.92, 7.1, 0.44, "面向院系级教学管理场景，围绕教师、班级、课程、教室与时间片等资源，实现自动排课、人工调整、课表查询和日志追踪。", 12, False, RGBColor(211, 228, 238))
    rect(slide, 0.82, 3.72, 6.85, 0.01, GOLD, GOLD, False)
    for i, (k, v) in enumerate([("答辩人", "金冉冉"), ("专业", "计算机科学与技术"), ("指导教师", "姜琴")]):
        x = 0.84 + i * 2.22
        text(slide, x, 4.2, 0.7, 0.17, k, 8.2, False, RGBColor(183, 203, 217))
        text(slide, x + 0.68, 4.17, 1.38, 0.22, v, 10.6, True, WHITE)
    text(slide, 0.84, 6.86, 3.8, 0.18, "本科毕业设计 · 2026", 8.2, False, RGBColor(184, 203, 217))

    # 2
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 2, "汇报结构", "从问题背景、系统方法、实现结果到总结展望，形成完整答辩叙事", "Outline")
    agenda = [
        ("01", "选题目的与意义", "高校排课痛点、问题本质与研究价值"),
        ("02", "采用资料与主要方法", "论文资料、项目源码、技术路线与算法方法"),
        ("03", "基本内容与系统实现", "需求分析、架构设计、数据库、算法和页面功能"),
        ("04", "测试结论与展望", "功能测试、结果指标、不足与后续优化"),
    ]
    for i, (num, title, body) in enumerate(agenda):
        y = 1.85 + i * 0.95
        rect(slide, 0.95, y, 10.9, 0.66, WHITE, LINE, True)
        text(slide, 1.18, y + 0.17, 0.48, 0.18, num, 13, True, [TEAL, BLUE, GOLD, RED][i])
        text(slide, 1.9, y + 0.15, 2.35, 0.2, title, 12.2, True, NAVY)
        text(slide, 4.5, y + 0.16, 6.55, 0.18, body, 9.4, False, MUTED)
    rect(slide, 0.95, 5.98, 10.9, 0.55, SOFT_TEAL, SOFT_TEAL, True)
    text(slide, 1.18, 6.15, 10.2, 0.17, "答辩重点：不是只展示一个算法，而是说明算法如何落到可运行、可查询、可调整、可追踪的 Django 系统中。", 8.8, False, NAVY)

    # 3
    figure_slide(
        prs,
        3,
        "Background",
        "选题背景与研究意义",
        "问题定位",
        "高校排课看似是表格编排，本质是多资源、多约束下的组合优化与管理流程问题。",
        [
            "人工排课依赖经验和反复协调，课程规模增加后效率下降明显。",
            "教师、班级、教室、时间片、课程类型和容量共同影响排课结果。",
            "课表形成后仍需查询、调整和追踪，单纯生成课表无法覆盖真实教务流程。",
        ],
        media("image13.png"),
        "图示提要：核心业务流程从登录、数据准备、自动排课到结果查看和手工调整。",
    )

    # 4
    figure_slide(
        prs,
        4,
        "System",
        "系统角色与功能模块",
        "图3.3",
        "系统围绕管理员和教师两类角色展开，功能覆盖排课前、排课中和排课后的主要环节。",
        [
            "管理员负责基础数据、教学任务、自动排课、手工调整和权限管理。",
            "教师侧主要完成个人课表查看和可用时间维护。",
            "基础数据中心、智能排课中心、课表查询中心和日志权限模块共同构成闭环。",
        ],
        media("image14.png"),
        "图注提要：系统功能模块结构图，体现排课业务的功能边界。",
    )

    # 5
    figure_slide(
        prs,
        5,
        "Method",
        "采用资料与技术路线",
        "图3.2",
        "本文综合使用论文资料、项目源码和测试数据，按系统类毕业设计流程推进。",
        [
            "资料来源包括论文正文、开题材料、Django 项目源码和 SQLite 测试数据。",
            "开发流程为需求分析、总体设计、数据库设计、算法实现、功能开发和测试验证。",
            "技术栈采用 Python、Django、Django ORM、SQLite 与前端模板。",
        ],
        media("image16.png"),
        "图注提要：需求分析到测试验证的技术路线与业务流程。",
    )

    # 6
    figure_slide(
        prs,
        6,
        "Architecture",
        "系统总体架构设计",
        "图4.1",
        "系统采用 B/S 模式和 Django 分层结构，将界面、业务、算法与数据持久化分离。",
        [
            "用户界面层负责登录、管理员端、教师端和课表查询页面。",
            "业务服务层处理表单校验、权限控制、请求响应和日志记录。",
            "算法处理层负责候选筛选、冲突检测、评分和排课结果生成。",
        ],
        media("image15.png"),
        "图注提要：Django 技术实现视角下的系统总体架构。",
    )

    # 7
    figure_slide(
        prs,
        7,
        "Database",
        "数据库模型设计",
        "图4.3",
        "数据模型将排课输入、约束条件、排课结果和调整日志统一组织起来。",
        [
            "CourseOffering 表达“哪门课、哪位教师、哪个班级”的待排任务。",
            "Timeslot 与 Room 表达“何时、何地”的资源取值域。",
            "ScheduleEntry 与 ScheduleAdjustmentLog 分别保存课表结果和调整过程。",
        ],
        media("image17.jpeg"),
        "图注提要：系统 E-R 图，支撑自动排课、查询和后续调整。",
    )

    # 8
    figure_slide(
        prs,
        8,
        "Algorithm",
        "排课模型与约束体系",
        "图5.1",
        "排课算法先将教学任务展开为节次级任务，再在时间片和教室组合中寻找可行解。",
        [
            "硬约束包括教师冲突、班级冲突、教室占用、教室容量、教室类型和教师可用时间。",
            "软约束通过候选评分体现，尽量使教师负载、班级负载和教室使用更均衡。",
            "同一套约束逻辑同时服务于自动排课和手工调整。",
        ],
        media("image18.png"),
        "图注提要：排课模型与约束体系时序图。",
    )

    # 9
    figure_slide(
        prs,
        9,
        "Algorithm",
        "多约束自动排课算法",
        "图5.2",
        "项目代码中采用“约束筛选 + 启发式排序 + 回溯搜索 + 贪心补排”的混合策略。",
        [
            "先按教室容量、教室类型和教师可用时间过滤候选安排。",
            "再优先处理候选资源更少的任务，降低后续无法排入的概率。",
            "回溯搜索无法得到完整解时，使用贪心补排保留尽可能多的可行安排。",
        ],
        media("image19.png"),
        "图注提要：多约束自动排课算法流程图。",
    )

    # 10
    figure_slide(
        prs,
        10,
        "Validation",
        "手工排课冲突校验",
        "图5.3",
        "人工调整不是绕开算法规则，而是在保存前继续执行冲突校验。",
        [
            "新增或修改排课记录时，系统检查教师、班级和教室在目标时间是否已被占用。",
            "同时校验课程类型、教室容量、节次上限和教师可用时间。",
            "合法调整才会保存，并写入 ScheduleAdjustmentLog，便于后续追踪。",
        ],
        media("image20.png"),
        "图注提要：手工排课冲突校验流程图。",
    )

    # 11 screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 11, "系统实现展示：管理员端", "以下图片均来自论文正式截图，用于展示系统真实页面形态", "UI")
    shots = [
        ("image21.png", "登录界面"),
        ("image22.png", "管理员首页"),
        ("image23.png", "基础数据中心"),
        ("image24.png", "教学任务管理"),
    ]
    for i, (img, cap) in enumerate(shots):
        x = 0.8 + (i % 2) * 5.9
        y = 1.78 + (i // 2) * 2.35
        fit_picture(slide, media(img), x, y, 5.25, 1.82)
        pill(slide, x + 0.1, y + 1.9, 1.55, 0.26, cap, WHITE, NAVY, 8.2)

    # 12 screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 12, "系统实现展示：排课与查询", "自动排课、手工调整和课表查询共同支撑教务管理闭环", "UI")
    shots = [
        ("image25.png", "排课中心"),
        ("image26.png", "手工补排"),
        ("image27.png", "课表查询"),
        ("image28.png", "空闲教室查询"),
    ]
    for i, (img, cap) in enumerate(shots):
        x = 0.8 + (i % 2) * 5.9
        y = 1.78 + (i // 2) * 2.35
        fit_picture(slide, media(img), x, y, 5.25, 1.82)
        pill(slide, x + 0.1, y + 1.9, 1.55, 0.26, cap, WHITE, NAVY, 8.2)

    # 13 screenshots
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 13, "系统实现展示：权限与教师端", "教师端突出个人课表查看和可用时间维护，管理员端保留全局管理能力", "UI")
    shots = [
        ("image29.png", "权限管理"),
        ("image30.png", "教师课表"),
        ("image31.png", "教师可用时间"),
    ]
    for i, (img, cap) in enumerate(shots):
        x = 0.82 + i * 3.98
        y = 2.0
        fit_picture(slide, media(img), x, y, 3.48, 2.55)
        pill(slide, x + 0.1, y + 2.66, 1.65, 0.28, cap, WHITE, NAVY, 8.2)
    rect(slide, 0.95, 5.62, 10.9, 0.62, SOFT_BLUE, SOFT_BLUE, True)
    text(slide, 1.2, 5.8, 10.35, 0.18, "权限设计保证教师只能访问个人相关功能，管理员负责全局排课与维护，符合院系教务管理的实际分工。", 8.8, False, NAVY)

    # 14 test metrics
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 14, "系统测试与排课结果分析", "测试覆盖功能流程、约束校验和排课结果指标", "Result")
    values = [
        (f"{data['scheduled']}/{data['required']}", "已排/总节次", TEAL),
        (f"{data['fill_rate']}%", "排课完成率", GOLD),
        (str(data["hard_conflicts"]), "硬冲突数量", RED),
        ("10/10", "功能测试通过", BLUE),
        (f"{data['utilization']}%", "教室利用率", NAVY),
    ]
    for i, (value, label, color) in enumerate(values):
        metric_card(slide, 0.82 + i * 2.12, 1.75, 1.6, value, label, color)
    fit_picture(slide, media("image33.png"), 0.95, 2.95, 5.0, 2.65)
    bullet_box(
        slide,
        6.3,
        3.0,
        5.2,
        2.2,
        [
            "测试数据下系统能生成完整课表，且教师、班级、教室三类硬冲突为 0。",
            "功能测试覆盖登录权限、基础数据维护、自动排课、手工排课、课表查询和删除保护。",
            "结果说明该系统能够满足院系级或中小规模教学场景的基本排课管理需求。",
        ],
        10.0,
        INK,
    )

    # 15 conclusion
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base(slide, 15, "研究结论、不足与展望", "系统已经形成可运行原型，后续仍可继续扩展复杂教务场景", "Conclusion")
    items = [
        ("主要结论", "完成基础数据维护、自动排课、手工调整、课表查询、权限控制和日志追踪。", TEAL, SOFT_TEAL),
        ("研究价值", "将约束满足思想与 Django 工程实现结合，形成院系级智能排课原型。", BLUE, SOFT_BLUE),
        ("不足之处", "当前更适合中小规模场景，对单双周、合班授课、跨校区和复杂偏好支持仍有限。", RED, SOFT_RED),
        ("后续展望", "可扩展多目标优化、调课审批、课表导出、历史版本管理和正式部署能力。", GOLD, SOFT_GOLD),
    ]
    for i, (title, body, color, fill) in enumerate(items):
        y = 1.75 + i * 1.02
        rect(slide, 0.95, y, 10.9, 0.72, fill, fill, True)
        rect(slide, 0.95, y, 0.08, 0.72, color, color, False)
        text(slide, 1.22, y + 0.17, 1.25, 0.2, title, 11, True, NAVY)
        text(slide, 2.75, y + 0.18, 8.55, 0.18, body, 9.2, False, INK)

    # 16 thanks
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, W, H, NAVY, NAVY, False)
    rect(slide, 8.8, 0, 4.55, H, NAVY_2, NAVY_2, False)
    fit_picture(slide, media("image1.png"), 10.0, 0.85, 1.18, 1.18, False)
    text(slide, 0.85, 1.35, 6.9, 0.48, "谢谢各位老师", 32, True, WHITE)
    text(slide, 0.88, 2.08, 6.2, 0.32, "恳请批评指正", 18, False, RGBColor(211, 228, 238))
    rect(slide, 0.9, 2.76, 5.8, 0.01, GOLD, GOLD, False)
    text(slide, 0.9, 3.28, 6.2, 0.28, "基于 Django 的大学智能排课算法与系统开发", 13, True, RGBColor(228, 238, 244))
    text(slide, 0.9, 3.82, 4.5, 0.2, "答辩人：金冉冉    指导教师：姜琴", 10.2, False, RGBColor(199, 218, 230))
    text(slide, 0.9, 6.86, 3.8, 0.18, "本科毕业设计答辩 · 2026", 8.2, False, RGBColor(184, 203, 217))

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
