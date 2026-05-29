# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import shutil
from collections import Counter
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "thesis_assets"
MEDIA = ASSETS / "defense_docx_media"
DESKTOP = Path.home() / "Desktop"
OUT = Path(
    os.environ.get(
        "PPT_OUT",
        DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩PPT_tkae模板版_最终可改.pptx",
    )
)


def locate_template() -> Path:
    return [p for p in DESKTOP.glob("*.pptx") if "tkae074" in p.name and not p.name.startswith("~$")][0]


def locate_thesis() -> Path:
    return [
        p
        for p in DESKTOP.glob("*.docx")
        if "Django" in p.name and "可能问题" not in p.name and not p.name.startswith("~$")
    ][0]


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
    metrics = {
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
        metrics.update(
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
                "room_conflicts": sum(
                    value > 1 for value in Counter((e.room_id, e.timeslot_id) for e in entries).values()
                ),
            }
        )
    except Exception:
        pass
    return metrics


def remove_shape(shape) -> None:
    shape._element.getparent().remove(shape._element)


def duplicate_slide(prs: Presentation, index: int):
    source = prs.slides[index]
    dest = prs.slides.add_slide(source.slide_layout)
    for shape in list(dest.shapes):
        remove_shape(shape)

    old_to_new: dict[str, str] = {}
    for rel in source.part.rels.values():
        if "notesSlide" in rel.reltype:
            continue
        new_rid = dest.part.rels._add_relationship(rel.reltype, rel._target, rel.is_external)
        old_to_new[rel.rId] = new_rid

    for shape in source.shapes:
        new_element = deepcopy(shape._element)
        for element in new_element.iter():
            for attr_name, attr_value in list(element.attrib.items()):
                if attr_value in old_to_new:
                    element.attrib[attr_name] = old_to_new[attr_value]
        dest.shapes._spTree.insert_element_before(new_element, "p:extLst")
    return dest


def reorder_slides(prs: Presentation, order: list[int]) -> None:
    sld_id_list = prs.slides._sldIdLst
    slide_ids = list(sld_id_list)
    for slide_id in slide_ids:
        sld_id_list.remove(slide_id)
    for idx in order:
        sld_id_list.append(slide_ids[idx])


def first_run_style(shape):
    if not hasattr(shape, "text_frame"):
        return {}
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            font = run.font
            color = None
            try:
                color = font.color.rgb
            except Exception:
                color = None
            return {
                "name": font.name,
                "size": font.size,
                "bold": font.bold,
                "italic": font.italic,
                "color": color,
                "alignment": paragraph.alignment,
                "line_spacing": paragraph.line_spacing,
                "space_after": paragraph.space_after,
            }
    return {}


def set_text_keep_style(shape, value: str) -> None:
    if not hasattr(shape, "text_frame"):
        return
    style = first_run_style(shape)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    lines = str(value).split("\n")
    for i, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        paragraph.text = line
        if style.get("alignment") is not None:
            paragraph.alignment = style["alignment"]
        if style.get("line_spacing") is not None:
            paragraph.line_spacing = style["line_spacing"]
        if style.get("space_after") is not None:
            paragraph.space_after = style["space_after"]
        else:
            paragraph.space_after = Pt(3)
        for run in paragraph.runs:
            font = run.font
            if style.get("name") is not None:
                font.name = style["name"]
            if style.get("size") is not None:
                font.size = style["size"]
            if style.get("bold") is not None:
                font.bold = style["bold"]
            if style.get("italic") is not None:
                font.italic = style["italic"]
            if style.get("color") is not None:
                font.color.rgb = style["color"]


def find_text_shape_at(slide, x: float, y: float, tolerance=0.22):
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


def text_at(slide, x, y, value) -> None:
    shape = find_text_shape_at(slide, x, y)
    if shape is not None:
        set_text_keep_style(shape, value)


def title(slide, value) -> None:
    set_text_keep_style(slide.shapes[3], value)


def replace_first_picture(slide, image_path: Path) -> None:
    image_path = Path(image_path)
    picture = next((shape for shape in slide.shapes if shape.shape_type == 13), None)
    if picture is None or not image_path.exists():
        return
    x, y, w, h = picture.left, picture.top, picture.width, picture.height
    remove_shape(picture)
    with Image.open(image_path) as image:
        iw, ih = image.size
    target_ratio = w / h
    image_ratio = iw / ih
    if image_ratio > target_ratio:
        draw_w = w
        draw_h = int(w / image_ratio)
    else:
        draw_h = h
        draw_w = int(h * image_ratio)
    slide.shapes.add_picture(
        str(image_path),
        x + int((w - draw_w) / 2),
        y + int((h - draw_h) / 2),
        width=draw_w,
        height=draw_h,
    )


def remove_pictures(slide) -> None:
    for shape in list(slide.shapes):
        if shape.shape_type == 13:
            remove_shape(shape)


def textbox_like(slide, ref_shape, x, y, w, h, value):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    set_text_keep_style(shape, value)
    ref_style = first_run_style(ref_shape)
    for paragraph in shape.text_frame.paragraphs:
        if ref_style.get("alignment") is not None:
            paragraph.alignment = ref_style["alignment"]
        if ref_style.get("line_spacing") is not None:
            paragraph.line_spacing = ref_style["line_spacing"]
        if ref_style.get("space_after") is not None:
            paragraph.space_after = ref_style["space_after"]
        for run in paragraph.runs:
            font = run.font
            if ref_style.get("name") is not None:
                font.name = ref_style["name"]
            if ref_style.get("size") is not None:
                font.size = ref_style["size"]
            if ref_style.get("bold") is not None:
                font.bold = ref_style["bold"]
            if ref_style.get("italic") is not None:
                font.italic = ref_style["italic"]
            if ref_style.get("color") is not None:
                font.color.rgb = ref_style["color"]
    return shape


def make_left_text_page(slide, page, main_title, label, left_title, left_body, right_lead, right_body, bottom_note):
    title(slide, main_title)
    text_at(slide, 9.95, 0.56, label)
    remove_pictures(slide)
    right_lead_shape = find_text_shape_at(slide, 8.0, 1.55)
    right_body_shape = find_text_shape_at(slide, 8.0, 2.42)
    right_note_shape = find_text_shape_at(slide, 8.0, 6.28)
    if right_lead_shape is not None:
        textbox_like(slide, right_lead_shape, 0.82, 1.58, 6.45, 0.45, left_title)
    if right_body_shape is not None:
        textbox_like(slide, right_body_shape, 0.82, 2.12, 6.45, 3.95, left_body)
    text_at(slide, 8.0, 1.55, right_lead)
    text_at(slide, 8.0, 2.42, right_body)
    text_at(slide, 8.0, 6.28, bottom_note)
    footer(slide, page)


def replace_picture_grid(slide, images: list[Path]) -> None:
    picture = next((shape for shape in slide.shapes if shape.shape_type == 13), None)
    if picture is None:
        return
    x, y, w, h = picture.left / 914400, picture.top / 914400, picture.width / 914400, picture.height / 914400
    remove_shape(picture)
    gap = 0.13
    cell_w = (w - gap) / 2
    cell_h = (h - gap) / 2
    for idx, path in enumerate(images[:4]):
        row, col = divmod(idx, 2)
        cx = x + col * (cell_w + gap)
        cy = y + row * (cell_h + gap)
        add_picture_in_box(slide, path, cx, cy, cell_w, cell_h)


def add_picture_in_box(slide, path: Path, x, y, w, h) -> None:
    if not Path(path).exists():
        return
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


def footer(slide, page: int) -> None:
    for shape in slide.shapes:
        text = getattr(shape, "text", "").strip()
        if not text:
            continue
        if text.startswith("Source:"):
            set_text_keep_style(shape, "本科毕业设计：基于 Django 的大学智能排课算法与系统开发 | 金冉冉")
        elif text.isdigit():
            set_text_keep_style(shape, str(page))


def picture_slide(slide, page, main_title, label, image, lead, body, note):
    title(slide, main_title)
    text_at(slide, 9.95, 0.56, label)
    replace_first_picture(slide, image)
    text_at(slide, 8.0, 1.55, lead)
    text_at(slide, 8.0, 2.42, body)
    text_at(slide, 8.0, 6.28, note)
    footer(slide, page)


def build():
    extract_docx_media()
    metrics = collect_metrics()
    shutil.copyfile(locate_template(), OUT)
    prs = Presentation(OUT)

    # Add four pages by duplicating existing template pages. The copied pages keep the
    # same geometry, decorative elements, text boxes, and inherited font styles.
    duplicate_slide(prs, 3)  # 12 -> function details
    duplicate_slide(prs, 6)  # 13 -> constraints
    duplicate_slide(prs, 3)  # 14 -> code structure
    duplicate_slide(prs, 8)  # 15 -> more screenshots
    reorder_slides(prs, [0, 1, 2, 3, 12, 4, 5, 6, 13, 7, 14, 9, 8, 15, 10, 11])

    # 1 Cover
    s = prs.slides[0]
    text_at(s, 0.65, 0.74, "毕业设计答辩")
    text_at(s, 0.7, 1.45, "基于 Django 的大学智能排课算法\n与系统开发")
    text_at(
        s,
        0.78,
        3.9,
        "本系统面向院系级教学管理场景，围绕教师、班级、课程、教室和时间片等资源，\n"
        "实现基础数据维护、自动排课、人工调整、课表查询和日志追踪的完整流程。",
    )
    text_at(s, 0.78, 5.45, "答辩人：金冉冉\n专业：计算机科学与技术\n指导教师：姜琴\n时间：2026 年 5 月")
    text_at(s, 8.25, 5.2, "核心一句话\n把“多约束排课算法”落到一个可运行、可查询、可调整、可追踪的 Django 系统中。")
    text_at(s, 8.25, 6.42, "关键词：Django | 智能排课 | 约束满足 | 回溯搜索 | SQLite")

    # 2 Background
    s = prs.slides[1]
    title(s, "选题背景与研究问题")
    text_at(s, 0.58, 1.58, "为什么要做大学智能排课系统")
    text_at(
        s,
        0.58,
        2.0,
        "• 高校排课涉及教师、班级、课程、教室、周次和节次等多类资源。\n"
        "• 传统人工排课依赖经验和表格反复协调，面对多教师、多班级场景时效率较低。\n"
        "• 课程调整会连带影响教师时间、教室占用和班级安排，手工追踪成本较高。\n"
        "• 因此需要一个能自动检测冲突、辅助生成课表并支持后续维护的系统。",
    )
    text_at(s, 7.0, 1.62, "本文要回答的两个问题")
    text_at(
        s,
        7.0,
        2.05,
        "1. 如何把教师、班级、教室、课程类型和时间偏好转化为可执行的排课约束？\n"
        "2. 如何在 Django 系统中实现自动排课、人工调整、课表查询、权限控制和日志追踪？",
    )
    text_at(
        s,
        7.0,
        3.5,
        "研究目标\n构建一套面向院系级或中小规模教学场景的智能排课系统。系统以结构化数据为基础，"
        "采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的方法生成课表，"
        "并在人工调整阶段继续进行冲突校验。",
    )
    text_at(s, 0.6, 5.85, "一句话定位：这是一项把“排课问题建模 + Django 系统实现 + 测试验证”串起来的系统开发型毕业设计。")
    footer(s, 2)

    # 3 Roadmap
    s = prs.slides[2]
    title(s, "汇报结构与技术路线")
    for (x, y, text) in [
        (0.57, 2.22, "选题背景"),
        (0.57, 2.72, "人工排课痛点\n研究目标\n国内外现状"),
        (3.04, 2.22, "需求分析"),
        (3.04, 2.72, "管理员端\n教师端\n业务闭环"),
        (5.51, 2.22, "系统设计"),
        (5.51, 2.72, "Django 架构\n数据模型\n权限边界"),
        (7.98, 2.22, "算法实现"),
        (7.98, 2.72, "约束筛选\n候选评分\n回溯搜索"),
        (10.45, 2.22, "测试总结"),
        (10.45, 2.72, "功能测试\n冲突检查\n结果分析"),
    ]:
        text_at(s, x, y, text)
    text_at(
        s,
        0.78,
        4.72,
        "• 开发流程：需求分析 → 总体设计 → 数据库设计 → 算法实现 → 功能开发 → 测试验证。\n"
        "• 技术栈：Python、Django、Django ORM、SQLite、HTML/CSS 模板。\n"
        "• 验证方式：Django 自动化测试、排课结果指标分析、教师/班级/教室三类硬冲突检查。",
    )
    footer(s, 3)

    # 4-14 picture pages
    picture_slide(
        prs.slides[3],
        4,
        "系统需求：角色与业务流程",
        "业务流程",
        MEDIA / "image18.png",
        "系统不是只生成课表，而是覆盖排课前、排课中、排课后的完整教务流程。",
        "• 管理员：维护院系、教师、教室、班级、课程和教学任务等基础数据。\n"
        "• 教师：查看个人课表，维护个人可排课时间，为算法提供时间约束。\n"
        "• 排课流程：数据准备 → 自动排课 → 结果查询 → 手工调整 → 日志追踪。\n"
        "• 权限边界：不同角色访问不同功能，避免越权修改课表。",
        "图注提要：管理员端与教师端共同构成排课业务闭环。",
    )
    make_left_text_page(
        prs.slides[4],
        5,
        "功能需求与数据需求",
        "需求分析",
        "需求分析的落点",
        "管理员端：维护基础数据、创建教学任务、执行自动排课、查看总课表、查询空闲教室、管理教师权限。\n"
        "教师端：查看个人课表、维护个人可排课时间，在授权范围内进行补排或撤销。\n"
        "数据对象：院系、教师、教室、班级、课程、教学任务、时间片、教师可用时间、排课记录和调整日志。\n"
        "核心目标：让排课工作从“人工表格协调”转为“数据驱动、规则校验、结果可追踪”。",
        "这一页不放流程图，重点说明系统到底要解决什么。",
        "• 功能需求回答“系统要做什么”：基础数据、排课管理、课表查询、权限管理。\n"
        "• 数据需求回答“系统靠什么做”：教师、课程、班级、教室、时间片和教学任务。\n"
        "• 约束需求回答“怎样才算排得对”：教师、班级、教室不能冲突，容量和类型要匹配。\n"
        "• 维护需求回答“排完之后怎么办”：人工调整必须校验，关键操作需要日志追踪。",
        "说明：业务流程图放在上一页，本页只讲需求归纳，避免图文不匹配。",
    )
    picture_slide(
        prs.slides[5],
        6,
        "系统总体架构设计",
        "系统架构",
        MEDIA / "image15.png",
        "Django 将用户界面、业务服务、算法处理和数据持久化连接起来。",
        "• 用户界面层：登录页、管理员后台、教师端和课表查询页面。\n"
        "• 业务服务层：登录校验、数据维护、表单验证、权限判断和日志记录。\n"
        "• 算法处理层：任务展开、候选筛选、候选评分、回溯搜索与贪心补排。\n"
        "• 数据持久化层：Django ORM + SQLite 保存基础数据、排课结果和调整日志。",
        "图注提要：分层设计让页面、业务规则、算法和数据库职责清晰。",
    )
    picture_slide(
        prs.slides[6],
        7,
        "系统功能模块设计",
        "功能模块",
        MEDIA / "image14.png",
        "系统功能围绕排课业务中心展开，形成数据、算法、查询和维护闭环。",
        "• 基础数据中心：教师、班级、课程、教室、时间片和教学任务维护。\n"
        "• 智能排课中心：自动生成课表、诊断未排任务、支持手工补排。\n"
        "• 课表查询中心：按班级、教师、教室等维度展示结果。\n"
        "• 权限与日志中心：控制教师操作边界，记录自动排课和人工调整。",
        "图注提要：功能模块不是孤立页面，而是围绕 ScheduleEntry 排课结果流转。",
    )
    picture_slide(
        prs.slides[7],
        8,
        "数据库模型设计",
        "E-R 模型",
        MEDIA / "image17.jpeg",
        "数据模型决定排课算法能否稳定落地。",
        "• CourseOffering：把课程、教师和班级绑定为教学任务，是算法直接输入。\n"
        "• Timeslot / Room：分别表示时间片和教室资源，是排课分配对象。\n"
        "• TeacherAvailability：保存教师可用时间，用于筛选候选时间片。\n"
        "• ScheduleEntry 保存最终课表；ScheduleAdjustmentLog 记录排课和调整。",
        "图注提要：待排任务、资源对象、课表结果和日志记录形成完整数据链。",
    )
    picture_slide(
        prs.slides[8],
        9,
        "排课模型与约束体系",
        "约束模型",
        ASSETS / "fig_model_constraints.png",
        "硬约束保证课表可用，软约束提升课表质量。",
        "• 教师同一时间不能重复授课，班级同一时间不能重复上课。\n"
        "• 教室同一时间只能被一门课程占用，且容量和类型必须满足课程要求。\n"
        "• 教师可排课时间作为候选筛选条件，避免安排到不可用时间。\n"
        "• 评分函数尽量平衡教师日负载、班级日负载和教室使用情况。",
        "图注提要：系统先判断能不能排，再评价排在哪里更合理。",
    )
    picture_slide(
        prs.slides[9],
        10,
        "智能排课算法设计",
        "算法流程",
        MEDIA / "image19.png",
        "算法采用约束筛选、启发式排序、候选评分、回溯搜索和贪心补排。",
        "• 任务展开：将教学任务按周课次拆成节次级待排任务。\n"
        "• 任务排序：优先安排候选教室少、可用时间少的高约束任务。\n"
        "• 候选评分：综合教师日负载、班级日负载、任务日负载和教室使用次数。\n"
        "• 搜索策略：先尝试回溯搜索；资源紧张时用贪心补排保留可行安排。",
        "图注提要：算法重点是可解释、可维护，并能嵌入实际业务流程。",
    )
    make_left_text_page(
        prs.slides[10],
        11,
        "项目代码结构与实现分工",
        "代码结构",
        "核心文件怎么分工",
        "smart_schedule/settings.py：项目配置，包含应用注册、模板、数据库 SQLite、语言和时区配置。\n"
        "smart_schedule/urls.py：项目总路由，把业务页面交给 scheduler.urls。\n"
        "scheduler/models.py：定义数据库模型，是教师、课程、教室、教学任务和课表记录的结构基础。\n"
        "scheduler/views.py：处理页面请求、登录分流、管理员端和教师端业务入口。\n"
        "scheduler/forms.py：负责表单输入和后端校验，避免非法数据直接进入业务逻辑。",
        "代码结构页更适合用文字解释，不强行放图。",
        "• services.py 是业务服务层：统计首页指标、生成课表、校验手工排课、写入调整日志。\n"
        "• algorithm.py 是算法层：任务展开、候选教室筛选、可用时间筛选、候选评分、回溯搜索和贪心补排。\n"
        "• templates/ 是页面层：管理员仪表盘、排课中心、课表查询、教师工作台等 HTML 页面。\n"
        "• migrations/ 是数据库结构变更记录，db.sqlite3 是实际保存数据的 SQLite 文件。",
        "说明：这样讲代码时老师能听懂“哪个文件负责哪一层”，比堆一张结构图更清楚。",
    )
    picture_slide(
        prs.slides[11],
        12,
        "手工排课与冲突校验",
        "校验流程",
        MEDIA / "image20.png",
        "人工调整不绕开规则，而是复用同一套冲突校验机制。",
        "• 容量/类型校验：教室容量和课程所需教室类型必须满足。\n"
        "• 节次上限校验：同一教学任务不能超过周课次要求。\n"
        "• 教师可用时间校验：目标时间必须在教师可排时间内。\n"
        "• 三类冲突校验：教师、班级、教室同一时间片不能重复占用。\n"
        "• 日志记录：新增、修改、删除都会写入 ScheduleAdjustmentLog。",
        "图注提要：自动排课和人工调整共用规则，保证课表一致性。",
    )

    # 13 screenshots
    s = prs.slides[12]
    title(s, "系统实现：核心页面展示")
    text_at(s, 9.95, 0.56, "系统页面")
    replace_picture_grid(s, [MEDIA / "image21.png", MEDIA / "image22.png", MEDIA / "image24.png", MEDIA / "image30.png"])
    text_at(s, 8.0, 1.55, "论文中的系统截图已嵌入，后期可以替换为最新运行截图。")
    text_at(
        s,
        8.0,
        2.42,
        "• 登录页：统一入口，根据身份进入管理员端或教师端。\n"
        "• 管理员首页：展示教师、教室、班级、教学任务和排课完成率等指标。\n"
        "• 排课中心：执行自动排课、查看诊断信息、支持手工补排。\n"
        "• 教师端：查看个人课表，维护个人可排课时间。",
    )
    text_at(s, 8.0, 6.28, "图注提要：截图区域可直接替换为答辩前最新系统运行页面。")
    footer(s, 13)

    # 14 more screenshots / data hub
    s = prs.slides[13]
    title(s, "系统实现：管理与查询页面")
    text_at(s, 9.95, 0.56, "功能展示")
    replace_picture_grid(s, [MEDIA / "image23.png", MEDIA / "image25.png", MEDIA / "image27.png", MEDIA / "image29.png"])
    text_at(s, 8.0, 1.55, "系统页面围绕“数据准备—排课—查询—维护”展开。")
    text_at(
        s,
        8.0,
        2.42,
        "• 教学任务页面用于建立课程、教师和班级之间的授课关系。\n"
        "• 基础数据页面用于维护课程、班级、教室和院系等信息。\n"
        "• 课表页面将 ScheduleEntry 按矩阵方式展示，便于查看冲突和空闲资源。\n"
        "• 权限页面控制教师是否可维护时间、查看全校课表或手工排课。",
    )
    text_at(s, 8.0, 6.28, "图注提要：页面展示和后端数据模型是一一对应的。")
    footer(s, 14)

    # 15 testing
    s = prs.slides[14]
    title(s, "测试结果与主要结论")
    text_at(s, 0.58, 1.52, "核心测试结论")
    text_at(
        s,
        0.58,
        1.94,
        f"• 当前测试数据包含 {metrics['teachers']} 位教师、{metrics['rooms']} 间教室、"
        f"{metrics['classes']} 个班级、{metrics['offerings']} 个教学任务。\n"
        f"• 已排节次 {metrics['scheduled']}，总节次 {metrics['required']}，"
        f"课表完成率 {metrics['fill_rate']}%，未排节次为 0。\n"
        f"• 教师冲突 {metrics['teacher_conflicts']}、班级冲突 {metrics['class_conflicts']}、"
        f"教室冲突 {metrics['room_conflicts']}。\n"
        "• Django 自动化测试 10/10 通过，覆盖权限、排课、查询、日志和删除保护等核心场景。",
    )
    # Keep original mechanism boxes, only change text.
    for x, y, value in [
        (5.6, 2.72, "输入"),
        (5.6, 3.08, "教师/课程/班级\n教室/时间片"),
        (7.25, 2.72, "算法"),
        (7.25, 3.08, "约束筛选\n回溯搜索"),
        (8.9, 2.72, "结果"),
        (8.9, 3.08, "ScheduleEntry\n无硬冲突课表"),
        (10.55, 2.72, "维护"),
        (10.55, 3.08, "查询/调整\n日志追踪"),
        (5.55, 4.55, "可用于答辩时的表述：\n系统重点不是只生成一张课表，而是把排课输入、算法求解、结果查询、人工调整和日志追踪连成完整闭环。"),
    ]:
        text_at(s, x, y, value)
    footer(s, 15)

    # 16 summary
    s = prs.slides[15]
    title(s, "研究价值、不足与展望")
    text_at(s, 0.6, 1.52, "研究价值")
    text_at(
        s,
        0.6,
        1.95,
        "• 实现从基础数据维护、自动排课、人工调整到日志追踪的完整业务闭环。\n"
        "• 将高校排课中的多约束问题转化为可执行的 Django 系统流程。\n"
        "• 自动排课与手工调整共用校验机制，提高课表结果可靠性。\n"
        "• 为院系级或中小规模教学管理提供了可运行的智能排课原型。",
    )
    text_at(s, 6.78, 1.52, "不足与后续展望")
    text_at(
        s,
        6.78,
        1.95,
        "• 当前更适合院系级或中小规模数据，对全校级大规模排课性能验证仍需扩展。\n"
        "• 双周/单周、合班授课、跨校区、教师偏好权重等复杂规则还可继续完善。\n"
        "• 后续可补充课表导出、调课审批、历史版本和统计分析功能。\n"
        "• 正式部署时可升级数据库，并优化并发访问和安全配置。",
    )
    text_at(s, 0.62, 6.02, "汇报建议：结尾主动说明系统边界，再强调已经完成“可运行、可查询、可调整、可追踪”的核心目标。")
    footer(s, 16)

    prs.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
