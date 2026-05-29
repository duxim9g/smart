from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "smart_schedule.settings")

import django

django.setup()

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

from scheduler.models import CourseOffering, Room, ScheduleEntry, Teacher, Timeslot


OUTPUT_DIR = Path(r"D:\毕设\论文图")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def set_run_font(run, western: str = "Times New Roman", east_asia: str = "宋体", size: int = 12, bold: bool = False):
    run.font.name = western
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)
    run.font.size = Pt(size)
    run.font.bold = bold


def set_cell_text(cell, text: str, bold: bool = False, size: int = 11):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, east_asia="宋体", size=size, bold=bold)


def remove_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")


def get_metrics():
    scheduled = ScheduleEntry.objects.count()
    required = sum((o.required_sessions or o.course.weekly_sessions) for o in CourseOffering.objects.select_related("course"))
    teachers = Teacher.objects.count()
    rooms = Room.objects.count()
    offerings = CourseOffering.objects.count()
    slots = Timeslot.objects.count()
    completion = round((scheduled / required) * 100, 1) if required else 0.0
    utilization = round((scheduled / (rooms * slots)) * 100, 1) if rooms and slots else 0.0
    unscheduled = max(required - scheduled, 0)
    return {
        "scheduled": scheduled,
        "required": required,
        "teachers": teachers,
        "rooms": rooms,
        "offerings": offerings,
        "slots": slots,
        "completion": completion,
        "utilization": utilization,
        "unscheduled": unscheduled,
    }


def load_font(size: int, bold: bool = False):
    candidates = [
        Path(r"C:\Windows\Fonts\msyhbd.ttc" if bold else r"C:\Windows\Fonts\msyh.ttc"),
        Path(r"C:\Windows\Fonts\simhei.ttf"),
    ]
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def draw_rounded_rect(draw: ImageDraw.ImageDraw, xy, fill, outline, radius=12, width=2):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def draw_centered_text(draw: ImageDraw.ImageDraw, xy, text, font, fill):
    left, top, right, bottom = xy
    bbox = draw.multiline_textbbox((0, 0), text, font=font, align="center", spacing=4)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    x = left + (right - left - text_w) / 2
    y = top + (bottom - top - text_h) / 2
    draw.multiline_text((x, y), text, font=font, fill=fill, align="center", spacing=4)


def generate_chart(metrics: dict):
    width, height = 1400, 900
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    title_font = load_font(34, bold=True)
    axis_font = load_font(22, bold=False)
    label_font = load_font(24, bold=True)
    small_font = load_font(20, bold=False)
    card_title_font = load_font(24, bold=True)
    card_value_font = load_font(28, bold=True)

    draw.text((width / 2 - 180, 30), "测试数据与排课指标图", font=title_font, fill="#1f2d3d")

    chart_left = 90
    chart_bottom = 760
    chart_top = 180
    chart_right = 930
    draw.line((chart_left, chart_bottom, chart_right, chart_bottom), fill="#56697d", width=3)

    values = [
        ("总节次", metrics["required"]),
        ("已排节次", metrics["scheduled"]),
        ("教师数", metrics["teachers"]),
        ("教室数", metrics["rooms"]),
        ("教学任务", metrics["offerings"]),
    ]
    max_value = max(v for _, v in values) or 1
    bar_width = 90
    gap = 70
    start_x = chart_left + 60

    for idx, (name, value) in enumerate(values):
        x1 = start_x + idx * (bar_width + gap)
        x2 = x1 + bar_width
        bar_h = int((value / max_value) * (chart_bottom - chart_top - 40))
        y1 = chart_bottom - bar_h
        draw.rounded_rectangle((x1, y1, x2, chart_bottom), radius=8, fill="#5b97f0", outline="#4d81cb", width=2)
        value_text = str(value)
        vb = draw.textbbox((0, 0), value_text, font=label_font)
        vw = vb[2] - vb[0]
        draw.text((x1 + (bar_width - vw) / 2, y1 - 38), value_text, font=label_font, fill="#1f2d3d")
        draw_centered_text(draw, (x1 - 20, chart_bottom + 15, x2 + 20, chart_bottom + 80), name, axis_font, "#2f3e4f")

    # metric cards on right
    cards = [
        ((1020, 260, 1280, 350), "#dff4e7", "课表完成率", f"{metrics['completion']:.1f}%"),
        ((1020, 400, 1280, 490), "#fff0ba", "教室利用率", f"{metrics['utilization']:.1f}%"),
    ]
    for xy, fill, title, value in cards:
        draw_rounded_rect(draw, xy, fill=fill, outline="#7a8ca0", radius=10, width=2)
        draw_centered_text(draw, (xy[0], xy[1] + 8, xy[2], xy[1] + 42), title, card_title_font, "#243447")
        draw_centered_text(draw, (xy[0], xy[1] + 36, xy[2], xy[3]), value, card_value_font, "#243447")

    note = f"当前统计：已排节次 {metrics['scheduled']}，总节次 {metrics['required']}，未排节次 {metrics['unscheduled']}"
    draw.text((95, 820), note, font=small_font, fill="#52606d")

    output_path = OUTPUT_DIR / "图7-1_测试数据与排课指标图.png"
    img.save(output_path)
    return output_path


def add_caption(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, east_asia="宋体", size=12, bold=False)


def add_table_11(doc: Document):
    add_caption(doc, "表11 系统功能测试结果")
    rows = [
        ("序号", "测试项目", "测试内容", "预期结果", "测试结果"),
        ("1", "登录认证", "管理员与教师通过统一入口登录", "角色识别正确并跳转到对应页面", "通过"),
        ("2", "基础数据维护", "院系、教师、教室、班级、课程和教学任务增删改查", "数据保存成功，页面同步更新", "通过"),
        ("3", "自动排课", "执行自动排课并写入课表记录", "生成排课结果并记录系统日志", "通过"),
        ("4", "手工排课冲突校验", "重复占用时间片或教室时提交手工排课", "系统拦截冲突并提示原因", "通过"),
        ("5", "教师可用时间维护", "教师勾选并保存可排时间", "可用时间集合更新成功", "通过"),
        ("6", "课表查询", "按班级、教师、教室查询课表", "返回对应课表矩阵", "通过"),
        ("7", "空闲教室查询", "按时间片查询可用教室", "返回空闲教室列表", "通过"),
        ("8", "删除保护", "删除仍被依赖的数据对象", "系统阻止危险删除", "通过"),
        ("9", "权限控制", "教师无权限时尝试手工排课或查看完整课表", "系统拦截越权访问", "通过"),
    ]
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    remove_table_borders(table)
    for r_idx, row in enumerate(rows):
        for c_idx, value in enumerate(row):
            set_cell_text(table.cell(r_idx, c_idx), value, bold=(r_idx == 0), size=10 if r_idx else 11)
    doc.add_paragraph()


def add_table_12(doc: Document, metrics: dict):
    add_caption(doc, "表12 排课结果核心指标")
    rows = [
        ("指标", "数值", "说明"),
        ("已排节次", str(metrics["scheduled"]), "ScheduleEntry 记录数"),
        ("总节次", str(metrics["required"]), "教学任务要求节次"),
        ("课表完成率", f"{metrics['completion']:.1f}%", "已排节次除以总节次"),
        ("未排节次", str(metrics["unscheduled"]), "仍未安排节次"),
        ("教室利用率", f"{metrics['utilization']:.1f}%", "资源占用比例"),
    ]
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    remove_table_borders(table)
    for r_idx, row in enumerate(rows):
        for c_idx, value in enumerate(row):
            set_cell_text(table.cell(r_idx, c_idx), value, bold=(r_idx == 0), size=11)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = note.add_run(
        f"注：以上指标根据当前系统数据库统计生成，当前教师数为 {metrics['teachers']}，教室数为 {metrics['rooms']}，教学任务数为 {metrics['offerings']}。"
    )
    set_run_font(run, east_asia="宋体", size=10)


def generate_docx(metrics: dict):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.8)
    sec.left_margin = Inches(0.9)
    sec.right_margin = Inches(0.9)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("第7章 测试表格素材")
    set_run_font(run, east_asia="黑体", size=14, bold=True)

    intro = doc.add_paragraph()
    intro.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = intro.add_run("以下表格内容可直接复制到论文第7章中，再根据正文编号进行微调。")
    set_run_font(run, east_asia="宋体", size=11)

    add_table_11(doc)
    add_table_12(doc, metrics)

    output_path = OUTPUT_DIR / "第7章_测试结果表格.docx"
    doc.save(output_path)
    return output_path


def main():
    metrics = get_metrics()
    chart_path = generate_chart(metrics)
    docx_path = generate_docx(metrics)
    print(chart_path)
    print(docx_path)


if __name__ == "__main__":
    main()
