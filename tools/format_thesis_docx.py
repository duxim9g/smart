# -*- coding: utf-8 -*-
from __future__ import annotations

import re
import shutil
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph


DESKTOP = Path(r"C:\Users\Duxim\Desktop")
SOURCE = next(DESKTOP.glob("*论文初稿*45页版*.docx"))
OUTPUT = DESKTOP / "金冉冉论文终稿-格式整改版.docx"


def ptext(p: Paragraph) -> str:
    return p.text.replace("\u200b", "").strip()


def has_drawing(p: Paragraph) -> bool:
    return bool(p._element.xpath(".//w:drawing"))


def set_run_fonts(run, ascii_font: str, east_font: str, size_pt: float, bold=None, italic=None):
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.rFonts
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_font)


def set_paragraph_runs_fonts(paragraph: Paragraph, ascii_font: str, east_font: str, size_pt: float, bold=None):
    if not paragraph.runs:
        paragraph.add_run("")
    for run in paragraph.runs:
        set_run_fonts(run, ascii_font, east_font, size_pt, bold=bold)


def set_paragraph_layout(
    paragraph: Paragraph,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    first_indent: float = 0,
    left_indent: float = 0,
    right_indent: float = 0,
    line_spacing=1.5,
    before: float = 0,
    after: float = 0,
):
    pf = paragraph.paragraph_format
    pf.alignment = align
    pf.first_line_indent = Pt(first_indent)
    pf.left_indent = Pt(left_indent)
    pf.right_indent = Pt(right_indent)
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = line_spacing
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)


def clear_paragraph(paragraph: Paragraph):
    p = paragraph._element
    for child in list(p):
        p.remove(child)


def rebuild_label_paragraph(
    paragraph: Paragraph,
    label: str,
    body: str,
    label_ascii: str,
    label_east: str,
    body_ascii: str,
    body_east: str,
    size_pt: float,
):
    clear_paragraph(paragraph)
    run1 = paragraph.add_run(label)
    set_run_fonts(run1, label_ascii, label_east, size_pt, bold=True)
    run2 = paragraph.add_run(body)
    set_run_fonts(run2, body_ascii, body_east, size_pt, bold=False)


def delete_paragraph(paragraph: Paragraph):
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def insert_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


def set_table_borders_none(table: Table):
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
        element.set(qn("w:val"), "nil")


def insert_table_after(paragraph: Paragraph, rows: int, cols: int) -> Table:
    doc = paragraph._parent.part.document
    table = doc.add_table(rows=rows, cols=cols)
    paragraph._p.addnext(table._tbl)
    return table


def insert_equation_table_after(paragraph: Paragraph, equation: str, number: int):
    table = insert_table_after(paragraph, 1, 3)
    set_table_borders_none(table)
    table.autofit = False
    table.columns[0].width = Cm(2)
    table.columns[1].width = Cm(11)
    table.columns[2].width = Cm(2)

    table.cell(0, 0).text = ""
    eq_para = table.cell(0, 1).paragraphs[0]
    eq_para.add_run(equation)
    set_paragraph_runs_fonts(eq_para, "Cambria Math", "Cambria Math", 12)
    set_paragraph_layout(eq_para, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)

    num_para = table.cell(0, 2).paragraphs[0]
    num_para.add_run(f"（{number}）")
    set_paragraph_runs_fonts(num_para, "Times New Roman", "宋体", 12)
    set_paragraph_layout(num_para, align=WD_ALIGN_PARAGRAPH.RIGHT, first_indent=0, line_spacing=1.0)
    return table


def collapse_paragraphs(doc: Document, start_token: str, end_token: str, new_text: str, start_from: int = 0):
    start_idx = find_para_index(doc, start_token, start=start_from)
    end_idx = find_para_index(doc, end_token, start=start_idx)
    doc.paragraphs[start_idx].text = new_text
    for idx in range(end_idx, start_idx, -1):
        delete_paragraph(doc.paragraphs[idx])


def find_para(doc: Document, token: str, start: int = 0) -> Paragraph:
    for p in doc.paragraphs[start:]:
        if token in ptext(p):
            return p
    raise ValueError(f"Paragraph containing {token!r} not found")


def find_para_index(doc: Document, token: str, start: int = 0) -> int:
    for i, p in enumerate(doc.paragraphs[start:], start=start):
        if token in ptext(p):
            return i
    raise ValueError(f"Paragraph containing {token!r} not found")


def find_heading_index(doc: Document, token: str, level: str = "Heading", start: int = 0) -> int:
    for i, p in enumerate(doc.paragraphs[start:], start=start):
        if ptext(p) == token and p.style.name.startswith(level):
            return i
    raise ValueError(f"Heading {token!r} not found")


def replace_formula_block(doc: Document, start_token: str, end_token: str, equation: str, number: int):
    start_idx = find_para_index(doc, start_token)
    start_p = doc.paragraphs[start_idx]
    end_p = find_para(doc, end_token, start_idx + 1)
    to_remove = []
    cur = start_p._element.getnext()
    while cur is not None and cur is not end_p._element:
        to_remove.append(cur)
        cur = cur.getnext()
    insert_equation_table_after(start_p, equation, number)
    for el in to_remove:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def replace_all_text(doc: Document, mapping: list[tuple[str, str]]):
    for p in doc.paragraphs:
        if has_drawing(p):
            continue
        text = p.text
        new_text = text
        for old, new in mapping:
            new_text = new_text.replace(old, new)
        if new_text != text:
            p.text = new_text
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    text = p.text
                    new_text = text
                    for old, new in mapping:
                        new_text = new_text.replace(old, new)
                    if new_text != text:
                        p.text = new_text


def rebuild_chapter8(doc: Document):
    body_start = find_heading_index(doc, "1绪论")
    h8_idx = find_heading_index(doc, "8总结", start=body_start)
    h8 = doc.paragraphs[h8_idx]
    ref = doc.paragraphs[find_heading_index(doc, "参考文献", start=h8_idx + 1)]
    h8.text = "8总结与展望"
    # delete between h8 and ref
    cur = h8._element.getnext()
    while cur is not None and cur is not ref._element:
        nxt = cur.getnext()
        cur.getparent().remove(cur)
        cur = nxt

    p = h8
    blocks = [
        "8.1研究总结",
        "本文围绕大学教学排课这一实际问题，完成了《基于 Django 的大学智能排课算法与系统开发》的分析、设计、实现与测试工作。针对传统人工排课效率低、冲突检查不及时、资源分配不直观以及后续调整缺少统一记录等问题，本文结合高校排课业务特点，设计并实现了一套面向院系级教学管理场景的智能排课系统。系统采用 Django 框架进行开发，在统一数据模型基础上实现了基础数据维护、教学任务管理、自动排课、手工排课、课表查询、空闲教室查询、权限管理和操作日志记录等功能，较完整地覆盖了排课业务从输入到生成再到维护的主要环节。",
        "在算法方面，本文并未简单套用复杂智能优化算法，而是结合系统实际规模和业务规则，采用了约束筛选、启发式排序、候选评分、回溯搜索和贪心补排相结合的排课策略。该策略以教学任务为核心，以时间片和教室为分配对象，在保证教师、班级、教室和课程需求等硬约束成立的基础上，通过评分函数兼顾教师日负载、班级日负载、教学任务分布和教室使用均衡性。测试结果表明，当前系统已排节次为 31，总节次为 31，课表完成率达到 100.0%，未排节次为 0，教室利用率为 11.1%。这一结果说明，本文所实现的系统能够在当前院系级数据规模下生成完整且无明显硬冲突的课表，并支持后续人工调整与结果维护，基本达到了课题预期目标。",
        "总体来看，本文完成的不仅是一个排课算法实验，而是一套能够运行、能够管理、能够查询并能够调整的大学智能排课系统。通过本课题的研究与实现，可以验证 Python 与 Django 技术栈在教育管理类系统开发中的适用性，也表明基于启发式搜索思想构建排课系统具有较好的工程可行性和应用价值。",
        "8.2后续展望",
        "虽然本文已经完成了大学智能排课系统的基本设计与实现，并在当前测试数据条件下取得了较好的运行效果，但从更大规模和更复杂教学场景来看，系统仍有进一步完善和扩展的空间。后续可以在现有约束筛选、回溯搜索和贪心补排的基础上，引入更多细粒度约束，例如单双周安排、课程连续性、教师偏好权重和合班授课规则，并结合更复杂的优化算法进一步提升课表质量。",
        "在系统功能方面，后续还可以继续扩展课表导出、调课审批、历史版本比对、统计报表分析等功能，并根据实际部署需要逐步考虑前后端分离、数据库迁移和多用户并发访问等问题。通过不断完善算法、功能和部署方案，该系统有望从毕业设计原型进一步发展为面向更真实教学管理场景的智能排课平台。",
    ]
    for text in blocks:
        p = insert_paragraph_after(p, text)
        if text in {"8.1研究总结", "8.2后续展望"}:
            p.style = "Heading 2"


def style_document(doc: Document):
    paras = doc.paragraphs
    body_start_idx = find_heading_index(doc, "1绪论")
    ref_idx = find_heading_index(doc, "参考文献")
    ack_idx = next(i for i, p in enumerate(paras) if "致" in ptext(p) and "谢" in ptext(p) and i > ref_idx)
    toc_title_idx = next(i for i, p in enumerate(paras) if ptext(p) == "目录")

    # explicit headings around abstract
    title_cn_idx = next(i for i, p in enumerate(paras) if ptext(p) == "基于Django的大学智能排课算法与系统开发")
    author_cn_idx = title_cn_idx + 1
    aff_cn_idx = title_cn_idx + 2
    title_en_idx = next(i for i, p in enumerate(paras) if ptext(p).startswith("Design and Development of a Django-Based"))
    author_en_idx = title_en_idx + 1
    aff_en_idx = title_en_idx + 2

    # TOC title
    paras[toc_title_idx].text = "目　　　录"

    for i, p in enumerate(paras):
        text = ptext(p)
        if not text:
            continue

        if has_drawing(p) and text == "/":
            for run in p.runs:
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.font.size = Pt(1)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue

        if i == title_cn_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "黑体", 16, bold=True)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if i == author_cn_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 14)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if i == aff_cn_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 10.5)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if text.startswith("摘要："):
            rebuild_label_paragraph(p, "摘要：", text[3:], "Times New Roman", "黑体", "Times New Roman", "楷体", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=0, line_spacing=1.5)
            continue
        if text.startswith("关键词："):
            rebuild_label_paragraph(p, "关键词：", text[4:], "Times New Roman", "黑体", "Times New Roman", "楷体", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=0, line_spacing=1.5)
            continue
        if i == title_en_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "Times New Roman", 16, bold=True)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if i == author_en_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "Times New Roman", 14)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if i == aff_en_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "Times New Roman", 10.5)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue
        if text.startswith("Abstract:"):
            rebuild_label_paragraph(p, "Abstract: ", text[len("Abstract:"):].lstrip(), "Times New Roman", "Times New Roman", "Times New Roman", "Times New Roman", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=0, line_spacing=1.5)
            continue
        if text.startswith("Keywords:"):
            rebuild_label_paragraph(p, "Key Words: ", text[len("Keywords:"):].lstrip(), "Times New Roman", "Times New Roman", "Times New Roman", "Times New Roman", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=0, line_spacing=1.5)
            continue

        if i == toc_title_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "黑体", 16, bold=True)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0, after=6)
            continue
        if toc_title_idx < i < body_start_idx:
            if re.match(r"^\d+[^.\d]", text) or text in {"参考文献", "致谢", "致　　　谢"}:
                set_paragraph_runs_fonts(p, "Times New Roman", "黑体", 14, bold=True)
                set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=0, left_indent=0, line_spacing=1.0)
            elif re.match(r"^\d+\.\d+", text):
                set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 12)
                set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=0, left_indent=24, line_spacing=1.0)
            else:
                set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 12)
                set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=0, line_spacing=1.0)
            continue

        if text in {"参考文献", "致 谢", "致谢", "致　　　谢"}:
            if "致" in text and "谢" in text:
                p.text = "致　　　谢"
                text = "致　　　谢"
                p.style = "Heading 1"
            east = "黑体"
            align = WD_ALIGN_PARAGRAPH.LEFT if text == "参考文献" else WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_runs_fonts(p, "Times New Roman", east, 14, bold=True)
            set_paragraph_layout(p, align=align, first_indent=0, line_spacing=1.5)
            continue

        if re.match(r"^\d+[^.\d]", text):
            set_paragraph_runs_fonts(p, "Times New Roman", "黑体", 14, bold=True)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=0, line_spacing=1.5)
            continue
        if re.match(r"^\d+\.\d+", text):
            # 三级及以下本稿没有单独拆分，先统一到二级标题规范
            east = "黑体" if text.count(".") == 1 else "宋体"
            set_paragraph_runs_fonts(p, "Times New Roman", east, 12, bold=(text.count(".") == 1))
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.LEFT, first_indent=0, line_spacing=1.5)
            continue
        if re.match(r"^(图|表|算法)\d+", text):
            set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 10.5)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)
            continue

        if ref_idx < i < ack_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=0, line_spacing=1.5)
            continue
        if i > ack_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "楷体", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=24, line_spacing=1.5)
            continue

        if i >= body_start_idx:
            set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 12)
            set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_indent=24, line_spacing=1.5)

    # tables
    for table in doc.tables:
        for r, row in enumerate(table.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    set_paragraph_runs_fonts(p, "Times New Roman", "宋体", 10.5, bold=(r == 0))
                    set_paragraph_layout(p, align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=0, line_spacing=1.0)


def main():
    shutil.copyfile(SOURCE, OUTPUT)
    doc = Document(str(OUTPUT))

    # chapter 8
    rebuild_chapter8(doc)

    # formula blocks -> display tables
    replace_formula_block(doc, "其候选取值域可表示为式（2-1）", "如式（2-1）所示", "D_i={(t,r)|t∈T, r∈R}", 1)
    replace_formula_block(doc, "理论上的组合数量可表示为式（2-2）", "如式（2-2）所示", "S=m^n", 2)
    replace_formula_block(doc, "在本文系统中，设开课任务集合为", "如式（5-1）所示", "T={(o_i,k)|o_i∈O, 1≤k≤s_i}", 3)
    replace_formula_block(doc, "的候选教室集合可表示为式（5-2）", "如式（5-2）所示", "R_i={r∈R|cap(r)≥size(c_i) ∧ type(r)=need(o_i)}", 4)
    replace_formula_block(doc, "可表示为式（5-3）", "式（5-3）表示", "S_i=A_i, A_i≠∅;  S_i=S, A_i=∅", 5)
    replace_formula_block(doc, "可表示为式（5-4）", "如式（5-4）所示", "slot∉B_T(t_i) ∧ slot∉B_C(c_i) ∧ slot∉B_R(r_i)", 6)
    replace_formula_block(doc, "设候选安排评分函数为式（5-5）", "如式（5-5）所示", "score=3L_T(day)+3L_C(day)+4L_O(day)+U_r", 7)
    replace_formula_block(doc, "则教室利用率可按式（7）计算", "如式（7）所示", "U=N_s/(N_room×N_slot)×100%", 8)

    # 清理公式周边被拆散的变量碎片
    collapse_paragraphs(
        doc,
        "如式（5-1）所示",
        "的周课次数量。通过这种方式，系统能够把原本按课程统计的开课需求转化为可逐项安排的排课对象，为后续搜索和分配提供基础。",
        "如式（3）所示，集合 T 中的每个元素表示一项需要被单独安排的排课子任务。其中，O 表示开课任务集合，s_i 表示任务 o_i 的周课次数量。通过这种方式，系统能够把原本按课程统计的开课需求转化为可逐项安排的排课对象，为后续搜索和分配提供基础。",
    )
    collapse_paragraphs(
        doc,
        "在教室分配阶段，并不是所有教室都可以作为某项任务的候选教室。系统需要同时考虑班级人数和课程对教室类型的要求。设全部教室集合为",
        "的候选教室集合可表示为式（5-2）。",
        "在教室分配阶段，并不是所有教室都可以作为某项任务的候选教室。系统需要同时考虑班级人数和课程对教室类型的要求。设全部教室集合为 R，班级 c_i 的人数为 size(c_i)，任务 o_i 所需教室类型为 need(o_i)，则任务 o_i 的候选教室集合可表示为式（4）。",
    )
    collapse_paragraphs(
        doc,
        "除教室条件外，教师可用时间也是排课中的重要约束。设全局时间片集合为",
        "可表示为式（5-3）。",
        "除教室条件外，教师可用时间也是排课中的重要约束。设全局时间片集合为 S，教师对应的可排时间集合为 A_i，则任务 o_i 的实际可选时间片集合 S_i 可表示为式（5）。",
    )
    collapse_paragraphs(
        doc,
        "在候选时间片和候选教室确定之后，系统还需要对教师、班级和教室的占用状态进行统一冲突校验。设",
        "无冲突条件可表示为式（5-4）。",
        "在候选时间片和候选教室确定之后，系统还需要对教师、班级和教室的占用状态进行统一冲突校验。设 slot 为待选时间片，t_i 为任务 o_i 的授课教师，c_i 为任务 o_i 对应班级，r_i 为候选教室，B_T(t_i)、B_C(c_i) 和 B_R(r_i) 分别表示教师、班级和教室当前已占用的时间片集合，则无冲突条件可表示为式（6）。",
    )
    collapse_paragraphs(
        doc,
        "如式（5-5）所示",
        "表示教室当前已被使用的次数。评分值越小，说明该候选方案越优先。该设计与当前 algorithm.py 中的评分实现保持一致，其中教师日负载权重为 3，班级日负载权重为 3，开课任务日负载权重为 4，教室使用次数权重为 1。",
        "如式（7）所示，L_T(day) 表示授课教师在某一天已安排的课程数量，L_C(day) 表示班级在该日已安排的课程数量，L_O(day) 表示当前教学任务在该日已安排的次数，U_r 表示教室当前已被使用的次数。评分值越小，说明该候选方案越优先。该设计与当前 algorithm.py 中的评分实现保持一致，其中教师日负载权重为 3，班级日负载权重为 3，开课任务日负载权重为 4，教室使用次数权重为 1。",
    )
    collapse_paragraphs(
        doc,
        "课表完成率反映系统对教学任务的覆盖程度",
        "则教室利用率可按式（7）计算：",
        "课表完成率反映系统对教学任务的覆盖程度，未排节次则直接表示仍需人工处理的任务数量。除此之外，教室利用率可以反映当前课表对空间资源的使用情况。设已排节次数为 N_s，教室数量为 N_room，时间片总数为 N_slot，则教室利用率可按式（8）计算：",
    )

    replacements = [
        ("图6-12", "图21"),
        ("图6-11", "图20"),
        ("图6-10", "图19"),
        ("图6-9", "图18"),
        ("图6-8", "图17"),
        ("图6-7", "图16"),
        ("图6-6", "图15"),
        ("图6-5", "图14"),
        ("图6-4", "图13"),
        ("图6-3", "图12"),
        ("图6-2", "图11"),
        ("图6-1", "图10"),
        ("图5-2", "图8"),
        ("图5-1", "图7"),
        ("图4-3", "图6"),
        ("图4-2", "图5"),
        ("图4-1", "图4"),
        ("图6 手工排课冲突校验流程图", "图9 手工排课冲突校验流程图"),
        ("图7 测试数据与排课指标图", "图22 测试数据与排课指标图"),
        ("5-1 排课模型与约束体系图", "图7 排课模型与约束体系图"),
        ("4-1 系统总体架构图", "图4 系统总体架构图"),
        ("表12", "表9"),
        ("表11", "表8"),
        ("式（2-1）", "式（1）"),
        ("式（2-2）", "式（2）"),
        ("式（5-1）", "式（3）"),
        ("式（5-2）", "式（4）"),
        ("式（5-3）", "式（5）"),
        ("式（5-4）", "式（6）"),
        ("式（5-5）", "式（7）"),
        ("当前演示数据包含7名教师、7间教室、5个班级、11门课程、14条教学任务和40个时间片，系统生成29条排课记录", "当前演示数据包含7名教师、7间教室、5个班级、11门课程、15条教学任务和40个时间片，系统生成31条排课记录"),
        ("The current test data contain 7 teachers, 7 rooms, 5 class groups, 11 courses, 14 course offerings and 40 time slots. The system generates 29 timetable entries", "The current test data contain 7 teachers, 7 rooms, 5 class groups, 11 courses, 15 course offerings and 40 time slots. The system generates 31 timetable entries"),
        ("当前系统已排节次为 29，总节次为 29", "当前系统已排节次为 31，总节次为 31"),
        ("实际使用 29 个，对应教室利用率为 10.4%", "实际使用 31 个，对应教室利用率为 11.1%"),
        ("教学任务数为 14，总节次和已排节次均为 29", "教学任务数为 15，总节次和已排节次均为 31"),
        ("图中同时给出了教室利用率 10.4%", "图中同时给出了教室利用率 11.1%"),
        ("operations.The", "operations. The"),
        ("Web开发", "Web 开发"),
        ("6.1 登录界面的实现", "6.1登录界面的实现"),
        ("6.2 管理员功能界面实现", "6.2管理员功能界面实现"),
        ("本论文中除引文和致　　　谢内容外", "本论文中除引文和致谢内容外"),
        ("。。", "。"),
    ]
    replace_all_text(doc, replacements)

    # 局部修正：避免全局替换误伤图7与式（7）的正文引用
    for p in doc.paragraphs:
        txt = ptext(p)
        if txt == "在本文系统中，设开课任务集合为":
            p.text = "在本文系统中，设开课任务集合为 O={o_1,o_2,...,o_n}，其中每个任务 o_i 对应一条具体教学任务记录。由于每项教学任务通常需要安排若干次课程，因此系统首先将其展开为节次级任务集合。若任务 o_i 每周需要安排 s_i 次课程，则节次级任务集合可表示为式（3）。"
        if txt.startswith("如图9所示，系统中的主要实体包括 Department"):
            p.text = txt.replace("如图9所示", "如图6所示")
        if txt.startswith("如图7所示，排课指标图直观展示"):
            p.text = txt.replace("如图7所示", "如图22所示")
        if txt.startswith("如图6所示，手工排课冲突校验流程主要围绕"):
            p.text = txt.replace("如图6所示", "如图9所示")
        if "教室利用率表示实际排入课表的节次数占理论可用教室时间单元总数的比例" in txt:
            p.text = txt.replace("如式（7）所示", "如式（8）所示")
    style_document(doc)
    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    main()
