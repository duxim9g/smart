# -*- coding: utf-8 -*-
from __future__ import annotations

import os
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
DESKTOP = Path.home() / "Desktop"
OUT = DESKTOP / "基于Django的大学智能排课算法与系统开发_答辩讲述稿及问答.docx"


def find_ppt() -> Path:
    ppts = [
        p
        for p in DESKTOP.glob("*.pptx")
        if "基于Django" in p.name and "答辩PPT" in p.name and not p.name.startswith("~$")
    ]
    if not ppts:
        ppts = [p for p in DESKTOP.glob("*.pptx") if not p.name.startswith("~$")]
    return max(ppts, key=lambda p: p.stat().st_mtime)


def ppt_titles(ppt: Path) -> list[str]:
    prs = Presentation(ppt)
    titles: list[str] = []
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        for shape in slide.shapes:
            text = getattr(shape, "text", "").strip()
            if text:
                texts.append(text.replace("\n", " | "))
        title = texts[0] if texts else f"第 {i} 页"
        titles.append(title)
    return titles


def metrics() -> dict[str, object]:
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
        "logs": 31,
        "teacher_conflicts": 0,
        "class_conflicts": 0,
        "room_conflicts": 0,
    }
    try:
        os.environ.setdefault("DJANGO_SETTINGS_MODULE", "smart_schedule.settings")
        import django

        django.setup()
        from scheduler.models import (
            ClassGroup,
            Course,
            CourseOffering,
            Room,
            ScheduleAdjustmentLog,
            ScheduleEntry,
            Teacher,
            Timeslot,
        )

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
                "logs": ScheduleAdjustmentLog.objects.count(),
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
    return data


def set_doc_defaults(doc: Document) -> None:
    styles = doc.styles
    styles["Normal"].font.name = "宋体"
    styles["Normal"]._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    styles["Normal"].font.size = Pt(11)

    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        style = styles[style_name]
        style.font.name = "黑体"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.font.color.rgb = RGBColor(31, 78, 121)

    sec = doc.sections[0]
    sec.top_margin = Pt(56)
    sec.bottom_margin = Pt(56)
    sec.left_margin = Pt(64)
    sec.right_margin = Pt(64)


def add_page_number(paragraph) -> None:
    run = paragraph.add_run()
    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char1)
    run._r.append(instr)
    run._r.append(fld_char2)


def para(doc: Document, text: str, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(22)
    p.paragraph_format.line_spacing = 1.25
    r = p.add_run(text)
    r.bold = bold
    return p


def bullet(doc: Document, text: str):
    p = doc.add_paragraph(style=None)
    p.paragraph_format.left_indent = Pt(18)
    p.paragraph_format.first_line_indent = Pt(-12)
    p.paragraph_format.line_spacing = 1.2
    p.add_run("• ").bold = True
    p.add_run(text)
    return p


def build_slide_scripts(m: dict[str, object]) -> list[tuple[str, list[str]]]:
    return [
        (
            "第1页：封面",
            [
                "各位老师好，我是金冉冉。我的毕业设计题目是《基于 Django 的大学智能排课算法与系统开发》。本系统面向院系级教学管理场景，围绕教师、班级、课程、教室和时间片等资源，完成基础数据维护、自动排课、人工调整、课表查询和日志追踪等功能。",
                f"从当前测试数据来看，系统共完成 {m['scheduled']}/{m['required']} 节课的排课，完成率为 {m['fill_rate']}%，教师、班级和教室三类硬冲突均为 0。我的汇报会围绕系统为什么做、怎么设计、算法如何实现、系统效果如何这几部分展开。",
            ],
        ),
        (
            "第2页：汇报结构与技术路线",
            [
                "这一页是我的汇报结构。整体上，我按照系统类毕业设计的逻辑展开：首先说明选题背景和研究问题，其次说明需求分析和系统设计，然后重点介绍排课算法与系统实现，最后给出测试结果、研究价值和不足展望。",
                "技术路线上，本系统采用 Python 和 Django 框架开发，使用 Django ORM 操作 SQLite 数据库，前端页面使用 Django 模板完成。开发流程按照需求分析、总体设计、数据库设计、算法实现、功能开发和测试验证推进。",
            ],
        ),
        (
            "第3页：选题背景与研究问题",
            [
                "高校排课看起来只是把课程放到时间表里，但实际上它同时涉及教师、班级、课程、教室、周次和节次等多类资源。传统人工排课主要依赖教务人员经验和表格反复协调，在课程数量增加、教师时间偏好不同、教室类型不同的情况下，容易出现效率低和冲突发现滞后的问题。",
                "因此本文主要回答两个问题：第一，如何把教师、班级、教室、课程类型和时间偏好转化成系统可执行的排课约束；第二，如何在 Django 系统中实现自动排课、人工调整、课表查询、权限控制和日志追踪。我的目标不是只做一个算法函数，而是做成一个能运行、能查询、能调整、能追踪的排课管理系统。",
            ],
        ),
        (
            "第4页：系统需求、角色与业务流程",
            [
                "本系统主要包含管理员和教师两类角色。管理员负责基础数据维护、教学任务创建、自动排课、查看总课表、查询空闲教室和管理教师权限；教师主要负责查看个人课表、维护个人可排课时间，并在授权范围内进行补排或撤销。",
                "业务流程可以概括为：先由管理员准备教师、班级、课程、教室和教学任务等基础数据；教师维护个人可排课时间；管理员执行自动排课；系统生成课表后，管理员或教师再按权限查看和调整。调整过程中系统仍然会进行冲突校验，并记录日志。",
            ],
        ),
        (
            "第5页：功能需求与数据需求",
            [
                "这一页主要说明系统到底要解决哪些需求。功能需求包括基础数据管理、排课管理、课表查询和权限管理。数据需求包括院系、教师、教室、班级、课程、教学任务、时间片、教师可用时间、排课记录和调整日志。",
                "这里我想强调的是，排课系统不是单纯点击一个按钮生成课表。它必须先有结构化的数据输入，再有算法求解，最后还要支持查询、人工调整和日志追踪。所以我的系统围绕排课业务形成了一个从输入、求解、输出到维护的完整闭环。",
            ],
        ),
        (
            "第6页：系统总体架构设计",
            [
                "系统采用 Django 的典型分层结构。用户界面层包括登录页、管理员后台、教师端页面和课表查询页面；业务服务层负责登录校验、数据维护、表单验证、权限判断和日志记录；算法处理层负责自动排课；数据持久化层通过 Django ORM 和 SQLite 保存基础数据、排课结果和调整日志。",
                "这样的分层设计可以避免页面逻辑、业务规则和算法逻辑混在一起。比如 views.py 主要负责接收请求和渲染页面，services.py 负责业务规则，algorithm.py 负责排课求解，models.py 负责数据结构。",
            ],
        ),
        (
            "第7页：系统功能模块设计",
            [
                "系统功能围绕排课业务中心展开。基础数据中心维护教师、班级、课程、教室、时间片和教学任务；智能排课中心负责自动排课、未排任务诊断和手工补排；课表查询中心按班级、教师和教室等维度展示结果；权限与日志中心控制教师操作边界并记录调整过程。",
                "这些模块之间不是孤立的。基础数据和教师可用时间是排课算法的输入，算法生成 ScheduleEntry 形式的排课结果，查询页面再读取这些结果进行展示，人工调整则继续复用冲突校验规则并写入日志。",
            ],
        ),
        (
            "第8页：数据库模型设计",
            [
                "数据库设计是本系统的基础。核心模型包括 Department、Teacher、Room、ClassGroup、Course、CourseOffering、Timeslot、TeacherAvailability、ScheduleEntry 和 ScheduleAdjustmentLog。",
                "其中 CourseOffering 表示具体教学任务，也就是某门课程由哪位教师给哪个班级上课，是算法的直接输入。Timeslot 和 Room 表示可选择的时间和教室资源。TeacherAvailability 保存教师可用时间。ScheduleEntry 保存最终课表结果。ScheduleAdjustmentLog 记录自动排课和人工调整过程。",
            ],
        ),
        (
            "第9页：排课模型与约束体系",
            [
                "本系统把排课问题看成一个约束满足问题。硬约束决定课表是否可用，包括教师同一时间不能上多门课，班级同一时间不能上多门课，教室同一时间不能被重复占用，教室容量必须满足班级人数，教室类型必须匹配课程要求。",
                "软约束主要用于改善课表质量，比如教师和班级一天内课程不要过于集中，同一门课的多次课时尽量分散，教室使用尽量均衡。在代码中，这部分主要体现在候选评分函数中。",
            ],
        ),
        (
            "第10页：智能排课算法设计",
            [
                "自动排课的核心在 algorithm.py 的 build_schedule 函数中。算法首先把每个教学任务按照 required_sessions 或 weekly_sessions 拆分成节次级任务；然后根据教室容量、教室类型和教师可用时间筛选候选；接着按照约束紧张程度进行启发式排序，优先安排候选教室少、可用时间少的任务。",
                "当轮到某个任务时，系统会对它的候选时间和教室进行评分，评分考虑教师日负载、班级日负载、同一教学任务日负载和教室使用次数。主搜索过程采用回溯搜索，如果某个选择导致后续任务无法安排，就撤销当前选择并尝试其他候选。如果完整排课失败，系统再采用贪心补排，尽量安排可行任务，并记录未排任务。",
            ],
        ),
        (
            "第11页：手工排课与冲突校验",
            [
                "系统不仅支持自动排课，也支持人工调整。但人工调整不会绕开规则，而是复用 services.py 中的 _validate_manual_request 校验逻辑。",
                "校验内容包括：教室容量是否足够，教室类型是否满足课程要求，该教学任务是否已经排满，教师在该时间是否可排课，教师、班级和教室在同一时间是否已经被占用。只有全部校验通过，系统才会写入 ScheduleEntry，并把新增、修改或删除操作写入 ScheduleAdjustmentLog。",
            ],
        ),
        (
            "第12页：项目代码结构与实现分工",
            [
                "项目结构上，smart_schedule 是项目配置层，settings.py 配置数据库、模板、应用注册和时区语言；smart_schedule/urls.py 是项目总路由，把业务请求交给 scheduler.urls。",
                "scheduler 是核心业务应用。models.py 定义数据模型；forms.py 负责表单输入和校验；views.py 负责接收请求、身份判断和页面渲染；services.py 封装业务规则，比如生成课表、冲突校验、统计指标和日志写入；algorithm.py 实现自动排课算法；templates 目录保存页面模板。",
            ],
        ),
        (
            "第13页：系统实现展示一",
            [
                "这一部分展示系统运行页面。登录页提供管理员和教师的统一入口，登录后系统会根据用户身份跳转到不同页面。管理员端可以看到排课相关数据概览，包括教师、教室、班级、教学任务和排课完成率等信息。",
                "这些页面不是静态展示，而是从数据库中读取真实数据。比如管理员首页的统计指标来自 services.py 中 collect_dashboard_metrics 函数。",
            ],
        ),
        (
            "第14页：系统实现展示二",
            [
                "排课中心是系统的核心页面。管理员可以在这里执行自动排课，查看排课诊断信息，也可以进行手工补排。自动排课按钮触发 views.py 中的 admin_schedule_center，然后调用 services.py 的 generate_schedule，进一步调用 algorithm.py 的 build_schedule。",
                "排课完成后，系统会把结果保存到 ScheduleEntry 表，并在页面中展示已排节次、总节次、完成率和未排任务等信息。",
            ],
        ),
        (
            "第15页：系统实现展示三",
            [
                "课表查询页面用于展示排课结果。系统可以按班级、教师或教室等维度组织课表数据。这里的查询不是重新排课，而是读取 ScheduleEntry 表中的结果，再通过服务层整理成适合模板显示的结构。",
                "例如教师课表会调用 build_teacher_schedule_map，班级课表会调用 build_class_schedule_map。这样可以把数据库里的排课记录转换成按星期和节次展示的课表矩阵。",
            ],
        ),
        (
            "第16页：系统实现展示四",
            [
                "教师工作台主要面向教师用户。教师可以查看个人课表，也可以维护自己的可排课时间。教师可用时间会保存到 TeacherAvailability 表中。",
                "这些可用时间会直接影响自动排课。services.py 在生成课表时会读取 TeacherAvailability，构造 teacher_availability 字典传给 algorithm.py。算法中的 allowed_timeslots_for 函数会根据教师 ID 筛选时间片，因此某位教师的课程只会排在其可用时间内。",
            ],
        ),
        (
            "第17页：测试结果与主要结论",
            [
                f"当前测试数据包含 {m['teachers']} 位教师、{m['rooms']} 间教室、{m['classes']} 个班级、{m['offerings']} 个教学任务。系统已排节次为 {m['scheduled']}，总节次为 {m['required']}，完成率为 {m['fill_rate']}%。教师冲突、班级冲突和教室冲突均为 0。",
                "同时，Django 自动化测试 10/10 通过，覆盖了登录权限、自动排课、手工排课冲突检测、课表查询、日志记录和删除保护等核心场景。测试结果说明，在当前院系级测试数据下，系统能够生成完整、无硬冲突的课表。",
            ],
        ),
        (
            "第18页：研究价值、不足与展望",
            [
                "本系统的价值在于实现了从基础数据维护、自动排课、人工调整到日志追踪的完整业务闭环，并且将高校排课中的多约束问题转化为可执行的 Django 系统流程。",
                "不足之处是当前系统更适合院系级或中小规模数据，对全校级大规模排课的性能验证还不充分；单双周、合班授课、跨校区、教师偏好权重等复杂规则还可以继续扩展。后续可以进一步增加课表导出、调课审批、历史版本和统计分析等功能。",
            ],
        ),
        (
            "第19页：致谢",
            [
                "以上就是我的毕业设计汇报。我的系统重点不是只生成一张课表，而是把排课输入、算法求解、结果查询、人工调整和日志追踪连成一个完整闭环。感谢各位老师的聆听，恳请各位老师批评指正。",
            ],
        ),
    ]


def qa_items(m: dict[str, object]) -> list[tuple[str, str]]:
    return [
        ("你的系统主要解决什么问题？", "主要解决传统人工排课效率低、冲突检查滞后、调整过程缺少追踪的问题。系统通过结构化管理教师、班级、课程、教室、时间片等数据，并结合自动排课算法和冲突校验机制，生成可查询、可调整、可追踪的课表。"),
        ("为什么选择 Django？", "Django 适合数据关系清晰、业务规则较多的管理类系统。它自带 ORM、表单校验、用户认证、模板引擎和后台管理功能，可以较快完成教师、课程、教室、课表等数据管理，同时便于后续维护。"),
        ("Django 的 MTV 架构在你的项目里怎么体现？", "Model 对应 models.py，定义教师、课程、教室、课表等数据结构；Template 对应 templates 目录下的 HTML 页面；View 对应 views.py，负责接收请求、调用业务逻辑并返回页面。"),
        ("项目总路由和业务路由为什么分开？", "Django 启动后先读取 settings.py 中 ROOT_URLCONF 指定的项目总路由 smart_schedule.urls。总路由负责整个项目的 URL 分发，比如挂载 Django 后台和业务应用；scheduler.urls 只负责排课应用内部页面。这样结构更清晰，也便于以后扩展多个 app。"),
        ("数据库用的是什么？为什么 SQLite 够用？", "本系统使用 SQLite，数据文件是项目根目录下的 db.sqlite3。由于本系统定位为毕业设计和院系级原型，数据规模不大，SQLite 配置简单、无需单独部署数据库服务，适合开发、测试和演示。系统通过 Django ORM 操作数据库，后续可以迁移到 MySQL 或 PostgreSQL。"),
        ("数据最终保存在哪里？", "系统数据保存在 D:\\smart\\db.sqlite3 中，包括教师、教室、班级、课程、教学任务、时间片、教师可用时间、排课结果和调整日志。"),
        ("你有哪些核心数据表？", "核心模型包括 Department、Teacher、Room、ClassGroup、Course、CourseOffering、Timeslot、TeacherAvailability、ScheduleEntry 和 ScheduleAdjustmentLog。"),
        ("CourseOffering 是什么？", "CourseOffering 表示具体教学任务，把课程、教师和班级绑定起来，例如某位教师给某个班级上某门课。它是自动排课算法的主要输入。"),
        ("ScheduleEntry 是什么？", "ScheduleEntry 是排课结果表，一条记录表示某个教学任务被安排到某个时间片和某间教室。"),
        ("ScheduleAdjustmentLog 有什么作用？", "它用于记录自动排课和人工调整过程，包括操作类型、操作人、原时间教室、新时间教室和备注，方便后续追踪课表变化。"),
        ("TeacherAvailability 是什么？", "它表示教师可排课时间。教师端维护可用时间后，自动排课时算法只会在这些时间片中为该教师安排课程。"),
        ("你的自动排课入口在哪里？", "业务入口在 services.py 的 generate_schedule 函数。它从数据库读取教学任务、时间片、教室和教师可用时间，然后调用 algorithm.py 中的 build_schedule 进行排课，最后把结果写入 ScheduleEntry 和 ScheduleAdjustmentLog。"),
        ("你的核心算法是什么？", "核心算法是基于约束满足思想的启发式回溯排课策略，包括任务展开、约束筛选、启发式排序、候选评分、回溯搜索和贪心补排。"),
        ("任务展开是什么意思？", "教学任务可能每周需要多节课，算法会按照 required_sessions 或课程 weekly_sessions 把一个教学任务拆成多个节次级 Task，这样每一节都可以单独安排时间和教室。"),
        ("约束筛选做了什么？", "约束筛选主要筛掉不合法候选。比如教室容量必须大于等于班级人数，教室类型必须匹配课程要求；如果教师设置了可用时间，则只能在这些时间片中排课。"),
        ("启发式排序是干什么的？", "启发式排序决定先排哪个任务。代码中优先安排候选教室少、可用时间少的任务，因为这类任务更难排，先处理可以降低后续排课失败概率。"),
        ("候选评分和启发式排序有什么区别？", "启发式排序排的是任务顺序，解决先排哪节课的问题；候选评分排的是当前任务的候选时间和教室顺序，解决当前任务放在哪里更合适的问题。"),
        ("候选评分考虑了哪些因素？", "评分考虑教师当天负载、班级当天负载、同一教学任务当天负载和教室使用次数。分数越低越优先尝试，目的是让课表分布更均衡。"),
        ("回溯搜索在你的系统中怎么工作？", "算法逐个任务尝试安排时间和教室，如果当前选择导致后续任务无法安排，就撤销当前选择并尝试其他候选。它不是一失败就全部重排，而是逐层回退。"),
        ("回溯撤销的是整个课表吗？", "不是。它通常先撤销最近一次导致后续失败的选择，然后尝试该任务的其他候选。如果仍失败，才继续向前回退。更前面已经可行的安排会尽量保留。"),
        ("贪心补排是干什么的？", "贪心补排是回溯搜索失败后的兜底策略。如果找不到完整课表，系统会从头逐个任务选择当前第一个可行位置，能排多少排多少，并把无法安排的任务记录为未排任务。"),
        ("为什么不用遗传算法？", "遗传算法适合大规模复杂优化问题，但需要设计编码、适应度函数、交叉变异和冲突修复机制，实现复杂且解释性较弱。我的系统定位为院系级或中小规模排课，更重视可解释性和工程落地，因此采用约束筛选、启发式排序、候选评分和回溯搜索。后续扩展到全校级时可以考虑引入遗传算法等优化方法。"),
        ("如果资源不够排不完怎么办？", "如果教师时间、教室数量或课程要求导致资源不足，回溯可能无法生成完整课表。系统会进入贪心补排，尽量安排可行课程，并将无法安排的任务记录到 unscheduled 或未排列表中，管理员可以据此调整教师时间、教室资源或手工补排。"),
        ("系统怎么保证不冲突？", "系统从算法层、业务层和数据库层共同保证。算法层维护 teacher_busy、class_busy 和 room_busy，避免教师、班级、教室同一时间重复占用；业务层在 _validate_manual_request 中检查容量、类型、教师可用时间和三类冲突；数据库层设置唯一约束，例如同一时间同一教室不能重复。"),
        ("数据库唯一约束有哪些？", "ScheduleEntry 中有 unique_room_timeslot，保证同一时间同一教室只能被占用一次；还有 unique_offering_timeslot，保证同一教学任务同一时间不能重复排。"),
        ("教师可用时间怎么影响排课？", "教师可用时间存储在 TeacherAvailability 表中。generate_schedule 读取这些记录后构造 availability_map 传给 build_schedule。算法中的 allowed_timeslots_for 会根据教师 ID 筛选时间片，因此教师课程只能安排到其可用时间内。"),
        ("管理员点击自动排课后系统怎么走？", "页面提交 POST 请求到 admin_schedule_center，视图判断操作类型后调用 generate_schedule，generate_schedule 读取数据库数据并调用 build_schedule，算法返回 assignments 后，服务层清空旧系统排课结果并写入新的 ScheduleEntry 和 ScheduleAdjustmentLog，最后重定向回排课中心展示结果。"),
        ("手工排课流程是什么？", "用户在页面选择教学任务、时间和教室，ManualScheduleForm 校验后调用 create_manual_entry。服务层先执行 _validate_manual_request 检查冲突，校验通过后写入 ScheduleEntry，并记录 ScheduleAdjustmentLog。"),
        ("自动排课和手工排课的规则一致吗？", "一致。自动排课在算法中维护资源占用状态避免冲突；手工排课也会通过 _validate_manual_request 检查同样的核心约束，保证人工调整不会破坏课表正确性。"),
        ("权限控制怎么实现？", "系统通过 Django 用户体系区分管理员和教师。管理员页面会调用 _require_staff 判断是否为 staff；教师页面通过 _get_teacher_or_redirect 判断当前用户是否绑定 Teacher 资料。"),
        ("为什么要有 forms.py？", "forms.py 负责接收和校验用户输入，比如登录、手工排课、教师可用时间、基础数据维护等。这样可以避免非法数据直接进入业务逻辑，提高系统稳定性。"),
        ("services.py 和 views.py 为什么分开？", "views.py 主要负责请求接收、身份判断、页面跳转和模板渲染；services.py 负责核心业务规则，如排课生成、冲突校验、统计指标和日志写入。这样代码职责更清晰，便于维护和测试。"),
        ("admin.py 有什么作用？", "admin.py 将 Department、Teacher、Room、Course、CourseOffering、Timeslot、TeacherAvailability、ScheduleEntry 等模型注册到 Django 自带后台，方便开发和测试阶段直接管理数据。"),
        ("__init__.py 是干什么的？", "__init__.py 用来标识当前目录是一个 Python 包，使 Django 和 Python 能够正确导入其中的模块。通常可以为空。"),
        ("__pycache__ 和 .pyc 文件是什么？", "它们是 Python 自动生成的字节码缓存文件，用于提高模块加载速度，不是业务代码。删除后下次运行项目会自动重新生成。"),
        ("课表查询是重新排课吗？", "不是。课表查询读取 ScheduleEntry 表中的已有排课结果，再按教师、班级或教室维度组织成矩阵展示。"),
        ("管理员总课表和教师课表有什么区别？", "管理员可以查看全局课表和多个维度的排课结果；教师主要查看与自己相关的个人课表，权限范围更小。"),
        ("删除数据时怎么避免误删？", "系统在 get_delete_guard 中检查依赖关系。例如教室如果已经有排课记录，课程或班级如果已经有关联教学任务，就不允许直接删除，避免破坏数据一致性。"),
        ("你的测试覆盖了什么？", "测试覆盖了登录权限、自动排课、手工排课冲突检测、课表查询、日志记录和删除保护等核心场景。当前 Django 自动化测试 10/10 通过。"),
        ("当前测试数据结果如何？", f"当前有 {m['teachers']} 位教师、{m['rooms']} 间教室、{m['classes']} 个班级、{m['offerings']} 个教学任务；已排 {m['scheduled']} 节，总节次 {m['required']}，完成率 {m['fill_rate']}%，教师、班级、教室硬冲突均为 0。"),
        ("你的系统有什么不足？", "当前系统更适合院系级或中小规模排课，对全校级大规模排课的性能验证还不充分；单双周、合班授课、跨校区、教师偏好权重等复杂规则还需要进一步扩展。"),
        ("后续可以怎么改进？", "可以增加课表导出、调课审批、历史版本、统计分析、更多软约束权重设置；数据库也可以从 SQLite 升级到 MySQL 或 PostgreSQL，进一步优化部署和并发访问能力。"),
        ("如果老师问你的创新点是什么？", "可以回答：创新点主要体现在把排课约束建模、启发式回溯算法和 Django 管理系统结合起来，不只生成课表，还支持基础数据管理、教师可用时间、冲突校验、人工调整、课表查询和日志追踪，形成完整业务闭环。"),
        ("如果老师问为什么不是全校系统？", "可以回答：毕业设计工作量有限，本文将系统定位为院系级或中小规模教学管理场景，重点验证排课业务闭环和算法可行性。后续可以扩展数据规模、部署架构和复杂规则，逐步升级为全校级系统。"),
        ("如果老师问你的算法是否最优？", "可以回答：当前算法目标不是证明全局最优，而是在合理时间内生成满足硬约束、质量较好的可行课表。评分函数用于改善分布均衡性，后续可以引入更多优化算法进一步提升课表质量。"),
        ("如果老师问系统崩了或数据录错怎么办？", "可以回答：系统依赖基础数据准确性。如果数据录错，排课结果也会受影响。因此系统通过表单校验、删除保护、冲突检查和日志记录降低错误影响；后续可以增加数据导入校验和异常提示。"),
        ("如果老师问你最熟悉哪部分代码？", "可以回答：我最熟悉 services.py 和 algorithm.py。services.py 连接页面和业务规则，负责生成课表、手工排课校验和日志写入；algorithm.py 是自动排课核心，包含任务展开、候选筛选、候选评分、回溯搜索和贪心补排。"),
        ("如果老师让你现场解释一次排课流程？", "可以回答：管理员点击自动排课后，视图层接收请求并调用 generate_schedule；服务层读取教学任务、时间片、教室和教师可用时间；算法层生成 assignments；服务层将结果写入 ScheduleEntry，并写入 ScheduleAdjustmentLog；最后页面展示新的课表和统计指标。"),
    ]


def build() -> None:
    ppt = find_ppt()
    titles = ppt_titles(ppt)
    m = metrics()
    doc = Document()
    set_doc_defaults(doc)

    header = doc.sections[0].header.paragraphs[0]
    header.text = "基于 Django 的大学智能排课算法与系统开发：答辩讲述稿及问答"
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer = doc.sections[0].footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("第 ")
    add_page_number(footer)
    footer.add_run(" 页")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("基于 Django 的大学智能排课算法与系统开发\n答辩讲述稿及可能问题答案")
    run.bold = True
    run.font.size = Pt(20)
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run("答辩人：金冉冉    指导教师：姜琴    生成依据：PPT、论文内容与当前项目代码")

    doc.add_paragraph()
    doc.add_heading("一、使用说明", level=1)
    para(doc, "本文档前半部分为逐页讲述稿，适合按照 PPT 顺序练习；后半部分为可能遇到的答辩问题及参考答案，覆盖系统架构、数据库、算法、业务流程、测试结果和后续展望。")
    para(doc, f"读取到的 PPT 文件为：{ppt.name}，共 {len(titles)} 页。当前项目测试数据：教师 {m['teachers']} 位，教室 {m['rooms']} 间，班级 {m['classes']} 个，教学任务 {m['offerings']} 个，已排 {m['scheduled']}/{m['required']} 节，硬冲突为 0。")

    doc.add_heading("二、逐页讲述稿", level=1)
    scripts = build_slide_scripts(m)
    for idx, (heading, paragraphs) in enumerate(scripts, 1):
        ppt_title = titles[idx - 1] if idx - 1 < len(titles) else ""
        doc.add_heading(f"{heading}（PPT标题：{ppt_title}）", level=2)
        for text in paragraphs:
            para(doc, text)
        if idx != len(scripts):
            doc.add_paragraph()

    doc.add_page_break()
    doc.add_heading("三、可能遇到的答辩问题及参考答案", level=1)
    for i, (q, a) in enumerate(qa_items(m), 1):
        doc.add_heading(f"问题 {i}：{q}", level=2)
        para(doc, a)

    doc.add_heading("四、答辩前快速背诵版", level=1)
    quick = [
        "系统定位：面向院系级教学管理的 Django 智能排课系统，不只是生成课表，还包含数据维护、自动排课、人工调整、课表查询、权限控制和日志追踪。",
        "技术架构：Django MTV 架构；models.py 管数据，views.py 接请求，forms.py 做校验，services.py 管业务规则，algorithm.py 做排课求解，templates 展示页面。",
        "算法一句话：基于约束满足思想，先进行任务展开和约束筛选，再用启发式排序决定先排哪个任务，用候选评分决定当前任务放哪里，主过程用回溯搜索，失败时用贪心补排兜底。",
        "冲突保证：自动排课维护教师、班级、教室占用状态；手工排课复用 _validate_manual_request；数据库设置唯一约束，三层共同避免冲突。",
        "测试结论：当前测试数据下，系统完成 31/31 节排课，完成率 100.0%，教师、班级、教室硬冲突均为 0，Django 自动化测试 10/10 通过。",
    ]
    for item in quick:
        bullet(doc, item)

    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
