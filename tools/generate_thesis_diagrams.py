from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


OUT_DIR = Path(r"D:\毕设\论文图")
OUT_DIR.mkdir(parents=True, exist_ok=True)


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = []
    if bold:
        candidates += [
            r"C:\Windows\Fonts\msyhbd.ttc",
            r"C:\Windows\Fonts\simhei.ttf",
        ]
    candidates += [
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simsun.ttc",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size=size)
    return ImageFont.load_default()


BORDER = "#3E526A"
TEXT = "#1F2933"
MUTED = "#6B7280"
BG = "white"
AXIS = "#9099A5"
BAR = "#56799D"

TITLE_FONT = load_font(64, bold=True)
SUBTITLE_FONT = load_font(38, bold=True)
BODY_FONT = load_font(30, bold=False)
SMALL_FONT = load_font(24, bold=False)
TINY_FONT = load_font(20, bold=False)


def text_bbox(draw: ImageDraw.ImageDraw, text: str, font) -> tuple[int, int]:
    if not text:
        return 0, 0
    box = draw.multiline_textbbox((0, 0), text, font=font, spacing=6, align="center")
    return box[2] - box[0], box[3] - box[1]


def wrap_text(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> str:
    if "\n" in text:
        return "\n".join(wrap_text(draw, part, font, max_width) for part in text.split("\n"))
    if not text:
        return ""
    if text_bbox(draw, text, font)[0] <= max_width:
        return text
    lines: list[str] = []
    current = ""
    for ch in text:
        candidate = current + ch
        if current and text_bbox(draw, candidate, font)[0] > max_width:
            lines.append(current)
            current = ch
        else:
            current = candidate
    if current:
        lines.append(current)
    return "\n".join(lines)


def draw_center_text(draw: ImageDraw.ImageDraw, box, text: str, font, fill=TEXT, max_width_pad: int = 28):
    x1, y1, x2, y2 = box
    wrapped = wrap_text(draw, text, font, max(40, (x2 - x1) - max_width_pad))
    w, h = text_bbox(draw, wrapped, font)
    draw.multiline_text(
        ((x1 + x2 - w) / 2, (y1 + y2 - h) / 2),
        wrapped,
        font=font,
        fill=fill,
        spacing=6,
        align="center",
    )


def best_fit_font(draw: ImageDraw.ImageDraw, text: str, box_w: int, box_h: int, bold: bool = False, max_size: int = 52, min_size: int = 18):
    for size in range(max_size, min_size - 1, -2):
        font = load_font(size, bold=bold)
        wrapped = wrap_text(draw, text, font, max(40, box_w - 28))
        w, h = text_bbox(draw, wrapped, font)
        if w <= box_w - 18 and h <= box_h - 16:
            return font
    return load_font(min_size, bold=bold)


def rounded_box_fit(draw: ImageDraw.ImageDraw, box, text: str, bold: bool = False, radius: int = 22, width: int = 3, max_size: int = 52):
    draw.rounded_rectangle(box, radius=radius, outline=BORDER, fill=BG, width=width)
    x1, y1, x2, y2 = box
    font = best_fit_font(draw, text, x2 - x1, y2 - y1, bold=bold, max_size=max_size)
    draw_center_text(draw, box, text, font)


def rounded_box(draw: ImageDraw.ImageDraw, box, text: str, font=BODY_FONT, radius: int = 22, width: int = 3):
    draw.rounded_rectangle(box, radius=radius, outline=BORDER, fill=BG, width=width)
    max_size = getattr(font, "size", 30)
    fit_font = best_fit_font(draw, text, box[2] - box[0], box[3] - box[1], bold=False, max_size=max_size, min_size=18)
    draw_center_text(draw, box, text, fit_font)


def plain_box(draw: ImageDraw.ImageDraw, box, text: str, font=BODY_FONT, width: int = 3):
    draw.rectangle(box, outline=BORDER, fill=BG, width=width)
    draw_center_text(draw, box, text, font)


def dashed_line(draw: ImageDraw.ImageDraw, start, end, dash=18, gap=12, fill=BORDER, width=2):
    x1, y1 = start
    x2, y2 = end
    total = math.hypot(x2 - x1, y2 - y1)
    if total == 0:
        return
    dx = (x2 - x1) / total
    dy = (y2 - y1) / total
    progress = 0.0
    while progress < total:
        seg = min(dash, total - progress)
        sx = x1 + dx * progress
        sy = y1 + dy * progress
        ex = x1 + dx * (progress + seg)
        ey = y1 + dy * (progress + seg)
        draw.line((sx, sy, ex, ey), fill=fill, width=width)
        progress += dash + gap


def arrow_head(draw: ImageDraw.ImageDraw, tip, tail, fill=BORDER, size=14):
    tx, ty = tip
    sx, sy = tail
    angle = math.atan2(ty - sy, tx - sx)
    a1 = angle + math.pi * 0.84
    a2 = angle - math.pi * 0.84
    p1 = (tx + size * math.cos(a1), ty + size * math.sin(a1))
    p2 = (tx + size * math.cos(a2), ty + size * math.sin(a2))
    draw.polygon([tip, p1, p2], fill=fill)


def poly_arrow(draw: ImageDraw.ImageDraw, points: list[tuple[int, int]], fill=BORDER, width: int = 3):
    for p1, p2 in zip(points, points[1:-1]):
        draw.line((p1, p2), fill=fill, width=width)
    if len(points) >= 2:
        draw.line((points[-2], points[-1]), fill=fill, width=width)
        arrow_head(draw, points[-1], points[-2], fill=fill, size=max(10, width * 4))


def diamond(draw: ImageDraw.ImageDraw, cx: int, cy: int, w: int, h: int, text: str, font=BODY_FONT, width: int = 3):
    pts = [(cx, cy - h // 2), (cx + w // 2, cy), (cx, cy + h // 2), (cx - w // 2, cy)]
    draw.polygon(pts, outline=BORDER, fill=BG, width=width)
    draw_center_text(draw, (cx - w // 2 + 12, cy - h // 2 + 8, cx + w // 2 - 12, cy + h // 2 - 8), text, font)


def note_box(draw: ImageDraw.ImageDraw, box, title: str, lines: list[str]):
    x1, y1, x2, y2 = box
    title_h = 56
    draw.rounded_rectangle(box, radius=18, outline=AXIS, fill=BG, width=2)
    draw.line((x1, y1 + title_h, x2, y1 + title_h), fill=AXIS, width=2)
    title_font = best_fit_font(draw, title, (x2 - x1) - 24, title_h - 14, bold=True, max_size=36, min_size=22)
    draw_center_text(draw, (x1 + 8, y1 + 6, x2 - 8, y1 + title_h - 8), title, title_font, fill=TEXT)
    body = "\n".join(lines)
    body_box = (x1 + 18, y1 + title_h + 14, x2 - 18, y2 - 16)
    body_font = best_fit_font(
        draw,
        body,
        body_box[2] - body_box[0],
        body_box[3] - body_box[1],
        bold=False,
        max_size=34,
        min_size=18,
    )
    wrapped = wrap_text(draw, body, body_font, body_box[2] - body_box[0])
    w, h = text_bbox(draw, wrapped, body_font)
    draw.multiline_text(
        (body_box[0], (body_box[1] + body_box[3] - h) / 2),
        wrapped,
        font=body_font,
        fill=MUTED,
        spacing=8,
        align="left",
    )


def draw_title(draw: ImageDraw.ImageDraw, size, text: str):
    w, _ = text_bbox(draw, text, TITLE_FONT)
    draw.text(((size[0] - w) / 2, 22), text, font=TITLE_FONT, fill=TEXT)


def draw_subtitle(draw: ImageDraw.ImageDraw, x: int, y: int, text: str):
    draw.text((x, y), text, font=SUBTITLE_FONT, fill=TEXT)


def save(img: Image.Image, filename: str):
    path = OUT_DIR / filename
    img.save(path, dpi=(300, 300))
    return path


def fig_31_architecture():
    size = (2800, 1800)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    title_font = load_font(62, bold=True)
    title_w, _ = text_bbox(draw, "大学智能排课系统总体架构", title_font)
    draw.text(((size[0] - title_w) / 2, 26), "大学智能排课系统总体架构", font=title_font, fill=TEXT)

    role_font = load_font(62, bold=True)
    layer_font = load_font(46, bold=True)

    rounded_box(draw, (420, 140, 980, 290), "管理员", font=role_font)
    rounded_box(draw, (1820, 140, 2380, 290), "教师", font=role_font)

    bands = [
        ("用户界面层", ["登录界面", "管理后台", "教师工作台", "课表查询界面"], 360),
        ("业务服务层", ["身份认证", "基础数据维护", "教学任务管理", "排课与查询服务"], 700),
        ("算法处理层", ["任务展开", "候选筛选", "评分排序", "回溯搜索与冲突检测"], 1040),
        ("数据持久化层", ["Teacher / Course / ClassGroup", "Room / Timeslot / CourseOffering", "TeacherAvailability / ScheduleEntry / Log"], 1380),
    ]
    for title, modules, top in bands:
        plain_box(draw, (180, top, 2620, top + 230), "")
        draw.text((245, top + 22), title, font=layer_font, fill=TEXT)
        content_left = 300
        content_right = 2500
        gap = 46 if len(modules) == 4 else 56
        width = int((content_right - content_left - gap * (len(modules) - 1)) / len(modules))
        x = content_left
        mod_top = top + 98
        for i, module in enumerate(modules):
            rounded_box_fit(
                draw,
                (x + i * (width + gap), mod_top, x + i * (width + gap) + width, mod_top + 96),
                module,
                max_size=46 if len(modules) == 4 else 40,
            )

    poly_arrow(draw, [(700, 290), (700, 360)], width=4)
    poly_arrow(draw, [(2100, 290), (2100, 360)], width=4)
    for y in [590, 930, 1270]:
        poly_arrow(draw, [(1400, y), (1400, y + 100)], width=4)
    return save(img, "图3.1_系统总体架构图.png")


def fig_32_business_flow():
    size = (2600, 3900)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "核心业务流程")
    hdr_font = load_font(68, bold=True)

    box_w = 720
    box_h = 170
    left_x1, left_x2 = 180, 180 + box_w
    right_x1, right_x2 = 1700, 1700 + box_w

    admin_boxes = [
        (left_x1, 320, left_x2, 320 + box_h, "登录并进入管理端"),
        (left_x1, 620, left_x2, 620 + box_h, "维护院系、教师、班级、课程和教室"),
        (left_x1, 920, left_x2, 920 + box_h, "创建教学任务"),
    ]
    teacher_boxes = [
        (right_x1, 420, right_x2, 420 + box_h, "登录并进入教师端"),
        (right_x1, 760, right_x2, 760 + box_h, "维护个人可排时间"),
    ]
    for box in admin_boxes:
        rounded_box_fit(draw, box[:4], box[4], max_size=54)
    for box in teacher_boxes:
        rounded_box_fit(draw, box[:4], box[4], max_size=54)

    poly_arrow(draw, [((left_x1 + left_x2) // 2, admin_boxes[0][3]), ((left_x1 + left_x2) // 2, admin_boxes[1][1])], width=5)
    poly_arrow(draw, [((left_x1 + left_x2) // 2, admin_boxes[1][3]), ((left_x1 + left_x2) // 2, admin_boxes[2][1])], width=5)
    poly_arrow(draw, [((right_x1 + right_x2) // 2, teacher_boxes[0][3]), ((right_x1 + right_x2) // 2, teacher_boxes[1][1])], width=5)

    sys_box1 = (430, 1380, 2170, 1380 + box_h)
    sys_box2 = (430, 1720, 2170, 1720 + box_h)
    sys_box3 = (430, 2060, 2170, 2060 + box_h)
    save_box = (430, 3060, 2170, 3060 + box_h)
    manual_box = (180, 2720, 980, 2720 + box_h)
    out_admin = (260, 3420, 980, 3420 + 150)
    out_teacher = (1620, 3420, 2340, 3420 + 150)
    end_box = (1040, 3700, 1560, 3820)
    decision_cx = 1300
    decision_cy = 2570

    admin_title = "管理员"
    teacher_title = "教师"
    system_title = "系统"
    admin_tw = text_bbox(draw, admin_title, hdr_font)[0]
    teacher_tw = text_bbox(draw, teacher_title, hdr_font)[0]
    system_tw = text_bbox(draw, system_title, hdr_font)[0]
    draw.text((((left_x1 + left_x2) - admin_tw) / 2, 170), admin_title, font=hdr_font, fill=TEXT)
    draw.text((((right_x1 + right_x2) - teacher_tw) / 2, 170), teacher_title, font=hdr_font, fill=TEXT)
    draw.text((((sys_box1[0] + sys_box1[2]) - system_tw) / 2, 1240), system_title, font=hdr_font, fill=TEXT)

    rounded_box_fit(draw, sys_box1, "接收角色请求并保存基础输入", max_size=60)
    rounded_box_fit(draw, sys_box2, "读取任务、时间片、教室与可排时间", max_size=58)
    rounded_box_fit(draw, sys_box3, "执行自动排课并生成课表结果", max_size=58)
    diamond(draw, decision_cx, decision_cy, 900, 260, "是否需要人工调整", load_font(48, bold=False), width=4)
    rounded_box_fit(draw, manual_box, "手工排课 / 调整结果", max_size=54)
    rounded_box_fit(draw, save_box, "冲突校验、保存记录并写入日志", max_size=58)
    rounded_box_fit(draw, out_admin, "查看排课结果", max_size=52)
    rounded_box_fit(draw, out_teacher, "查看个人课表", max_size=52)
    rounded_box_fit(draw, end_box, "结束", max_size=56)

    admin_mid_x = (left_x1 + left_x2) // 2
    teacher_mid_x = (right_x1 + right_x2) // 2
    sys_mid_x = (sys_box1[0] + sys_box1[2]) // 2
    sys_top_y = sys_box1[1]

    poly_arrow(draw, [(admin_mid_x, admin_boxes[2][3]), (admin_mid_x, 1260), (980, 1260), (980, sys_top_y)], width=5)
    poly_arrow(draw, [(teacher_mid_x, teacher_boxes[1][3]), (teacher_mid_x, 1260), (1620, 1260), (1620, sys_top_y)], width=5)

    poly_arrow(draw, [(sys_mid_x, sys_box1[3]), (sys_mid_x, sys_box2[1])], width=5)
    poly_arrow(draw, [(sys_mid_x, sys_box2[3]), (sys_mid_x, sys_box3[1])], width=5)
    poly_arrow(draw, [(sys_mid_x, sys_box3[3]), (sys_mid_x, 2440)], width=5)

    yes_font = load_font(34, bold=False)
    draw.text((760, decision_cy - 26), "是", font=yes_font, fill=MUTED)
    draw.text((1760, decision_cy - 26), "否", font=yes_font, fill=MUTED)

    poly_arrow(draw, [(850, decision_cy), (850, manual_box[1])], width=5)
    poly_arrow(draw, [(1750, decision_cy), (1750, 2960), (sys_mid_x, 2960), (sys_mid_x, save_box[1])], width=5)
    poly_arrow(draw, [(manual_box[2], manual_box[1] + box_h // 2), (1180, manual_box[1] + box_h // 2), (1180, 2960), (sys_mid_x, 2960), (sys_mid_x, save_box[1])], width=5)

    poly_arrow(draw, [(sys_mid_x, save_box[3]), (sys_mid_x, 3340), ((out_admin[0] + out_admin[2]) // 2, 3340), ((out_admin[0] + out_admin[2]) // 2, out_admin[1])], width=5)
    poly_arrow(draw, [(sys_mid_x, save_box[3]), (sys_mid_x, 3340), ((out_teacher[0] + out_teacher[2]) // 2, 3340), ((out_teacher[0] + out_teacher[2]) // 2, out_teacher[1])], width=5)
    poly_arrow(draw, [((out_admin[0] + out_admin[2]) // 2, out_admin[3]), ((out_admin[0] + out_admin[2]) // 2, 3760), (1040, 3760)], width=5)
    poly_arrow(draw, [((out_teacher[0] + out_teacher[2]) // 2, out_teacher[3]), ((out_teacher[0] + out_teacher[2]) // 2, 3760), (1560, 3760)], width=5)
    return save(img, "图3.2_核心业务流程图.png")


def fig_33_module_tree():
    size = (3200, 1400)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "系统功能模块结构")

    root_box = (1220, 120, 1980, 250)
    rounded_box(draw, root_box, "大学智能排课系统", SUBTITLE_FONT)

    module_y = 560
    box_w = 440
    box_h = 120
    gap = 110
    top_nodes = [
        "基础数据中心",
        "智能排课中心",
        "课表查询中心",
        "权限与日志中心",
        "教师工作台",
    ]
    total_w = len(top_nodes) * box_w + (len(top_nodes) - 1) * gap
    start_x = (size[0] - total_w) // 2
    boxes = []
    for i, label in enumerate(top_nodes):
        x1 = start_x + i * (box_w + gap)
        x2 = x1 + box_w
        box = (x1, module_y, x2, module_y + box_h)
        boxes.append(box)
        rounded_box_fit(draw, box, label, max_size=42)

    root_x = (root_box[0] + root_box[2]) // 2
    trunk_y = 400
    poly_arrow(draw, [(root_x, root_box[3]), (root_x, trunk_y)], width=4)
    draw.line((boxes[0][0] + box_w // 2, trunk_y, boxes[-1][0] + box_w // 2, trunk_y), fill=BORDER, width=4)
    for box in boxes:
        bx = (box[0] + box[2]) // 2
        poly_arrow(draw, [(bx, trunk_y), (bx, box[1])], width=4)
    return save(img, "图3.3_系统功能模块结构图.png")


def fig_41_tech_architecture():
    size = (2600, 1460)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "系统总体架构（技术实现视角）")

    plain_box(draw, (150, 180, 2450, 1310), "")
    draw_subtitle(draw, 190, 205, "B/S 模式下的 Django 分层实现")

    layers = [
        ("表现层", ["登录页面", "管理端模板", "教师端模板", "课表展示"], 300),
        ("控制与服务层", ["views.py", "forms.py", "services.py"], 540),
        ("排课算法层", ["任务展开", "候选教室筛选", "教师可排时间过滤", "评分与回溯搜索", "贪心补排"], 780),
        ("模型与数据层", ["models.py", "Django ORM", "SQLite / MySQL 可迁移"], 1020),
    ]
    for title, items, top in layers:
        plain_box(draw, (250, top, 2350, top + 190), "")
        draw_subtitle(draw, 295, top + 20, title)
        gap = 34
        item_w = (2000 - gap * (len(items) - 1)) // len(items)
        x = 300
        for item in items:
            rounded_box_fit(draw, (x, top + 88, x + item_w, top + 156), item, max_size=42)
            x += item_w + gap

    for y in [490, 730, 970]:
        poly_arrow(draw, [(1300, y), (1300, y + 60)], width=4)
    return save(img, "图4.1_系统总体架构图.png")


def fig_42_module_flow():
    size = (2600, 3400)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "系统功能模块流程")

    box_w = 1120
    box_h = 170
    main_x1, main_x2 = 740, 1860
    root_box = (main_x1, 150, main_x2, 150 + box_h)
    role_box = (main_x1, 470, main_x2, 470 + box_h)
    data_box = (main_x1, 790, main_x2, 790 + box_h)
    task_box = (main_x1, 1110, main_x2, 1110 + box_h)
    auto_box = (main_x1, 1430, main_x2, 1430 + box_h)
    query_box = (main_x1, 2520, main_x2, 2520 + box_h)
    log_box = (main_x1, 2870, main_x2, 2870 + box_h)
    teacher_box = (1940, 1110, 2460, 1110 + box_h)
    manual_box = (160, 2170, 930, 2170 + box_h)
    decision_cx = 1300
    decision_cy = 1945
    end_box = (960, 3160, 1640, 3280)

    rounded_box_fit(draw, root_box, "用户登录并进入对应模块", max_size=56)
    rounded_box_fit(draw, role_box, "权限与角色控制", max_size=58)
    rounded_box_fit(draw, data_box, "基础数据管理\n院系 / 教师 / 班级 / 课程 / 教室 / 时间片", max_size=48)
    rounded_box_fit(draw, task_box, "教学任务管理", max_size=60)
    rounded_box_fit(draw, auto_box, "自动排课", max_size=60)
    rounded_box_fit(draw, teacher_box, "教师可用时间维护", max_size=50)
    diamond(draw, decision_cx, decision_cy, 920, 260, "结果是否满足排课需求", load_font(48, bold=False), width=4)
    rounded_box_fit(draw, manual_box, "手工排课与结果调整", max_size=52)
    rounded_box_fit(draw, query_box, "课表查询与空闲教室查询", max_size=54)
    rounded_box_fit(draw, log_box, "日志记录与结果归档", max_size=54)
    rounded_box_fit(draw, end_box, "结束", max_size=56)

    mid_x = (main_x1 + main_x2) // 2
    poly_arrow(draw, [(mid_x, root_box[3]), (mid_x, role_box[1])], width=5)
    poly_arrow(draw, [(mid_x, role_box[3]), (mid_x, data_box[1])], width=5)
    poly_arrow(draw, [(mid_x, data_box[3]), (mid_x, task_box[1])], width=5)
    poly_arrow(draw, [(mid_x, task_box[3]), (mid_x, auto_box[1])], width=5)
    poly_arrow(draw, [(mid_x, auto_box[3]), (mid_x, 1810)], width=5)
    poly_arrow(draw, [(mid_x, query_box[3]), (mid_x, log_box[1])], width=5)

    teacher_mid_y = (teacher_box[1] + teacher_box[3]) // 2
    poly_arrow(draw, [(teacher_box[0], teacher_mid_y), (1910, teacher_mid_y), (1910, auto_box[1] + box_h // 2), (main_x2, auto_box[1] + box_h // 2)], width=5)

    yes_font = load_font(34, bold=False)
    draw.text((770, decision_cy - 26), "否", font=yes_font, fill=MUTED)
    draw.text((1340, 2110), "是", font=yes_font, fill=MUTED)

    poly_arrow(draw, [(decision_cx - 460, decision_cy), (560, decision_cy), (560, manual_box[1])], width=5)
    poly_arrow(draw, [(560, manual_box[3]), (560, 2430), (mid_x, 2430), (mid_x, query_box[1])], width=5)
    poly_arrow(draw, [(decision_cx, decision_cy + 130), (decision_cx, query_box[1])], width=5)
    poly_arrow(draw, [(mid_x, log_box[3]), (mid_x, end_box[1])], width=5)
    return save(img, "图4.2_系统功能模块流程图.png")


def entity_box(draw: ImageDraw.ImageDraw, box, title: str, fields: list[str]):
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=20, outline=BORDER, fill=BG, width=3)
    title_h = 86
    draw.line((x1, y1 + title_h, x2, y1 + title_h), fill=BORDER, width=3)

    title_box = (x1 + 12, y1 + 10, x2 - 12, y1 + title_h - 10)
    title_font = best_fit_font(draw, title, (x2 - x1) - 24, title_h - 16, bold=True, max_size=42, min_size=24)
    draw_center_text(draw, title_box, title, title_font)

    field_text = "\n".join(fields)
    field_box = (x1 + 22, y1 + title_h + 18, x2 - 22, y2 - 18)
    field_font = best_fit_font(
        draw,
        field_text,
        field_box[2] - field_box[0],
        field_box[3] - field_box[1],
        bold=False,
        max_size=40,
        min_size=22,
    )
    wrapped = wrap_text(draw, field_text, field_font, field_box[2] - field_box[0])
    w, h = text_bbox(draw, wrapped, field_font)
    draw.multiline_text(
        (field_box[0], (field_box[1] + field_box[3] - h) / 2),
        wrapped,
        font=field_font,
        fill=MUTED,
        spacing=12,
        align="left",
    )


def fig_43_er():
    size = (3400, 2750)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "\u7cfb\u7edf E-R \u56fe")

    positions = {
        "Department": (1320, 150, 2080, 420),
        "Teacher": (180, 600, 940, 940),
        "Course": (1320, 600, 2080, 940),
        "ClassGroup": (2460, 600, 3220, 940),
        "TeacherAvailability": (160, 1140, 1040, 1420),
        "CourseOffering": (1260, 1120, 2140, 1500),
        "Room": (2420, 1140, 3300, 1420),
        "Timeslot": (900, 1780, 1660, 2060),
        "ScheduleEntry": (1860, 1780, 2680, 2060),
        "ScheduleAdjustmentLog": (1180, 2260, 2220, 2620),
    }
    entities = {
        "Department": ("\u9662\u7cfb\uff08Department\uff09", ["name"]),
        "Teacher": ("\u6559\u5e08\uff08Teacher\uff09", ["name", "user", "department", "permissions"]),
        "Course": ("\u8bfe\u7a0b\uff08Course\uff09", ["code", "name", "department", "required_room_type"]),
        "ClassGroup": ("\u73ed\u7ea7\uff08ClassGroup\uff09", ["name", "department", "size", "year"]),
        "TeacherAvailability": ("\u6559\u5e08\u53ef\u7528\u65f6\u95f4\uff08TeacherAvailability\uff09", ["teacher", "timeslot"]),
        "CourseOffering": ("\u6559\u5b66\u4efb\u52a1\uff08CourseOffering\uff09", ["course", "teacher", "class_group", "required_sessions"]),
        "Room": ("\u6559\u5ba4\uff08Room\uff09", ["name", "capacity", "room_type", "building"]),
        "Timeslot": ("\u65f6\u95f4\u7247\uff08Timeslot\uff09", ["day_of_week", "period"]),
        "ScheduleEntry": ("\u6392\u8bfe\u8bb0\u5f55\uff08ScheduleEntry\uff09", ["offering", "timeslot", "room"]),
        "ScheduleAdjustmentLog": ("\u8c03\u6574\u65e5\u5fd7\uff08ScheduleAdjustmentLog\uff09", ["action", "actor", "offering", "old/new timeslot", "old/new room"]),
    }
    for key, box in positions.items():
        title, fields = entities[key]
        entity_box(draw, box, title, fields)

    card_font = load_font(40, bold=True)
    rel_font = load_font(34, bold=False)

    def ct(box): return ((box[0] + box[2]) // 2, box[1])
    def cb(box): return ((box[0] + box[2]) // 2, box[3])
    def cl(box): return (box[0], (box[1] + box[3]) // 2)
    def cr(box): return (box[2], (box[1] + box[3]) // 2)
    def draw_path(points, start_card=None, end_card=None, start_pos=None, end_pos=None, rel=None, rel_pos=None):
        for a, b in zip(points, points[1:]):
            draw.line((a[0], a[1], b[0], b[1]), fill=BORDER, width=4)
        if start_card:
            draw.text(start_pos, start_card, font=card_font, fill=MUTED)
        if end_card:
            draw.text(end_pos, end_card, font=card_font, fill=MUTED)
        if rel:
            draw.text(rel_pos, rel, font=rel_font, fill=TEXT)

    dep = positions["Department"]
    teacher = positions["Teacher"]
    course = positions["Course"]
    group = positions["ClassGroup"]
    avail = positions["TeacherAvailability"]
    offering = positions["CourseOffering"]
    room = positions["Room"]
    timeslot = positions["Timeslot"]
    entry = positions["ScheduleEntry"]
    log = positions["ScheduleAdjustmentLog"]

    draw_path([cb(dep), (1700, 510), (560, 510), ct(teacher)], "1", "N", (1730, 430), (585, 560), "\u96b6\u5c5e", (1060, 470))
    draw_path([cb(dep), ct(course)], "1", "N", (1730, 430), (1730, 560), "\u96b6\u5c5e", (1775, 500))
    draw_path([cb(dep), (1700, 510), (2840, 510), ct(group)], "1", "N", (1730, 430), (2865, 560), "\u96b6\u5c5e", (2350, 470))

    draw_path([cr(teacher), (1140, 770), (1140, 1310), cl(offering)], "1", "N", (980, 720), (1210, 1260), "\u627f\u62c5", (1080, 1050))
    draw_path([cb(course), ct(offering)], "1", "N", (1700, 952), (1700, 1080), "\u5bf9\u5e94", (1745, 1020))
    draw_path([cl(group), (2300, 770), (2300, 1310), cr(offering)], "1", "N", (2380, 720), (2170, 1260), "\u9762\u5411", (2345, 1050))

    draw_path([cb(teacher), ct(avail)], "1", "N", (590, 952), (590, 1100), "\u7ef4\u62a4", (635, 1035))
    draw_path([ct(timeslot), (1280, 1600), (760, 1600), cb(avail)], "1", "N", (1300, 1730), (785, 1428), "\u7ea6\u675f", (980, 1545))

    draw_path([cb(offering), (1700, 1660), (2260, 1660), ct(entry)], "1", "N", (1730, 1525), (2290, 1740), "\u751f\u6210", (1980, 1615))
    draw_path([cr(timeslot), cl(entry)], "1", "N", (1675, 1915), (1810, 1915), "\u5173\u8054", (1715, 1868))
    draw_path([cb(room), (2860, 1540), (2860, 1920), cr(entry)], "1", "N", (2885, 1430), (2710, 1915), "\u4f7f\u7528", (2900, 1680))

    draw_path([cb(offering), ct(log)], "1", "N", (1730, 1525), (1730, 2200), "\u8bb0\u5f55", (1775, 1930))
    return save(img, "\u56fe4.3_\u7cfb\u7edfE-R\u56fe.png")


def fig_51_sequence():
    size = (3400, 2200)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "排课模型与约束体系时序图")

    lifelines = [
        ("管理员", 280),
        ("排课服务", 820),
        ("任务展开", 1290),
        ("约束筛选", 1760),
        ("候选评分", 2230),
        ("搜索求解", 2700),
        ("结果输出", 3140),
    ]

    for label, x in lifelines:
        rounded_box_fit(draw, (x - 155, 140, x + 155, 255), label, max_size=50)
        dashed_line(draw, (x, 255), (x, 1710), dash=20, gap=12, fill=AXIS, width=2)

    messages = [
        (280, 820, 390, "提交开课任务、时间片、教室\n和教师可排时间"),
        (820, 1290, 540, "按 required_sessions\n拆分节次级任务"),
        (1290, 1760, 720, "构造候选教室集合 R_i"),
        (1760, 2230, 1020, "输出合法候选安排"),
        (2230, 2700, 1190, "计算 score 值并排序"),
        (2700, 3140, 1490, "生成 ScheduleEntry\n与未排任务"),
        (3140, 280, 1660, "返回课表结果\n供管理员查看与调整"),
    ]

    for x1, x2, y, text in messages:
        poly_arrow(draw, [(x1, y), (x2, y)], width=4)
        box = (min(x1, x2) + 20, y - 78, max(x1, x2) - 20, y - 12)
        font = best_fit_font(draw, text, box[2] - box[0], box[3] - box[1], max_size=38, min_size=24)
        draw_center_text(draw, box, text, font, fill=TEXT)

    # self loop: constraints on candidate timeslots
    poly_arrow(draw, [(1760, 800), (1940, 800), (1940, 930), (1760, 930)], width=4)
    loop_font = best_fit_font(draw, "按教师可排时间\n过滤可选时间片 S_i", 300, 140, max_size=34, min_size=24)
    draw.multiline_text((1970, 820), "按教师可排时间\n过滤可选时间片 S_i", font=loop_font, fill=TEXT, spacing=10)

    # self loop: backtracking and rollback
    poly_arrow(draw, [(2700, 1280), (2880, 1280), (2880, 1410), (2700, 1410)], width=4)
    rollback_font = best_fit_font(draw, "回溯搜索\n冲突回退", 220, 120, max_size=34, min_size=24)
    draw.multiline_text((2910, 1300), "回溯搜索\n冲突回退", font=rollback_font, fill=TEXT, spacing=10)

    note_box(draw, (160, 1840, 1540, 2140), "硬约束", ["教师同一时间不能重复授课", "班级同一时间不能重复上课", "教室同一时间不能重复占用", "容量、教室类型和教师可排时间必须满足"])
    note_box(draw, (1860, 1840, 3240, 2140), "软约束", ["教师日负载尽量均衡", "班级日负载尽量均衡", "同一教学任务尽量分散", "较少使用的教室优先被尝试"])
    return save(img, "图5.1_排课模型与约束体系时序图.png")


def fig_52_algorithm_flow():
    size = (2600, 2050)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "多约束排课算法流程")

    x1, x2 = 520, 2080
    steps = [
        ("读取开课任务、时间片、教室和教师可用时间", 180),
        ("拆分节次级任务", 360),
        ("生成候选教室与可选时间片", 540),
        ("按约束度对任务排序", 720),
        ("计算候选安排评分", 900),
        ("回溯搜索尝试候选方案", 1080),
        ("检查教师、班级、教室冲突", 1260),
    ]
    for text, top in steps:
        rounded_box_fit(draw, (x1, top, x2, top + 110), text, max_size=42)
        if top != steps[0][1]:
            poly_arrow(draw, [(1300, top - 70), (1300, top)], width=4)

    diamond(draw, 1300, 1640, 650, 240, "回溯是否成功", load_font(40, bold=False), width=4)
    poly_arrow(draw, [(1300, 1370), (1300, 1520)], width=4)

    left_box = (120, 1545, 690, 1705)
    right_box = (1910, 1545, 2480, 1705)
    end_box = (1010, 1910, 1590, 2025)
    rounded_box_fit(draw, left_box, "启用贪心补排", max_size=40)
    rounded_box_fit(draw, right_box, "输出排课结果与未排任务", max_size=36)
    rounded_box_fit(draw, end_box, "结束", max_size=52)
    branch_font = load_font(34, bold=False)
    draw.text((760, 1595), "No", font=branch_font, fill=MUTED)
    poly_arrow(draw, [(975, 1640), (690, 1640)], width=4)
    draw.text((1765, 1595), "Yes", font=branch_font, fill=MUTED)
    poly_arrow(draw, [(1625, 1640), (1910, 1640)], width=4)

    bottom_y = 1885
    poly_arrow(draw, [((left_box[0] + left_box[2]) // 2, left_box[3]), ((left_box[0] + left_box[2]) // 2, bottom_y)], width=4)
    draw.line((((left_box[0] + left_box[2]) // 2), bottom_y, ((right_box[0] + right_box[2]) // 2), bottom_y), fill=BORDER, width=4)
    poly_arrow(draw, [((right_box[0] + right_box[2]) // 2, bottom_y), ((right_box[0] + right_box[2]) // 2, right_box[3])], width=4)
    poly_arrow(draw, [((right_box[0] + right_box[2]) // 2, right_box[3]), ((right_box[0] + right_box[2]) // 2, 1968), (1590, 1968)], width=4)
    return save(img, "图5.2_多约束排课算法流程图.png")


def fig_53_manual_validation():
    size = (2200, 1650)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "手工排课冲突校验流程")

    rounded_box(draw, (760, 140, 1440, 230), "读取管理员提交的教学任务、时间片和教室", BODY_FONT)
    rounded_box(draw, (760, 340, 1440, 430), "校验教室容量与教室类型", BODY_FONT)
    poly_arrow(draw, [(1100, 230), (1100, 340)], width=3)

    rounded_box(draw, (760, 540, 1440, 630), "检查该教学任务的节次是否已排满", BODY_FONT)
    poly_arrow(draw, [(1100, 430), (1100, 540)], width=3)

    rounded_box(draw, (760, 740, 1440, 830), "校验教师在该时间片是否允许授课", BODY_FONT)
    poly_arrow(draw, [(1100, 630), (1100, 740)], width=3)

    rounded_box(draw, (260, 980, 760, 1070), "教师时间冲突校验", BODY_FONT)
    rounded_box(draw, (850, 980, 1350, 1070), "班级时间冲突校验", BODY_FONT)
    rounded_box(draw, (1440, 980, 1940, 1070), "教室占用冲突校验", BODY_FONT)
    poly_arrow(draw, [(1100, 830), (1100, 900), (510, 900), (510, 980)], width=3)
    poly_arrow(draw, [(1100, 830), (1100, 980)], width=3)
    poly_arrow(draw, [(1100, 830), (1100, 900), (1690, 900), (1690, 980)], width=3)

    diamond(draw, 1100, 1230, 520, 180, "全部校验是否通过", SMALL_FONT)
    poly_arrow(draw, [(510, 1070), (510, 1230), (840, 1230)], width=3)
    poly_arrow(draw, [(1100, 1070), (1100, 1140)], width=3)
    poly_arrow(draw, [(1690, 1070), (1690, 1230), (1360, 1230)], width=3)

    left_result = (260, 1380, 760, 1470)
    right_result = (1440, 1380, 1940, 1470)
    end_box = (860, 1530, 1340, 1615)
    rounded_box(draw, left_result, "返回错误原因并提示重新选择", SMALL_FONT)
    rounded_box(draw, right_result, "写入 ScheduleEntry\n并记录 ScheduleAdjustmentLog", SMALL_FONT)
    rounded_box_fit(draw, end_box, "结束", max_size=46)
    draw.text((800, 1210), "否", font=SMALL_FONT, fill=MUTED)
    poly_arrow(draw, [(840, 1230), (510, 1230), (510, left_result[1])], width=3)
    draw.text((1430, 1210), "是", font=SMALL_FONT, fill=MUTED)
    poly_arrow(draw, [(1360, 1230), (1690, 1230), (1690, right_result[1])], width=3)
    poly_arrow(draw, [(510, left_result[3]), (510, 1572), (860, 1572)], width=3)
    poly_arrow(draw, [(1690, right_result[3]), (1690, 1572), (1340, 1572)], width=3)
    return save(img, "图5.3_手工排课冲突校验流程图.png")


def fig_71_metrics():
    size = (2200, 1300)
    img = Image.new("RGB", size, BG)
    draw = ImageDraw.Draw(img)
    draw_title(draw, size, "测试数据与排课指标")

    left = 170
    right = 1450
    bottom = 1030
    top = 260
    draw.line((left, bottom, right, bottom), fill=AXIS, width=3)
    draw.line((left, top, left, bottom), fill=AXIS, width=3)

    labels = ["总节次", "已排节次", "教师数", "教室数", "教学任务"]
    values = [31, 31, 7, 7, 15]
    max_v = 35
    bar_w = 130
    gap = 110
    x = left + 110
    for label, value in zip(labels, values):
        h = int((value / max_v) * (bottom - top - 60))
        draw.rectangle((x, bottom - h, x + bar_w, bottom), fill=BAR, outline=BORDER, width=2)
        v_text = str(value)
        w, h_text = text_bbox(draw, v_text, SMALL_FONT)
        draw.text((x + (bar_w - w) / 2, bottom - h - h_text - 14), v_text, font=SMALL_FONT, fill=TEXT)
        draw_center_text(draw, (x - 30, bottom + 20, x + bar_w + 30, bottom + 110), label, SMALL_FONT)
        x += bar_w + gap

    note_box(draw, (1570, 300, 2020, 470), "课表完成率", ["100.0%"])
    note_box(draw, (1570, 560, 2020, 730), "教室利用率", ["11.1%"])
    note_box(draw, (1570, 820, 2020, 1040), "统计口径", ["教师数：7", "教室数：7", "教学任务：15", "总节次：31", "已排节次：31"])
    return save(img, "图7.1_测试数据与排课指标图.png")


def write_readme(paths: list[Path]):
    text = """论文图重绘说明

本次重绘遵循以下统一原则：
1. 所有图片使用白色背景；
2. 线条采用统一深灰蓝描边，避免杂色背景；
3. 模块图、流程图、时序图分别使用对应图种，不再混用；
4. 文字内容与当前 Django 系统实现保持一致。

建议替换关系：
- 图3.1 系统总体架构图 -> 图3.1_系统总体架构图.png
- 图3.2 核心业务流程图 -> 图3.2_核心业务流程图.png
- 图3.3 系统功能模块结构图 -> 图3.3_系统功能模块结构图.png
- 图4.1 系统总体架构图 -> 图4.1_系统总体架构图.png
- 图4.2 建议改为“系统功能模块流程图” -> 图4.2_系统功能模块流程图.png
- 图4.3 系统 E-R 图 -> 图4.3_系统E-R图.png
- 图5.1 建议改为“排课模型与约束体系时序图” -> 图5.1_排课模型与约束体系时序图.png
- 图5.2 多约束排课算法流程图 -> 图5.2_多约束排课算法流程图.png
- 图5.3 手工排课冲突校验流程图 -> 图5.3_手工排课冲突校验流程图.png
- 图7.1 测试数据与排课指标图 -> 图7.1_测试数据与排课指标图.png
"""
    (OUT_DIR / "图片替换说明.txt").write_text(text, encoding="utf-8")


def main():
    outputs = [
        fig_31_architecture(),
        fig_32_business_flow(),
        fig_33_module_tree(),
        fig_41_tech_architecture(),
        fig_42_module_flow(),
        fig_43_er(),
        fig_51_sequence(),
        fig_52_algorithm_flow(),
        fig_53_manual_validation(),
        fig_71_metrics(),
    ]
    write_readme(outputs)
    for path in outputs:
        print(path)


if __name__ == "__main__":
    main()
