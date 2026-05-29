from __future__ import annotations

from collections import defaultdict

from django.contrib.auth import get_user_model
from django.db import transaction
from django.db.models import Count

from .algorithm import ScheduleResult, build_schedule
from .models import (
    ClassGroup,
    Course,
    CourseOffering,
    Department,
    Room,
    ScheduleAdjustmentLog,
    ScheduleEntry,
    Teacher,
    TeacherAvailability,
    Timeslot,
)


class ScheduleConflict(Exception):
    """Raised when a manual scheduling request conflicts with existing assignments."""


def get_timeslot_dimensions() -> tuple[list[int], list[int], dict[int, str]]:
    slots = list(Timeslot.objects.all())
    days = sorted({slot.day_of_week for slot in slots})
    periods = sorted({slot.period for slot in slots})
    day_labels = dict(Timeslot._meta.get_field("day_of_week").choices)
    return days, periods, day_labels


def build_class_schedule_map() -> dict[int, dict[int, dict[int, ScheduleEntry]]]:
    schedule_map: dict[int, dict[int, dict[int, ScheduleEntry]]] = defaultdict(lambda: defaultdict(dict))
    entries = ScheduleEntry.objects.select_related(
        "offering__course",
        "offering__teacher",
        "offering__class_group",
        "room",
        "timeslot",
    )
    for entry in entries:
        schedule_map[entry.offering.class_group_id][entry.timeslot.day_of_week][entry.timeslot.period] = entry
    return schedule_map


def build_teacher_schedule_map(teacher: Teacher) -> dict[int, dict[int, list[ScheduleEntry]]]:
    schedule_map: dict[int, dict[int, list[ScheduleEntry]]] = defaultdict(lambda: defaultdict(list))
    entries = ScheduleEntry.objects.filter(offering__teacher=teacher).select_related(
        "offering__course",
        "offering__class_group",
        "room",
        "timeslot",
    )
    for entry in entries:
        schedule_map[entry.timeslot.day_of_week][entry.timeslot.period].append(entry)
    return schedule_map


def build_room_schedule_map(room: Room) -> dict[int, dict[int, list[ScheduleEntry]]]:
    schedule_map: dict[int, dict[int, list[ScheduleEntry]]] = defaultdict(lambda: defaultdict(list))
    entries = ScheduleEntry.objects.filter(room=room).select_related(
        "offering__course",
        "offering__teacher",
        "offering__class_group",
        "timeslot",
    )
    for entry in entries:
        schedule_map[entry.timeslot.day_of_week][entry.timeslot.period].append(entry)
    return schedule_map


def collect_dashboard_metrics() -> dict[str, object]:
    total_required = sum(
        offering.required_sessions or offering.course.weekly_sessions
        for offering in CourseOffering.objects.select_related("course")
    )
    scheduled = ScheduleEntry.objects.count()
    fill_rate = round((scheduled / total_required) * 100, 1) if total_required else 0
    utilization = 0
    room_slots = Room.objects.count() * Timeslot.objects.count()
    if room_slots:
        utilization = round((scheduled / room_slots) * 100, 1)

    recent_adjustments = list(
        ScheduleAdjustmentLog.objects.select_related("offering__course", "offering__class_group", "actor")[:8]
    )
    permission_ready = Teacher.objects.filter(can_manage_schedule=True).count()

    return {
        "teachers": Teacher.objects.count(),
        "rooms": Room.objects.count(),
        "classes": ClassGroup.objects.count(),
        "offerings": CourseOffering.objects.count(),
        "scheduled": scheduled,
        "required": total_required,
        "fill_rate": fill_rate,
        "utilization": utilization,
        "permission_ready": permission_ready,
        "recent_adjustments": recent_adjustments,
    }


def collect_schedule_diagnostics() -> dict[str, object]:
    total_required = sum(
        offering.required_sessions or offering.course.weekly_sessions
        for offering in CourseOffering.objects.select_related("course")
    )
    scheduled = ScheduleEntry.objects.count()
    missing = max(total_required - scheduled, 0)

    room_load = (
        ScheduleEntry.objects.values("room__name")
        .annotate(total=Count("id"))
        .order_by("-total", "room__name")[:6]
    )
    teacher_load = (
        ScheduleEntry.objects.values("offering__teacher__name")
        .annotate(total=Count("id"))
        .order_by("-total", "offering__teacher__name")[:6]
    )

    scheduled_counts = {
        item["offering_id"]: item["total"]
        for item in ScheduleEntry.objects.values("offering_id").annotate(total=Count("id"))
    }
    unscheduled_offerings = []
    for offering in CourseOffering.objects.select_related("course", "class_group", "teacher"):
        required = offering.required_sessions or offering.course.weekly_sessions
        current = scheduled_counts.get(offering.id, 0)
        if current < required:
            unscheduled_offerings.append(
                {
                    "offering": offering,
                    "missing": required - current,
                }
            )

    return {
        "scheduled": scheduled,
        "required": total_required,
        "missing": missing,
        "room_load": list(room_load),
        "teacher_load": list(teacher_load),
        "unscheduled_offerings": unscheduled_offerings,
    }


def generate_schedule(actor=None) -> ScheduleResult:
    offerings = list(
        CourseOffering.objects.select_related("course", "teacher", "class_group", "course__department")
    )
    timeslots = list(Timeslot.objects.all())
    rooms = list(Room.objects.all())

    availability_map: dict[int, set[int]] = defaultdict(set)
    for availability in TeacherAvailability.objects.all():
        availability_map[availability.teacher_id].add(availability.timeslot_id)

    result = build_schedule(offerings, timeslots, rooms, availability_map)

    with transaction.atomic():
        ScheduleEntry.objects.all().delete()
        ScheduleAdjustmentLog.objects.filter(action=ScheduleAdjustmentLog.SYSTEM).delete()
        for assignment in result.assignments:
            entry = ScheduleEntry.objects.create(
                offering=assignment.offering,
                timeslot=assignment.timeslot,
                room=assignment.room,
            )
            ScheduleAdjustmentLog.objects.create(
                action=ScheduleAdjustmentLog.SYSTEM,
                actor=actor,
                offering=entry.offering,
                new_timeslot=entry.timeslot,
                new_room=entry.room,
                note="系统自动排课生成",
            )

    return result


def _validate_manual_request(
    offering: CourseOffering,
    timeslot: Timeslot,
    room: Room,
    existing_entry: ScheduleEntry | None = None,
) -> None:
    if room.capacity < offering.class_group.size:
        raise ScheduleConflict("所选教室容量不足，无法容纳该班级。")
    if room.room_type != offering.course.required_room_type:
        raise ScheduleConflict("所选教室类型不满足课程要求。")

    existing_pk = existing_entry.pk if existing_entry else None
    scheduled_count = ScheduleEntry.objects.filter(offering=offering).exclude(pk=existing_pk).count()
    required_sessions = offering.required_sessions or offering.course.weekly_sessions
    if scheduled_count >= required_sessions:
        raise ScheduleConflict("该开课任务本周节次已经排满。")

    if ScheduleEntry.objects.filter(offering=offering, timeslot=timeslot).exclude(pk=existing_pk).exists():
        raise ScheduleConflict("该课程在此时间已经存在排课记录。")

    if not TeacherAvailability.objects.filter(teacher=offering.teacher, timeslot=timeslot).exists():
        raise ScheduleConflict("教师在这个时间段设置为不可排课。")

    if (
        ScheduleEntry.objects.filter(timeslot=timeslot, offering__teacher=offering.teacher)
        .exclude(pk=existing_pk)
        .exists()
    ):
        raise ScheduleConflict("教师在这个时间段已有课程，不能重复排课。")

    if (
        ScheduleEntry.objects.filter(timeslot=timeslot, offering__class_group=offering.class_group)
        .exclude(pk=existing_pk)
        .exists()
    ):
        raise ScheduleConflict("班级在这个时间段已有课程，不能产生冲突。")

    if ScheduleEntry.objects.filter(timeslot=timeslot, room=room).exclude(pk=existing_pk).exists():
        raise ScheduleConflict("教室在这个时间段已被占用。")


def create_manual_entry(
    offering: CourseOffering,
    timeslot: Timeslot,
    room: Room,
    actor=None,
    note: str = "",
) -> ScheduleEntry:
    _validate_manual_request(offering, timeslot, room)
    with transaction.atomic():
        entry = ScheduleEntry.objects.create(
            offering=offering,
            timeslot=timeslot,
            room=room,
        )
        ScheduleAdjustmentLog.objects.create(
            action=ScheduleAdjustmentLog.CREATE,
            actor=actor,
            offering=offering,
            new_timeslot=timeslot,
            new_room=room,
            note=note or "教师手工补排",
        )
    return entry


def update_manual_entry(
    entry: ScheduleEntry,
    offering: CourseOffering,
    timeslot: Timeslot,
    room: Room,
    actor=None,
    note: str = "",
) -> ScheduleEntry:
    _validate_manual_request(offering, timeslot, room, existing_entry=entry)
    with transaction.atomic():
        old_timeslot = entry.timeslot
        old_room = entry.room
        entry.offering = offering
        entry.timeslot = timeslot
        entry.room = room
        entry.save()
        ScheduleAdjustmentLog.objects.create(
            action=ScheduleAdjustmentLog.UPDATE,
            actor=actor,
            offering=offering,
            old_timeslot=old_timeslot,
            new_timeslot=timeslot,
            old_room=old_room,
            new_room=room,
            note=note or "管理员手工调整",
        )
    return entry


def delete_manual_entry(entry: ScheduleEntry, actor=None, note: str = "") -> None:
    with transaction.atomic():
        ScheduleAdjustmentLog.objects.create(
            action=ScheduleAdjustmentLog.DELETE,
            actor=actor,
            offering=entry.offering,
            old_timeslot=entry.timeslot,
            old_room=entry.room,
            note=note or "教师手工撤销",
        )
        entry.delete()


def update_teacher_availability(teacher: Teacher, timeslot_ids: list[int]) -> None:
    selected_ids = {int(slot_id) for slot_id in timeslot_ids}
    valid_ids = set(Timeslot.objects.filter(id__in=selected_ids).values_list("id", flat=True))

    with transaction.atomic():
        TeacherAvailability.objects.filter(teacher=teacher).exclude(timeslot_id__in=valid_ids).delete()
        existing_ids = set(
            TeacherAvailability.objects.filter(teacher=teacher).values_list("timeslot_id", flat=True)
        )
        TeacherAvailability.objects.bulk_create(
            [
                TeacherAvailability(teacher=teacher, timeslot_id=slot_id)
                for slot_id in sorted(valid_ids - existing_ids)
            ],
            ignore_conflicts=True,
        )


def create_teacher_account(username: str, password: str, is_staff: bool = False):
    user_model = get_user_model()
    user = user_model.objects.create_user(username=username, password=password, is_staff=is_staff)
    return user


def get_delete_guard(entity: str, obj) -> dict[str, object]:
    checks: list[tuple[str, int]] = []

    if entity == "departments":
        checks = [
            ("教师", obj.teachers.count()),
            ("班级", obj.class_groups.count()),
            ("课程", obj.courses.count()),
        ]
    elif entity == "rooms":
        checks = [("排课记录", obj.schedule_entries.count())]
    elif entity == "classes":
        checks = [("开课任务", obj.offerings.count())]
    elif entity == "courses":
        checks = [("开课任务", obj.offerings.count())]
    elif entity == "offerings":
        checks = [("排课记录", obj.schedule_entries.count())]

    reasons = [{"label": label, "count": count} for label, count in checks if count]
    blocked = bool(reasons)
    summary = "可删除"
    if blocked:
        summary = "，".join(f"{item['label']}{item['count']}项" for item in reasons)

    return {
        "blocked": blocked,
        "reasons": reasons,
        "summary": summary,
    }


def build_delete_guards(
    departments,
    rooms,
    classes,
    courses,
    offerings,
) -> dict[str, dict[int, dict[str, object]]]:
    return {
        "departments": {item.id: get_delete_guard("departments", item) for item in departments},
        "rooms": {item.id: get_delete_guard("rooms", item) for item in rooms},
        "classes": {item.id: get_delete_guard("classes", item) for item in classes},
        "courses": {item.id: get_delete_guard("courses", item) for item in courses},
        "offerings": {item.id: get_delete_guard("offerings", item) for item in offerings},
    }
