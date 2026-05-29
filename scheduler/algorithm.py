from __future__ import annotations

from dataclasses import dataclass
from collections import defaultdict
from typing import Iterable

from .models import CourseOffering, Room, Timeslot


@dataclass(frozen=True)
class Task:
    offering: CourseOffering
    session_index: int


@dataclass(frozen=True)
class Assignment:
    offering: CourseOffering
    timeslot: Timeslot
    room: Room


@dataclass
class ScheduleResult:
    assignments: list[Assignment]
    unscheduled: list[Task]


def _build_room_candidates(offerings: Iterable[CourseOffering], rooms: Iterable[Room]) -> dict[int, list[Room]]:
    room_candidates: dict[int, list[Room]] = {}
    for offering in offerings:
        candidates = [
            room
            for room in rooms
            if room.capacity >= offering.class_group.size
            and room.room_type == offering.course.required_room_type
        ]
        room_candidates[offering.id] = candidates
    return room_candidates


def build_schedule(
    offerings: Iterable[CourseOffering],
    timeslots: Iterable[Timeslot],
    rooms: Iterable[Room],
    teacher_availability: dict[int, set[int]],
) -> ScheduleResult:
    offerings = list(offerings)
    timeslot_list = list(timeslots)
    room_list = list(rooms)

    tasks: list[Task] = []
    for offering in offerings:
        sessions = offering.required_sessions or offering.course.weekly_sessions
        for idx in range(sessions):
            tasks.append(Task(offering=offering, session_index=idx))

    if not tasks:
        return ScheduleResult(assignments=[], unscheduled=[])

    room_candidates = _build_room_candidates(offerings, room_list)

    def allowed_timeslots_for(offering: CourseOffering) -> list[Timeslot]:
        available = teacher_availability.get(offering.teacher_id)
        if available:
            return [slot for slot in timeslot_list if slot.id in available]
        return timeslot_list

    # Sort tasks by constraint tightness (fewer room candidates, fewer timeslots)
    tasks.sort(
        key=lambda task: (
            len(room_candidates.get(task.offering.id, [])),
            len(allowed_timeslots_for(task.offering)),
            task.offering.id,
        )
    )

    assignments: list[Assignment] = []
    teacher_busy: dict[int, set[int]] = defaultdict(set)
    class_busy: dict[int, set[int]] = defaultdict(set)
    room_busy: dict[int, set[int]] = defaultdict(set)
    day_load_teacher: dict[int, dict[int, int]] = defaultdict(lambda: defaultdict(int))
    day_load_class: dict[int, dict[int, int]] = defaultdict(lambda: defaultdict(int))
    day_load_offering: dict[int, dict[int, int]] = defaultdict(lambda: defaultdict(int))

    def score_candidate(task: Task, slot: Timeslot, room: Room) -> int:
        teacher_id = task.offering.teacher_id
        class_id = task.offering.class_group_id
        offering_id = task.offering.id
        day = slot.day_of_week
        score = 0
        score += day_load_teacher[teacher_id][day] * 3
        score += day_load_class[class_id][day] * 3
        score += day_load_offering[offering_id][day] * 4
        score += len(room_busy[room.id])  # favor less-used rooms
        return score

    def try_assign_task(task: Task) -> list[tuple[Timeslot, Room]]:
        candidates: list[tuple[int, Timeslot, Room]] = []
        offering = task.offering
        for slot in allowed_timeslots_for(offering):
            if slot.id in teacher_busy[offering.teacher_id]:
                continue
            if slot.id in class_busy[offering.class_group_id]:
                continue
            for room in room_candidates.get(offering.id, []):
                if slot.id in room_busy[room.id]:
                    continue
                candidates.append((score_candidate(task, slot, room), slot, room))
        candidates.sort(key=lambda item: (item[0], item[1].day_of_week, item[1].period, item[2].name))
        return [(slot, room) for _, slot, room in candidates]

    unscheduled: list[Task] = []

    def backtrack(index: int) -> bool:
        if index >= len(tasks):
            return True
        task = tasks[index]
        for slot, room in try_assign_task(task):
            offering = task.offering
            assignments.append(Assignment(offering=offering, timeslot=slot, room=room))
            teacher_busy[offering.teacher_id].add(slot.id)
            class_busy[offering.class_group_id].add(slot.id)
            room_busy[room.id].add(slot.id)
            day_load_teacher[offering.teacher_id][slot.day_of_week] += 1
            day_load_class[offering.class_group_id][slot.day_of_week] += 1
            day_load_offering[offering.id][slot.day_of_week] += 1

            if backtrack(index + 1):
                return True

            # rollback
            assignments.pop()
            teacher_busy[offering.teacher_id].remove(slot.id)
            class_busy[offering.class_group_id].remove(slot.id)
            room_busy[room.id].remove(slot.id)
            day_load_teacher[offering.teacher_id][slot.day_of_week] -= 1
            day_load_class[offering.class_group_id][slot.day_of_week] -= 1
            day_load_offering[offering.id][slot.day_of_week] -= 1
        return False

    if not backtrack(0):
        # If full schedule not found, keep what we could schedule greedily
        assignments.clear()
        teacher_busy.clear()
        class_busy.clear()
        room_busy.clear()
        day_load_teacher.clear()
        day_load_class.clear()
        day_load_offering.clear()

        for task in tasks:
            placed = False
            for slot, room in try_assign_task(task):
                offering = task.offering
                assignments.append(Assignment(offering=offering, timeslot=slot, room=room))
                teacher_busy[offering.teacher_id].add(slot.id)
                class_busy[offering.class_group_id].add(slot.id)
                room_busy[room.id].add(slot.id)
                day_load_teacher[offering.teacher_id][slot.day_of_week] += 1
                day_load_class[offering.class_group_id][slot.day_of_week] += 1
                day_load_offering[offering.id][slot.day_of_week] += 1
                placed = True
                break
            if not placed:
                unscheduled.append(task)

    return ScheduleResult(assignments=assignments, unscheduled=unscheduled)
