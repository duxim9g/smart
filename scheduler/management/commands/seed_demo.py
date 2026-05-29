from __future__ import annotations

from django.contrib.auth import get_user_model
from django.core.management.base import BaseCommand

from scheduler.models import (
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
from scheduler.services import generate_schedule


class Command(BaseCommand):
    help = "Seed demo data for the university scheduling system."

    def add_arguments(self, parser):
        parser.add_argument("--force", action="store_true", help="Delete existing data and reseed.")
        parser.add_argument("--no-schedule", action="store_true", help="Skip generating schedule.")

    def handle(self, *args, **options):
        force = options["force"]
        no_schedule = options["no_schedule"]

        if CourseOffering.objects.exists() and not force:
            self.stdout.write("Existing data found. Use --force to reseed.")
            return

        if force:
            ScheduleAdjustmentLog.objects.all().delete()
            ScheduleEntry.objects.all().delete()
            TeacherAvailability.objects.all().delete()
            CourseOffering.objects.all().delete()
            Course.objects.all().delete()
            ClassGroup.objects.all().delete()
            Teacher.objects.all().delete()
            Room.objects.all().delete()
            Timeslot.objects.all().delete()
            Department.objects.all().delete()

        user_model = get_user_model()
        admin_user, created = user_model.objects.get_or_create(username="admin")
        if created or not admin_user.is_superuser:
            admin_user.is_staff = True
            admin_user.is_superuser = True
            admin_user.set_password("admin123")
            admin_user.save()
            self.stdout.write("Created admin user: admin / admin123")

        departments = {
            "cs": Department.objects.create(name="计算机学院"),
            "math": Department.objects.create(name="数学与统计学院"),
            "eng": Department.objects.create(name="外国语学院"),
            "biz": Department.objects.create(name="经济管理学院"),
        }

        teacher_specs = [
            ("张敏", "教授", "cs", 10, "zhangmin", True, True, True),
            ("李华", "副教授", "cs", 10, "lihua", True, True, True),
            ("王强", "讲师", "cs", 8, "wangqiang", False, True, False),
            ("赵倩", "讲师", "cs", 8, "zhaoqian", True, False, True),
            ("陈宇", "教授", "math", 12, "chenyu", False, True, True),
            ("刘洋", "副教授", "eng", 10, "liuyang", True, False, True),
            ("孙楠", "讲师", "biz", 8, "sunnan", False, False, False),
        ]

        teachers = {}
        for name, title, dept_key, hours, username, can_manage, can_view, can_edit in teacher_specs:
            user, user_created = user_model.objects.get_or_create(username=username)
            if user_created or not user.has_usable_password():
                user.set_password("teach123")
                user.save()
            teachers[username] = Teacher.objects.create(
                name=name,
                title=title,
                department=departments[dept_key],
                max_hours_per_week=hours,
                user=user,
                can_manage_schedule=can_manage,
                can_view_full_schedule=can_view,
                can_edit_availability=can_edit,
            )

        rooms = [
            Room.objects.create(name="博学楼 A101", capacity=90, room_type=Room.LECTURE, building="博学楼"),
            Room.objects.create(name="博学楼 A202", capacity=70, room_type=Room.LECTURE, building="博学楼"),
            Room.objects.create(name="明德楼 B103", capacity=60, room_type=Room.LECTURE, building="明德楼"),
            Room.objects.create(name="实验中心 L301", capacity=48, room_type=Room.LAB, building="实验中心"),
            Room.objects.create(name="实验中心 L302", capacity=48, room_type=Room.LAB, building="实验中心"),
            Room.objects.create(name="文科楼 S205", capacity=52, room_type=Room.SEMINAR, building="文科楼"),
            Room.objects.create(name="文科楼 S301", capacity=42, room_type=Room.SEMINAR, building="文科楼"),
        ]

        class_groups = {
            "cs1": ClassGroup.objects.create(name="计科 2023 级 1 班", department=departments["cs"], size=46, year=3),
            "cs2": ClassGroup.objects.create(name="计科 2023 级 2 班", department=departments["cs"], size=42, year=3),
            "math1": ClassGroup.objects.create(name="数学 2023 级 1 班", department=departments["math"], size=38, year=3),
            "eng1": ClassGroup.objects.create(name="英语 2023 级 1 班", department=departments["eng"], size=34, year=3),
            "biz1": ClassGroup.objects.create(name="工商管理 2023 级 1 班", department=departments["biz"], size=40, year=3),
        }

        courses = {
            "ds": Course.objects.create(code="CS201", name="数据结构", department=departments["cs"], weekly_sessions=2),
            "algo": Course.objects.create(code="CS202", name="算法设计", department=departments["cs"], weekly_sessions=2),
            "net": Course.objects.create(code="CS203", name="计算机网络", department=departments["cs"], weekly_sessions=2),
            "os": Course.objects.create(code="CS204", name="操作系统", department=departments["cs"], weekly_sessions=2),
            "lab": Course.objects.create(
                code="CS205",
                name="程序设计实验",
                department=departments["cs"],
                weekly_sessions=2,
                required_room_type=Room.LAB,
            ),
            "calc": Course.objects.create(code="MA201", name="高等数学", department=departments["math"], weekly_sessions=3),
            "stat": Course.objects.create(code="MA202", name="概率统计", department=departments["math"], weekly_sessions=2),
            "english": Course.objects.create(
                code="EN201",
                name="学术英语",
                department=departments["eng"],
                weekly_sessions=2,
                required_room_type=Room.SEMINAR,
            ),
            "writing": Course.objects.create(
                code="EN202",
                name="英语写作",
                department=departments["eng"],
                weekly_sessions=2,
                required_room_type=Room.SEMINAR,
            ),
            "mgmt": Course.objects.create(code="BU201", name="管理学原理", department=departments["biz"], weekly_sessions=2),
            "market": Course.objects.create(code="BU202", name="市场营销", department=departments["biz"], weekly_sessions=2),
        }

        offerings = [
            ("ds", "zhangmin", "cs1"),
            ("ds", "zhangmin", "cs2"),
            ("algo", "lihua", "cs1"),
            ("net", "zhaoqian", "cs2"),
            ("os", "lihua", "cs2"),
            ("lab", "wangqiang", "cs1"),
            ("lab", "wangqiang", "cs2"),
            ("calc", "chenyu", "math1"),
            ("stat", "chenyu", "math1"),
            ("english", "liuyang", "eng1"),
            ("writing", "liuyang", "cs1"),
            ("mgmt", "sunnan", "biz1"),
            ("market", "sunnan", "biz1"),
        ]
        for course_key, teacher_key, class_key in offerings:
            CourseOffering.objects.create(
                course=courses[course_key],
                teacher=teachers[teacher_key],
                class_group=class_groups[class_key],
            )

        timeslots = []
        for day in range(0, 5):
            for period in range(1, 9):
                timeslots.append(Timeslot.objects.create(day_of_week=day, period=period))

        unavailable_patterns = {
            "zhangmin": {(2, 7), (4, 7)},
            "lihua": {(1, 1), (3, 8)},
            "wangqiang": {(0, 1), (2, 8)},
            "zhaoqian": {(4, 1), (4, 2)},
            "chenyu": {(0, 7), (1, 7)},
            "liuyang": {(2, 1), (2, 2)},
            "sunnan": {(3, 7), (3, 8)},
        }
        for username, teacher in teachers.items():
            for slot in timeslots:
                if (slot.day_of_week, slot.period) not in unavailable_patterns.get(username, set()):
                    TeacherAvailability.objects.create(teacher=teacher, timeslot=slot)

        self.stdout.write(f"Seeded {len(rooms)} rooms, {len(teachers)} teachers, and {len(offerings)} offerings.")

        if not no_schedule:
            result = generate_schedule(actor=admin_user)
            if result.unscheduled:
                self.stdout.write(f"Schedule generated with {len(result.unscheduled)} unscheduled sessions.")
            else:
                self.stdout.write("Schedule generated successfully.")
