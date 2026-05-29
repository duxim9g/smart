from django.contrib.auth import get_user_model
from django.test import TestCase
from django.urls import reverse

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


class SchedulerFlowTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        user_model = get_user_model()
        cls.admin = user_model.objects.create_superuser("admin", "admin@example.com", "admin123")
        cls.teacher_user = user_model.objects.create_user("teacher", password="teach123")
        cls.teacher_view_only_user = user_model.objects.create_user("teacher2", password="teach123")
        cls.teacher_other_user = user_model.objects.create_user("teacher3", password="teach123")

        dept = Department.objects.create(name="计算机学院")
        cls.teacher = Teacher.objects.create(
            name="张敏",
            title="教授",
            department=dept,
            user=cls.teacher_user,
            can_manage_schedule=True,
            can_view_full_schedule=True,
            can_edit_availability=True,
        )
        cls.teacher_view_only = Teacher.objects.create(
            name="李华",
            title="讲师",
            department=dept,
            user=cls.teacher_view_only_user,
            can_manage_schedule=False,
            can_view_full_schedule=False,
            can_edit_availability=False,
        )
        cls.teacher_other = Teacher.objects.create(
            name="王强",
            title="讲师",
            department=dept,
            user=cls.teacher_other_user,
            can_manage_schedule=True,
            can_view_full_schedule=True,
            can_edit_availability=True,
        )
        cls.room = Room.objects.create(name="A101", building="A楼", room_type=Room.LECTURE, capacity=60)
        cls.class_group = ClassGroup.objects.create(name="计科1班", department=dept, year=3, size=40)
        cls.course = Course.objects.create(
            code="CS101",
            name="数据结构",
            department=dept,
            weekly_sessions=2,
            required_room_type=Room.LECTURE,
        )
        cls.other_course = Course.objects.create(
            code="CS102",
            name="算法设计",
            department=dept,
            weekly_sessions=2,
            required_room_type=Room.LECTURE,
        )
        cls.offering = CourseOffering.objects.create(
            course=cls.course,
            teacher=cls.teacher,
            class_group=cls.class_group,
            required_sessions=2,
        )
        cls.other_offering = CourseOffering.objects.create(
            course=cls.other_course,
            teacher=cls.teacher_other,
            class_group=cls.class_group,
            required_sessions=2,
        )
        cls.slot1 = Timeslot.objects.create(day_of_week=0, period=1)
        cls.slot2 = Timeslot.objects.create(day_of_week=0, period=2)
        TeacherAvailability.objects.create(teacher=cls.teacher, timeslot=cls.slot1)
        TeacherAvailability.objects.create(teacher=cls.teacher, timeslot=cls.slot2)
        TeacherAvailability.objects.create(teacher=cls.teacher_other, timeslot=cls.slot1)
        TeacherAvailability.objects.create(teacher=cls.teacher_other, timeslot=cls.slot2)

    def test_teacher_cannot_use_admin_role_login(self):
        response = self.client.post(
            reverse("scheduler:login"),
            {"role": "admin", "username": "teacher", "password": "teach123"},
        )
        self.assertContains(response, "该账号不是管理员账号")

    def test_teacher_without_permission_cannot_schedule_manually(self):
        self.client.login(username="teacher2", password="teach123")
        response = self.client.post(
            reverse("scheduler:teacher_dashboard"),
            {
                "action": "manual",
                "manual-offering": self.offering.id,
                "manual-timeslot": self.slot1.id,
                "manual-room": self.room.id,
                "manual-note": "尝试补排",
            },
        )
        self.assertContains(response, "管理员尚未为你开启手工排课权限")
        self.assertEqual(ScheduleEntry.objects.count(), 0)

    def test_manual_schedule_conflict_is_blocked(self):
        ScheduleEntry.objects.create(offering=self.offering, timeslot=self.slot1, room=self.room)
        self.client.login(username="teacher3", password="teach123")
        response = self.client.post(
            reverse("scheduler:teacher_dashboard"),
            {
                "action": "manual",
                "manual-offering": self.other_offering.id,
                "manual-timeslot": self.slot1.id,
                "manual-room": self.room.id,
                "manual-note": "冲突测试",
            },
        )
        self.assertContains(response, "班级在这个时间段已有课程")
        self.assertEqual(ScheduleEntry.objects.count(), 1)

    def test_admin_auto_schedule_creates_logs(self):
        self.client.login(username="admin", password="admin123")
        response = self.client.post(reverse("scheduler:admin_schedule"))
        self.assertRedirects(response, reverse("scheduler:admin_schedule"))
        self.assertGreater(ScheduleEntry.objects.count(), 0)
        self.assertTrue(
            ScheduleAdjustmentLog.objects.filter(action=ScheduleAdjustmentLog.SYSTEM).exists()
        )

    def test_admin_cannot_delete_department_with_dependencies(self):
        self.client.login(username="admin", password="admin123")
        response = self.client.post(
            reverse("scheduler:admin_delete_entity", args=["departments", self.teacher.department_id]),
            follow=True,
        )
        self.assertContains(response, "删除失败")
        self.assertTrue(Department.objects.filter(id=self.teacher.department_id).exists())

    def test_admin_teaching_tasks_page_renders(self):
        self.client.login(username="admin", password="admin123")
        response = self.client.get(reverse("scheduler:admin_teaching_tasks"))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "教学任务管理")

    def test_admin_can_adjust_schedule_entry(self):
        entry = ScheduleEntry.objects.create(offering=self.offering, timeslot=self.slot1, room=self.room)
        room2 = Room.objects.create(name="A102", building="A楼", room_type=Room.LECTURE, capacity=60)
        self.client.login(username="admin", password="admin123")
        response = self.client.post(
            reverse("scheduler:admin_schedule"),
            {
                "action": "manual",
                "entry_id": entry.id,
                "admin_manual-offering": self.offering.id,
                "admin_manual-timeslot": self.slot2.id,
                "admin_manual-room": room2.id,
                "admin_manual-note": "管理员调整",
            },
        )
        self.assertRedirects(response, reverse("scheduler:admin_schedule"))
        entry.refresh_from_db()
        self.assertEqual(entry.timeslot_id, self.slot2.id)
        self.assertEqual(entry.room_id, room2.id)
        self.assertTrue(
            ScheduleAdjustmentLog.objects.filter(action=ScheduleAdjustmentLog.UPDATE).exists()
        )

    def test_admin_timetable_requires_single_target_query(self):
        self.client.login(username="admin", password="admin123")
        response = self.client.get(reverse("scheduler:admin_timetable"))
        self.assertContains(response, "请输入班级、教师或教室名称后查询课表")

        response = self.client.get(reverse("scheduler:admin_timetable"), {"class_name": self.class_group.name})
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, self.class_group.name)


    def test_teacher_timetable_requires_permission(self):
        self.client.login(username="teacher2", password="teach123")
        response = self.client.get(reverse("scheduler:teacher_timetable"), follow=True)
        self.assertContains(response, "管理员尚未为你开启课表查询权限")

    def test_teacher_can_query_single_timetable(self):
        ScheduleEntry.objects.create(offering=self.offering, timeslot=self.slot1, room=self.room)
        self.client.login(username="teacher", password="teach123")
        response = self.client.get(
            reverse("scheduler:teacher_timetable"),
            {"teacher_name": self.teacher.name},
        )
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, self.teacher.name)
