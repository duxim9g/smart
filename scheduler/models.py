from django.conf import settings
from django.db import models


DAY_CHOICES = [
    (0, "周一"),
    (1, "周二"),
    (2, "周三"),
    (3, "周四"),
    (4, "周五"),
    (5, "周六"),
    (6, "周日"),
]


class Department(models.Model):
    name = models.CharField(max_length=100, unique=True)

    class Meta:
        ordering = ["name"]

    def __str__(self) -> str:
        return self.name


class Teacher(models.Model):
    name = models.CharField(max_length=100)
    title = models.CharField(max_length=50, default="讲师")
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name="teachers")
    max_hours_per_week = models.PositiveSmallIntegerField(default=12)
    user = models.OneToOneField(
        settings.AUTH_USER_MODEL,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="teacher_profile",
    )
    can_manage_schedule = models.BooleanField(default=False)
    can_view_full_schedule = models.BooleanField(default=True)
    can_edit_availability = models.BooleanField(default=True)

    class Meta:
        ordering = ["department__name", "name"]

    def __str__(self) -> str:
        return self.name


class Room(models.Model):
    LECTURE = "lecture"
    LAB = "lab"
    SEMINAR = "seminar"
    ROOM_TYPES = [
        (LECTURE, "普通教室"),
        (LAB, "实验室"),
        (SEMINAR, "研讨室"),
    ]

    name = models.CharField(max_length=100, unique=True)
    capacity = models.PositiveIntegerField(default=40)
    room_type = models.CharField(max_length=20, choices=ROOM_TYPES, default=LECTURE)
    building = models.CharField(max_length=100, blank=True, default="")

    class Meta:
        ordering = ["building", "name"]

    def __str__(self) -> str:
        return self.name


class ClassGroup(models.Model):
    name = models.CharField(max_length=100, unique=True)
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name="class_groups")
    size = models.PositiveIntegerField(default=40)
    year = models.PositiveSmallIntegerField(default=1)

    class Meta:
        ordering = ["department__name", "name"]

    def __str__(self) -> str:
        return self.name


class Course(models.Model):
    code = models.CharField(max_length=20, unique=True)
    name = models.CharField(max_length=200)
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name="courses")
    weekly_sessions = models.PositiveSmallIntegerField(default=2)
    required_room_type = models.CharField(
        max_length=20,
        choices=Room.ROOM_TYPES,
        default=Room.LECTURE,
    )

    class Meta:
        ordering = ["department__name", "code"]

    def __str__(self) -> str:
        return f"{self.code} {self.name}"


class CourseOffering(models.Model):
    course = models.ForeignKey(Course, on_delete=models.CASCADE, related_name="offerings")
    teacher = models.ForeignKey(Teacher, on_delete=models.CASCADE, related_name="offerings")
    class_group = models.ForeignKey(ClassGroup, on_delete=models.CASCADE, related_name="offerings")
    required_sessions = models.PositiveSmallIntegerField(default=0)
    start_week = models.PositiveSmallIntegerField(default=1)
    end_week = models.PositiveSmallIntegerField(default=16)

    class Meta:
        unique_together = [("course", "teacher", "class_group")]
        ordering = ["class_group__name", "course__code"]

    def save(self, *args, **kwargs):
        if not self.required_sessions:
            self.required_sessions = self.course.weekly_sessions
        super().save(*args, **kwargs)

    def __str__(self) -> str:
        return f"{self.course} / {self.class_group}"


class Timeslot(models.Model):
    day_of_week = models.PositiveSmallIntegerField(choices=DAY_CHOICES)
    period = models.PositiveSmallIntegerField()

    class Meta:
        unique_together = [("day_of_week", "period")]
        ordering = ["day_of_week", "period"]

    def __str__(self) -> str:
        day_label = dict(DAY_CHOICES).get(self.day_of_week, str(self.day_of_week))
        return f"{day_label} 第{self.period}节"


class TeacherAvailability(models.Model):
    teacher = models.ForeignKey(Teacher, on_delete=models.CASCADE, related_name="availabilities")
    timeslot = models.ForeignKey(Timeslot, on_delete=models.CASCADE, related_name="teacher_availabilities")

    class Meta:
        unique_together = [("teacher", "timeslot")]
        ordering = ["teacher__name", "timeslot__day_of_week", "timeslot__period"]

    def __str__(self) -> str:
        return f"{self.teacher} / {self.timeslot}"


class ScheduleEntry(models.Model):
    offering = models.ForeignKey(CourseOffering, on_delete=models.CASCADE, related_name="schedule_entries")
    timeslot = models.ForeignKey(Timeslot, on_delete=models.CASCADE, related_name="schedule_entries")
    room = models.ForeignKey(Room, on_delete=models.CASCADE, related_name="schedule_entries")

    class Meta:
        constraints = [
            models.UniqueConstraint(fields=["timeslot", "room"], name="unique_room_timeslot"),
            models.UniqueConstraint(fields=["offering", "timeslot"], name="unique_offering_timeslot"),
        ]
        ordering = ["timeslot__day_of_week", "timeslot__period", "room__name"]

    def __str__(self) -> str:
        return f"{self.offering} @ {self.timeslot} / {self.room}"


class ScheduleAdjustmentLog(models.Model):
    CREATE = "create"
    UPDATE = "update"
    DELETE = "delete"
    SYSTEM = "system"
    ACTION_CHOICES = [
        (CREATE, "手工新增"),
        (UPDATE, "手工调整"),
        (DELETE, "手工删除"),
        (SYSTEM, "自动排课"),
    ]

    action = models.CharField(max_length=20, choices=ACTION_CHOICES)
    actor = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="schedule_adjustments",
    )
    offering = models.ForeignKey(CourseOffering, on_delete=models.CASCADE, related_name="adjustment_logs")
    old_timeslot = models.ForeignKey(
        Timeslot,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="old_adjustment_logs",
    )
    new_timeslot = models.ForeignKey(
        Timeslot,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="new_adjustment_logs",
    )
    old_room = models.ForeignKey(
        Room,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="old_adjustment_logs",
    )
    new_room = models.ForeignKey(
        Room,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="new_adjustment_logs",
    )
    note = models.CharField(max_length=255, blank=True, default="")
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["-created_at"]

    def __str__(self) -> str:
        return f"{self.get_action_display()} / {self.offering}"
