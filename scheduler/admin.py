from django.contrib import admin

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


@admin.register(Department)
class DepartmentAdmin(admin.ModelAdmin):
    search_fields = ("name",)


@admin.register(Teacher)
class TeacherAdmin(admin.ModelAdmin):
    list_display = (
        "name",
        "department",
        "title",
        "max_hours_per_week",
        "user",
        "can_manage_schedule",
    )
    list_filter = ("department",)
    search_fields = ("name", "user__username")


@admin.register(Room)
class RoomAdmin(admin.ModelAdmin):
    list_display = ("name", "room_type", "capacity", "building")
    list_filter = ("room_type", "building")
    search_fields = ("name",)


@admin.register(ClassGroup)
class ClassGroupAdmin(admin.ModelAdmin):
    list_display = ("name", "department", "year", "size")
    list_filter = ("department", "year")
    search_fields = ("name",)


@admin.register(Course)
class CourseAdmin(admin.ModelAdmin):
    list_display = ("code", "name", "department", "weekly_sessions", "required_room_type")
    list_filter = ("department", "required_room_type")
    search_fields = ("code", "name")


@admin.register(CourseOffering)
class CourseOfferingAdmin(admin.ModelAdmin):
    list_display = ("course", "class_group", "teacher", "required_sessions")
    list_filter = ("course__department", "teacher")
    search_fields = ("course__code", "course__name", "class_group__name", "teacher__name")


@admin.register(Timeslot)
class TimeslotAdmin(admin.ModelAdmin):
    list_display = ("day_of_week", "period")
    list_filter = ("day_of_week",)


@admin.register(TeacherAvailability)
class TeacherAvailabilityAdmin(admin.ModelAdmin):
    list_display = ("teacher", "timeslot")
    list_filter = ("teacher", "timeslot__day_of_week")


@admin.register(ScheduleEntry)
class ScheduleEntryAdmin(admin.ModelAdmin):
    list_display = ("offering", "timeslot", "room")
    list_filter = ("timeslot__day_of_week", "room")


@admin.register(ScheduleAdjustmentLog)
class ScheduleAdjustmentLogAdmin(admin.ModelAdmin):
    list_display = ("action", "offering", "actor", "created_at")
    list_filter = ("action", "created_at")
