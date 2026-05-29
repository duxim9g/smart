from django import forms
from django.contrib.auth import authenticate, get_user_model
from django.db import transaction

from .models import (
    ClassGroup,
    Course,
    CourseOffering,
    Department,
    Room,
    Teacher,
    TeacherAvailability,
    Timeslot,
)
from .services import ScheduleConflict, create_manual_entry, create_teacher_account


class LoginForm(forms.Form):
    ROLE_CHOICES = [
        ("teacher", "教师入口"),
        ("admin", "管理入口"),
    ]

    role = forms.ChoiceField(choices=ROLE_CHOICES, label="登录身份", initial="admin")
    username = forms.CharField(label="账号")
    password = forms.CharField(label="密码", widget=forms.PasswordInput)

    def clean(self):
        cleaned_data = super().clean()
        username = cleaned_data.get("username")
        password = cleaned_data.get("password")
        role = cleaned_data.get("role")

        if not username or not password or not role:
            return cleaned_data

        user = authenticate(username=username, password=password)
        if user is None:
            raise forms.ValidationError("用户名或密码错误，请重新输入。")
        if not user.is_active:
            raise forms.ValidationError("该账号已被停用，请联系管理员。")
        if role == "admin" and not user.is_staff:
            raise forms.ValidationError("该账号不是管理员账号，请切换到教师入口。")
        if role == "teacher" and not hasattr(user, "teacher_profile"):
            raise forms.ValidationError("该账号没有绑定教师身份，请联系管理员。")

        cleaned_data["user"] = user
        return cleaned_data


class ManualScheduleForm(forms.Form):
    offering = forms.ModelChoiceField(queryset=CourseOffering.objects.none(), label="排课任务")
    timeslot = forms.ModelChoiceField(queryset=Timeslot.objects.none(), label="上课时间")
    room = forms.ModelChoiceField(queryset=Room.objects.none(), label="上课教室")
    note = forms.CharField(label="备注", required=False)

    def __init__(self, *args, **kwargs):
        teacher = kwargs.pop("teacher", None)
        super().__init__(*args, **kwargs)
        self.teacher = teacher
        if teacher is not None:
            self.fields["offering"].queryset = CourseOffering.objects.filter(teacher=teacher).select_related(
                "course",
                "class_group",
            )
        else:
            self.fields["offering"].queryset = CourseOffering.objects.select_related("course", "class_group")
        self.fields["timeslot"].queryset = Timeslot.objects.order_by("day_of_week", "period")
        self.fields["room"].queryset = Room.objects.order_by("building", "name")

    def save(self, actor=None):
        offering = self.cleaned_data["offering"]
        timeslot = self.cleaned_data["timeslot"]
        room = self.cleaned_data["room"]
        note = self.cleaned_data.get("note", "")
        try:
            return create_manual_entry(offering, timeslot, room, actor=actor, note=note)
        except ScheduleConflict as exc:
            raise forms.ValidationError(str(exc)) from exc


class TeacherAvailabilityForm(forms.Form):
    available_slots = forms.MultipleChoiceField(
        label="可排课时间",
        required=False,
        widget=forms.CheckboxSelectMultiple,
    )

    def __init__(self, *args, **kwargs):
        slot_choices = kwargs.pop("slot_choices")
        initial_ids = kwargs.pop("initial_ids")
        super().__init__(*args, **kwargs)
        self.fields["available_slots"].choices = slot_choices
        self.fields["available_slots"].initial = [str(slot_id) for slot_id in initial_ids]


class TeacherPermissionForm(forms.ModelForm):
    class Meta:
        model = Teacher
        fields = ["can_manage_schedule", "can_view_full_schedule", "can_edit_availability"]
        labels = {
            "can_manage_schedule": "允许手工排课",
            "can_view_full_schedule": "允许查看全校课表",
            "can_edit_availability": "允许维护个人可排课时间",
        }


class TeacherCreateForm(forms.ModelForm):
    username = forms.CharField(label="登录账号")
    password = forms.CharField(label="初始密码", widget=forms.PasswordInput)

    class Meta:
        model = Teacher
        fields = [
            "name",
            "title",
            "department",
            "max_hours_per_week",
            "can_manage_schedule",
            "can_view_full_schedule",
            "can_edit_availability",
        ]
        labels = {
            "name": "教师姓名",
            "title": "职称",
            "department": "所属院系",
            "max_hours_per_week": "每周最大课时",
            "can_manage_schedule": "允许手工排课",
            "can_view_full_schedule": "允许查看全校课表",
            "can_edit_availability": "允许编辑个人时间偏好",
        }

    def clean_username(self):
        username = self.cleaned_data["username"]
        user_model = get_user_model()
        if user_model.objects.filter(username=username).exists():
            raise forms.ValidationError("该登录账号已存在。")
        return username

    def save(self, commit=True):
        teacher = super().save(commit=False)
        if commit:
            with transaction.atomic():
                user = create_teacher_account(
                    username=self.cleaned_data["username"],
                    password=self.cleaned_data["password"],
                )
                teacher.user = user
                teacher.save()
                TeacherAvailability.objects.bulk_create(
                    [TeacherAvailability(teacher=teacher, timeslot=slot) for slot in Timeslot.objects.all()],
                    ignore_conflicts=True,
                )
        return teacher


class DepartmentForm(forms.ModelForm):
    class Meta:
        model = Department
        fields = ["name"]
        labels = {"name": "院系名称"}


class RoomForm(forms.ModelForm):
    class Meta:
        model = Room
        fields = ["name", "building", "room_type", "capacity"]
        labels = {
            "name": "教室名称",
            "building": "楼栋",
            "room_type": "教室类型",
            "capacity": "容量",
        }


class ClassGroupForm(forms.ModelForm):
    class Meta:
        model = ClassGroup
        fields = ["name", "department", "year", "size"]
        labels = {
            "name": "班级名称",
            "department": "所属院系",
            "year": "年级",
            "size": "人数",
        }


class CourseForm(forms.ModelForm):
    class Meta:
        model = Course
        fields = ["code", "name", "department", "weekly_sessions", "required_room_type"]
        labels = {
            "code": "课程编号",
            "name": "课程名称",
            "department": "开课院系",
            "weekly_sessions": "每周节次",
            "required_room_type": "教室要求",
        }


class CourseOfferingForm(forms.ModelForm):
    class Meta:
        model = CourseOffering
        fields = ["course", "teacher", "class_group", "required_sessions", "start_week", "end_week"]
        labels = {
            "course": "课程",
            "teacher": "授课教师",
            "class_group": "授课班级",
            "required_sessions": "本周节次",
            "start_week": "开始周",
            "end_week": "结束周",
        }
