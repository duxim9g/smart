import re

from django import forms
from django.contrib import messages
from django.contrib.auth import login, logout
from django.contrib.auth.decorators import login_required
from django.http import Http404, HttpRequest, HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_POST

from .forms import (
    ClassGroupForm,
    CourseForm,
    CourseOfferingForm,
    DepartmentForm,
    LoginForm,
    ManualScheduleForm,
    RoomForm,
    TeacherAvailabilityForm,
    TeacherCreateForm,
    TeacherPermissionForm,
)
from .models import (
    ClassGroup,
    Course,
    CourseOffering,
    Department,
    Room,
    ScheduleEntry,
    Teacher,
    TeacherAvailability,
    Timeslot,
)
from .services import (
    build_delete_guards,
    build_room_schedule_map,
    collect_dashboard_metrics,
    collect_schedule_diagnostics,
    delete_manual_entry,
    generate_schedule,
    get_timeslot_dimensions,
    build_class_schedule_map,
    build_teacher_schedule_map,
    update_manual_entry,
    update_teacher_availability,
)


def _compact_search_text(value: str) -> str:
    return re.sub(r"\s+", "", value or "").casefold()


def _find_name_matches(queryset, keyword: str):
    compact_keyword = _compact_search_text(keyword)
    if not compact_keyword:
        return []
    matches = []
    for item in queryset:
        compact_name = _compact_search_text(item.name)
        if compact_keyword in compact_name or compact_name in compact_keyword:
            matches.append(item)
    return matches


def _build_single_timetable_query(filters, days, periods):
    def build_class_matrix(group, class_schedule_map):
        matrix = {}
        for day in days:
            matrix[day] = {}
            for period in periods:
                entry = class_schedule_map.get(group.id, {}).get(day, {}).get(period)
                matrix[day][period] = [entry] if entry else []
        return matrix

    selected_section = None
    query_error = ""
    active_queries = [key for key, value in filters.items() if value]

    if len(active_queries) > 1:
        return None, "查看课表时请一次只查询一种对象：班级、教师或教室。"

    if filters["class_name"]:
        class_groups = _find_name_matches(
            ClassGroup.objects.select_related("department"),
            filters["class_name"],
        )
        if not class_groups:
            query_error = "没有找到匹配的班级课表，请检查班级名称。"
        elif len(class_groups) > 1:
            query_error = "匹配到多个班级，请输入更完整的班级名称。"
        else:
            group = class_groups[0]
            selected_section = {
                "type": "class",
                "title": "班级课表",
                "name": group.name,
                "meta": group.department.name,
                "matrix": build_class_matrix(group, build_class_schedule_map()),
            }
    elif filters["teacher_name"]:
        teachers = _find_name_matches(
            Teacher.objects.select_related("department"),
            filters["teacher_name"],
        )
        if not teachers:
            query_error = "没有找到匹配的教师课表，请检查教师姓名。"
        elif len(teachers) > 1:
            query_error = "匹配到多位教师，请输入更完整的教师姓名。"
        else:
            teacher = teachers[0]
            selected_section = {
                "type": "teacher",
                "title": "教师课表",
                "name": teacher.name,
                "meta": teacher.department.name,
                "matrix": build_teacher_schedule_map(teacher),
            }
    elif filters["room_name"]:
        rooms = _find_name_matches(
            Room.objects.all().order_by("building", "name"),
            filters["room_name"],
        )
        if not rooms:
            query_error = "没有找到匹配的教室课表，请检查教室名称。"
        elif len(rooms) > 1:
            query_error = "匹配到多个教室，请输入更完整的教室名称。"
        else:
            room = rooms[0]
            selected_section = {
                "type": "room",
                "title": "教室课表",
                "name": room.name,
                "meta": f"{room.building} / 容量 {room.capacity}",
                "matrix": build_room_schedule_map(room),
            }

    return selected_section, query_error


def _redirect_for_user(request: HttpRequest) -> HttpResponse:
    if not request.user.is_authenticated:
        return redirect("scheduler:login")
    if request.user.is_staff:
        return redirect("scheduler:admin_dashboard")
    if hasattr(request.user, "teacher_profile"):
        return redirect("scheduler:teacher_dashboard")
    messages.error(request, "当前账号没有绑定系统角色，请联系管理员。")
    logout(request)
    return redirect("scheduler:login")


def _require_staff(request: HttpRequest):
    if not request.user.is_authenticated:
        return redirect("scheduler:login")
    if not request.user.is_staff:
        messages.error(request, "当前页面仅对管理员开放。")
        return redirect("scheduler:teacher_dashboard")
    return None


def _get_teacher_or_redirect(request: HttpRequest):
    if not request.user.is_authenticated:
        return None, redirect("scheduler:login")
    if request.user.is_staff and not hasattr(request.user, "teacher_profile"):
        return None, redirect("scheduler:admin_dashboard")
    try:
        teacher = request.user.teacher_profile
    except Teacher.DoesNotExist:
        messages.error(request, "当前账号未绑定教师信息。")
        return None, redirect("scheduler:login")
    return teacher, None


def home(request: HttpRequest) -> HttpResponse:
    return _redirect_for_user(request)


def login_view(request: HttpRequest) -> HttpResponse:
    if request.user.is_authenticated:
        return _redirect_for_user(request)

    form = LoginForm(request.POST or None)
    if request.method == "POST" and form.is_valid():
        user = form.cleaned_data["user"]
        login(request, user)
        if form.cleaned_data["role"] == "admin":
            messages.success(request, "管理员登录成功，已进入运营后台。")
            return redirect("scheduler:admin_dashboard")
        messages.success(request, "教师登录成功，已进入个人工作台。")
        return redirect("scheduler:teacher_dashboard")
    return render(request, "scheduler/login.html", {"form": form})


@login_required
def logout_view(request: HttpRequest) -> HttpResponse:
    logout(request)
    return redirect("scheduler:login")


@login_required
def admin_dashboard(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    metrics = collect_dashboard_metrics()
    diagnostics = collect_schedule_diagnostics()
    days, periods, day_labels = get_timeslot_dimensions()
    class_groups = list(ClassGroup.objects.select_related("department"))
    schedule_map = build_class_schedule_map()

    context = {
        "active_nav": "dashboard",
        "metrics": metrics,
        "diagnostics": diagnostics,
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "class_groups": class_groups[:3],
        "schedule_map": schedule_map,
        "teachers": Teacher.objects.select_related("department")[:6],
    }
    return render(request, "scheduler/admin_dashboard.html", context)


@login_required
def admin_teaching_tasks(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    edit_task = None
    task_id = request.GET.get("edit") or request.POST.get("task_id")
    if task_id:
        edit_task = get_object_or_404(
            CourseOffering.objects.select_related("course", "teacher", "class_group"),
            pk=task_id,
        )

    task_form = CourseOfferingForm(instance=edit_task)

    if request.method == "POST":
        action = request.POST.get("action", "save_task")
        if action == "save_task":
            task_form = CourseOfferingForm(request.POST, instance=edit_task)
            if task_form.is_valid():
                task_form.save()
                messages.success(request, "教学任务已保存。")
                return redirect("scheduler:admin_teaching_tasks")
            messages.error(request, "教学任务保存失败，请检查填写内容。")
        elif action == "delete_task":
            task = get_object_or_404(CourseOffering, pk=request.POST.get("task_id"))
            guard = build_delete_guards([], [], [], [], [task])["offerings"][task.id]
            if guard["blocked"]:
                messages.error(request, f"删除失败：该教学任务仍关联 {guard['summary']}。")
            else:
                task.delete()
                messages.success(request, "教学任务已删除。")
            return redirect("scheduler:admin_teaching_tasks")
        elif action == "bulk_delete":
            task_ids = request.POST.getlist("task_ids")
            deleted_count = 0
            blocked_count = 0
            for task in CourseOffering.objects.filter(id__in=task_ids):
                guard = build_delete_guards([], [], [], [], [task])["offerings"][task.id]
                if guard["blocked"]:
                    blocked_count += 1
                    continue
                task.delete()
                deleted_count += 1
            if deleted_count:
                messages.success(request, f"已删除 {deleted_count} 条教学任务。")
            if blocked_count:
                messages.warning(request, f"有 {blocked_count} 条教学任务因已排课而未删除。")
            return redirect("scheduler:admin_teaching_tasks")

    filters = {
        "class_name": request.GET.get("class_name", "").strip(),
        "course_name": request.GET.get("course_name", "").strip(),
        "teacher_name": request.GET.get("teacher_name", "").strip(),
    }
    teaching_tasks = CourseOffering.objects.select_related(
        "course",
        "teacher",
        "class_group",
        "class_group__department",
    ).order_by("class_group__name", "course__name")
    if filters["class_name"]:
        teaching_tasks = teaching_tasks.filter(class_group__name__icontains=filters["class_name"])
    if filters["course_name"]:
        teaching_tasks = teaching_tasks.filter(course__name__icontains=filters["course_name"])
    if filters["teacher_name"]:
        teaching_tasks = teaching_tasks.filter(teacher__name__icontains=filters["teacher_name"])
    delete_guards = build_delete_guards([], [], [], [], teaching_tasks)["offerings"]

    context = {
        "active_nav": "teaching_tasks",
        "filters": filters,
        "teaching_tasks": teaching_tasks,
        "task_count": teaching_tasks.count(),
        "task_form": task_form,
        "edit_task": edit_task,
        "delete_guards": delete_guards,
    }
    return render(request, "scheduler/admin_teaching_tasks.html", context)


@login_required
def admin_schedule_center(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    edit_entry = None
    edit_entry_id = request.GET.get("edit") or request.POST.get("entry_id")
    if edit_entry_id:
        edit_entry = get_object_or_404(
            ScheduleEntry.objects.select_related(
                "offering__course",
                "offering__teacher",
                "offering__class_group",
                "room",
                "timeslot",
            ),
            pk=edit_entry_id,
        )

    manual_initial = None
    if edit_entry and request.method != "POST":
        manual_initial = {
            "offering": edit_entry.offering_id,
            "timeslot": edit_entry.timeslot_id,
            "room": edit_entry.room_id,
            "note": "管理员调整排课",
        }
    manual_form = ManualScheduleForm(prefix="admin_manual", initial=manual_initial)

    if request.method == "POST":
        action = request.POST.get("action", "generate")
        if action == "generate":
            result = generate_schedule(actor=request.user)
            if result.unscheduled:
                messages.warning(request, f"自动排课已完成，但仍有 {len(result.unscheduled)} 个节次未排入。")
            else:
                messages.success(request, "自动排课已完成，所有开课任务均已写入课表。")
            return redirect("scheduler:admin_schedule")
        if action == "manual":
            manual_form = ManualScheduleForm(request.POST, prefix="admin_manual")
            if manual_form.is_valid():
                try:
                    if edit_entry:
                        update_manual_entry(
                            edit_entry,
                            offering=manual_form.cleaned_data["offering"],
                            timeslot=manual_form.cleaned_data["timeslot"],
                            room=manual_form.cleaned_data["room"],
                            actor=request.user,
                            note=manual_form.cleaned_data.get("note", ""),
                        )
                        messages.success(request, "排课记录已调整。")
                    else:
                        manual_form.save(actor=request.user)
                        messages.success(request, "手动排课已保存。")
                    return redirect("scheduler:admin_schedule")
                except forms.ValidationError as exc:
                    for error in exc.messages:
                        manual_form.add_error(None, error)
            messages.error(request, "排课操作未提交成功，请检查排课信息。")
        elif action == "delete_entry":
            entry = get_object_or_404(
                ScheduleEntry.objects.select_related(
                    "offering__course",
                    "offering__teacher",
                    "offering__class_group",
                    "room",
                    "timeslot",
                ),
                pk=request.POST.get("entry_id"),
            )
            delete_manual_entry(entry, actor=request.user, note="管理员删除排课记录")
            messages.success(request, "排课记录已删除。")
            return redirect("scheduler:admin_schedule")

    metrics = collect_dashboard_metrics()
    diagnostics = collect_schedule_diagnostics()
    days, periods, day_labels = get_timeslot_dimensions()
    filters = {
        "class_name": request.GET.get("class_name", "").strip(),
        "course_name": request.GET.get("course_name", "").strip(),
        "teacher_name": request.GET.get("teacher_name", "").strip(),
        "room_name": request.GET.get("room_name", "").strip(),
        "day_of_week": request.GET.get("day_of_week", "").strip(),
        "period": request.GET.get("period", "").strip(),
    }
    schedule_entries = ScheduleEntry.objects.select_related(
        "offering__course",
        "offering__teacher",
        "offering__class_group",
        "room",
        "timeslot",
    ).order_by(
        "timeslot__day_of_week",
        "timeslot__period",
        "offering__class_group__name",
        "offering__course__name",
    )
    if filters["class_name"]:
        schedule_entries = schedule_entries.filter(offering__class_group__name__icontains=filters["class_name"])
    if filters["course_name"]:
        schedule_entries = schedule_entries.filter(offering__course__name__icontains=filters["course_name"])
    if filters["teacher_name"]:
        schedule_entries = schedule_entries.filter(offering__teacher__name__icontains=filters["teacher_name"])
    if filters["room_name"]:
        schedule_entries = schedule_entries.filter(room__name__icontains=filters["room_name"])
    if filters["day_of_week"]:
        schedule_entries = schedule_entries.filter(timeslot__day_of_week=filters["day_of_week"])
    if filters["period"]:
        schedule_entries = schedule_entries.filter(timeslot__period=filters["period"])

    context = {
        "active_nav": "schedule",
        "metrics": metrics,
        "diagnostics": diagnostics,
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "class_groups": ClassGroup.objects.select_related("department"),
        "schedule_map": build_class_schedule_map(),
        "schedule_entries": schedule_entries,
        "schedule_entry_count": schedule_entries.count(),
        "filters": filters,
        "manual_form": manual_form,
        "edit_entry": edit_entry,
    }
    return render(request, "scheduler/admin_schedule.html", context)


@login_required
def admin_timetable_view(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    days, periods, day_labels = get_timeslot_dimensions()
    filters = {
        "class_name": request.GET.get("class_name", "").strip(),
        "teacher_name": request.GET.get("teacher_name", "").strip(),
        "room_name": request.GET.get("room_name", "").strip(),
    }
    selected_section, query_error = _build_single_timetable_query(filters, days, periods)

    context = {
        "active_nav": "timetable",
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "filters": filters,
        "selected_section": selected_section,
        "query_error": query_error,
    }
    return render(request, "scheduler/admin_timetable.html", context)


@login_required
def teacher_timetable_view(request: HttpRequest) -> HttpResponse:
    teacher, redirect_response = _get_teacher_or_redirect(request)
    if redirect_response:
        return redirect_response
    if not teacher.can_view_full_schedule:
        messages.error(request, "管理员尚未为你开启课表查询权限。")
        return redirect("scheduler:teacher_dashboard")

    days, periods, day_labels = get_timeslot_dimensions()
    filters = {
        "class_name": request.GET.get("class_name", "").strip(),
        "teacher_name": request.GET.get("teacher_name", "").strip(),
        "room_name": request.GET.get("room_name", "").strip(),
    }
    selected_section, query_error = _build_single_timetable_query(filters, days, periods)

    context = {
        "active_nav": "teacher_timetable",
        "teacher": teacher,
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "filters": filters,
        "selected_section": selected_section,
        "query_error": query_error,
    }
    return render(request, "scheduler/teacher_timetable.html", context)


@login_required
def admin_free_rooms(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    days, periods, day_labels = get_timeslot_dimensions()
    filters = {
        "room_name": request.GET.get("room_name", "").strip(),
        "day_of_week": request.GET.get("day_of_week", "").strip(),
        "period": request.GET.get("period", "").strip(),
    }

    rooms = Room.objects.all().order_by("building", "name")
    if filters["room_name"]:
        rooms = rooms.filter(name__icontains=filters["room_name"])

    available_rooms = Room.objects.none()
    selected_label = ""
    if filters["day_of_week"] and filters["period"]:
        occupied_ids = set(
            ScheduleEntry.objects.filter(
                timeslot__day_of_week=filters["day_of_week"],
                timeslot__period=filters["period"],
            ).values_list("room_id", flat=True)
        )
        available_rooms = rooms.exclude(id__in=occupied_ids)
        selected_label = f"{day_labels.get(int(filters['day_of_week']))} 第{filters['period']}节"

    context = {
        "active_nav": "free_rooms",
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "filters": filters,
        "available_rooms": available_rooms,
        "selected_label": selected_label,
    }
    return render(request, "scheduler/admin_free_rooms.html", context)


def _build_data_forms(post_data=None):
    return {
        "teachers": TeacherCreateForm(post_data if post_data and post_data.get("entity") == "teachers" else None),
        "departments": DepartmentForm(post_data if post_data and post_data.get("entity") == "departments" else None),
        "rooms": RoomForm(post_data if post_data and post_data.get("entity") == "rooms" else None),
        "classes": ClassGroupForm(post_data if post_data and post_data.get("entity") == "classes" else None),
        "courses": CourseForm(post_data if post_data and post_data.get("entity") == "courses" else None),
        "offerings": CourseOfferingForm(post_data if post_data and post_data.get("entity") == "offerings" else None),
    }


@login_required
def admin_data_hub(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    forms = _build_data_forms(request.POST if request.method == "POST" else None)
    active_entity = request.POST.get("entity") if request.method == "POST" else "teachers"

    if request.method == "POST":
        form = forms.get(active_entity)
        if form is None:
            raise Http404("未知的数据模块。")
        if form.is_valid():
            form.save()
            messages.success(request, "数据已保存，系统模块已同步更新。")
            return redirect("scheduler:admin_data")
        messages.error(request, "表单校验失败，请检查必填项与重复数据。")

    departments = Department.objects.all()
    teachers = Teacher.objects.select_related("department", "user")
    rooms = Room.objects.all()
    classes = ClassGroup.objects.select_related("department")
    courses = Course.objects.select_related("department")
    offerings = CourseOffering.objects.select_related("course", "teacher", "class_group")
    delete_guards = build_delete_guards(departments, rooms, classes, courses, offerings)

    context = {
        "active_nav": "data",
        "active_entity": active_entity,
        "forms": forms,
        "departments": departments,
        "teachers": teachers,
        "rooms": rooms,
        "classes": classes,
        "courses": courses,
        "offerings": offerings,
        "delete_guards": delete_guards,
    }
    return render(request, "scheduler/admin_data.html", context)


@login_required
@require_POST
def admin_delete_entity(request: HttpRequest, entity: str, pk: int) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    entity_map = {
        "departments": Department,
        "rooms": Room,
        "classes": ClassGroup,
        "courses": Course,
        "offerings": CourseOffering,
    }
    model_class = entity_map.get(entity)
    if model_class is None:
        raise Http404("不支持删除该模块。")

    obj = get_object_or_404(model_class, pk=pk)
    guard = build_delete_guards(
        [obj] if entity == "departments" else [],
        [obj] if entity == "rooms" else [],
        [obj] if entity == "classes" else [],
        [obj] if entity == "courses" else [],
        [obj] if entity == "offerings" else [],
    )[entity][obj.id]
    if guard["blocked"]:
        messages.error(request, f"删除失败：该记录仍关联 {guard['summary']}，请先处理相关数据。")
        return redirect("scheduler:admin_data")
    obj.delete()
    messages.success(request, "记录已删除。")
    return redirect("scheduler:admin_data")


@login_required
def admin_permissions(request: HttpRequest) -> HttpResponse:
    redirect_response = _require_staff(request)
    if redirect_response:
        return redirect_response

    if request.method == "POST":
        teacher = get_object_or_404(Teacher, pk=request.POST.get("teacher_id"))
        form = TeacherPermissionForm(request.POST, instance=teacher)
        if form.is_valid():
            form.save()
            messages.success(request, f"已更新 {teacher.name} 的系统权限。")
            return redirect("scheduler:admin_permissions")
        messages.error(request, "权限更新失败，请检查提交内容。")

    permission_forms = [
        (teacher, TeacherPermissionForm(instance=teacher))
        for teacher in Teacher.objects.select_related("department", "user")
    ]
    context = {
        "active_nav": "permissions",
        "permission_forms": permission_forms,
    }
    return render(request, "scheduler/admin_permissions.html", context)


@login_required
def teacher_dashboard(request: HttpRequest) -> HttpResponse:
    teacher, redirect_response = _get_teacher_or_redirect(request)
    if redirect_response:
        return redirect_response

    days, periods, day_labels = get_timeslot_dimensions()
    slot_choices = [(str(slot.id), str(slot)) for slot in Timeslot.objects.all()]
    available_ids = list(
        TeacherAvailability.objects.filter(teacher=teacher).values_list("timeslot_id", flat=True)
    )

    manual_form = ManualScheduleForm(prefix="manual", teacher=teacher)
    availability_form = TeacherAvailabilityForm(
        prefix="availability",
        slot_choices=slot_choices,
        initial_ids=available_ids,
    )

    if request.method == "POST":
        action = request.POST.get("action")
        if action == "manual":
            manual_form = ManualScheduleForm(request.POST, prefix="manual", teacher=teacher)
            if not teacher.can_manage_schedule:
                messages.error(request, "管理员尚未为你开启手工排课权限。")
            elif manual_form.is_valid():
                try:
                    manual_form.save(actor=request.user)
                    messages.success(request, "手工排课已写入系统。")
                    return redirect("scheduler:teacher_dashboard")
                except forms.ValidationError as exc:
                    for error in exc.messages:
                        manual_form.add_error(None, error)
        elif action == "availability":
            availability_form = TeacherAvailabilityForm(
                request.POST,
                prefix="availability",
                slot_choices=slot_choices,
                initial_ids=available_ids,
            )
            if not teacher.can_edit_availability:
                messages.error(request, "管理员尚未为你开启时间偏好维护权限。")
            elif availability_form.is_valid():
                update_teacher_availability(teacher, availability_form.cleaned_data["available_slots"])
                messages.success(request, "个人可排课时间已更新。")
                return redirect("scheduler:teacher_dashboard")

    schedule_map = build_teacher_schedule_map(teacher)
    entries = ScheduleEntry.objects.filter(offering__teacher=teacher).select_related(
        "offering__course",
        "offering__class_group",
        "room",
        "timeslot",
    )
    scheduled = entries.count()
    required = sum(
        offering.required_sessions or offering.course.weekly_sessions
        for offering in CourseOffering.objects.filter(teacher=teacher).select_related("course")
    )

    context = {
        "active_nav": "teacher_dashboard",
        "teacher": teacher,
        "days": days,
        "periods": periods,
        "day_labels": day_labels,
        "manual_form": manual_form,
        "availability_form": availability_form,
        "schedule_map": schedule_map,
        "entries": entries,
        "available_ids": set(available_ids),
        "stats": {
            "scheduled": scheduled,
            "required": required,
            "completion": round((scheduled / required) * 100, 1) if required else 0,
            "available_slots": len(available_ids),
        },
    }
    return render(request, "scheduler/teacher_dashboard.html", context)


@login_required
@require_POST
def teacher_delete_entry(request: HttpRequest, pk: int) -> HttpResponse:
    teacher, redirect_response = _get_teacher_or_redirect(request)
    if redirect_response:
        return redirect_response
    if not teacher.can_manage_schedule:
        messages.error(request, "管理员尚未为你开启手工调课权限。")
        return redirect("scheduler:teacher_dashboard")

    entry = get_object_or_404(
        ScheduleEntry.objects.select_related("offering__teacher"),
        pk=pk,
        offering__teacher=teacher,
    )
    delete_manual_entry(entry, actor=request.user)
    messages.success(request, "该排课记录已撤销。")
    return redirect("scheduler:teacher_dashboard")
