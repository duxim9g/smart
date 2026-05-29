from django.urls import path

from . import views


app_name = "scheduler"

urlpatterns = [
    path("", views.home, name="home"),
    path("login/", views.login_view, name="login"),
    path("logout/", views.logout_view, name="logout"),
    path("admin/dashboard/", views.admin_dashboard, name="admin_dashboard"),
    path("admin/teaching-tasks/", views.admin_teaching_tasks, name="admin_teaching_tasks"),
    path("admin/schedule/", views.admin_schedule_center, name="admin_schedule"),
    path("admin/timetable/", views.admin_timetable_view, name="admin_timetable"),
    path("admin/free-rooms/", views.admin_free_rooms, name="admin_free_rooms"),
    path("admin/data/", views.admin_data_hub, name="admin_data"),
    path("admin/data/<str:entity>/<int:pk>/delete/", views.admin_delete_entity, name="admin_delete_entity"),
    path("admin/permissions/", views.admin_permissions, name="admin_permissions"),
    path("teacher/dashboard/", views.teacher_dashboard, name="teacher_dashboard"),
    path("teacher/timetable/", views.teacher_timetable_view, name="teacher_timetable"),
    path("teacher/schedule/<int:pk>/delete/", views.teacher_delete_entry, name="teacher_delete_entry"),
]
