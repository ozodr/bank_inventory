from django.urls import path
from .views import dashboard
from . import views

urlpatterns = [
    path('', dashboard, name='dashboard'),
    path('search/', views.search, name='search'),
    path("reports/", views.reports, name="reports"),
    path("reports/word/", views.export_word, name="export_word"),
    path("edit/<int:id>/", views.edit_inventory, name="edit_inventory"),
    path("inventory/delete/<int:id>/", views.delete_inventory, name="delete_inventory"),
    path("profile/", views.profile, name="profile"),
    path("login-history/", views.login_history, name="login_history"),
    path("users/", views.manage_users, name="manage_users"),
    path("banks/", views.manage_banks, name="manage_banks"),
    path("banks/delete/<int:id>/", views.delete_bank, name="delete_bank"),
    path("devices/", views.manage_devices, name="manage_devices"),
    path("devices/delete/<int:id>/", views.delete_device, name="delete_device"),
]