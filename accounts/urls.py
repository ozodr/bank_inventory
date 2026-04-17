from django.urls import path

from . import views
from .views import login_view
from .views import logout_view

urlpatterns = [

    path('', login_view, name="login"),
    path("logout/", views.logout_view, name="logout"),

]