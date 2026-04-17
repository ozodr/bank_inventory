from django.shortcuts import render, redirect
from django.contrib.auth import authenticate, login, logout
from inventory.models import LoginHistory


def login_view(request):
    # Allaqachon kirgan bo'lsa dashboard ga yo'naltir
    if request.user.is_authenticated:
        return redirect("dashboard")

    if request.method == "POST":
        username = request.POST.get("username")
        password = request.POST.get("password")
        user = authenticate(request, username=username, password=password)

        if user is not None:
            login(request, user)
            ip = request.META.get('HTTP_X_FORWARDED_FOR', request.META.get('REMOTE_ADDR'))
            LoginHistory.objects.create(user=user, ip_address=ip)
            return redirect("dashboard")
        else:
            return render(request, "login.html", {"error": True})

    return render(request, "login.html")


def logout_view(request):
    logout(request)
    return redirect('login')