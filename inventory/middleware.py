import time
from django.shortcuts import redirect
from django.conf import settings

class AutoLogoutMiddleware:
    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        if request.user.is_authenticated:
            last_activity = request.session.get('last_activity')
            timeout = getattr(settings, 'AUTO_LOGOUT_TIMEOUT', 15 * 60)  # 15 daqiqa

            if last_activity:
                elapsed = time.time() - last_activity
                if elapsed > timeout:
                    from django.contrib.auth import logout
                    logout(request)
                    return redirect('login')

            request.session['last_activity'] = time.time()

        return self.get_response(request)