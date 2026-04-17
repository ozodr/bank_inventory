from django.contrib import admin
from .models import Bank, Device, Inventory
from .models import UserProfile, LoginHistory


admin.site.register(Bank)
admin.site.register(Device)
admin.site.register(UserProfile)
admin.site.register(LoginHistory)