from django import forms
from .models import Inventory
import re

class InventoryForm(forms.ModelForm):

    class Meta:
        model = Inventory
        exclude = ['operator', 'created_at']

    def clean_ip_address(self):
        ip = self.cleaned_data.get("ip_address")
        if not ip:  # bo'sh bo'lsa o'tkazib yuborish
            return ip
        pattern = r'^(\d{1,3}\.){3}\d{1,3}$'
        if not re.match(pattern, ip):
            raise forms.ValidationError("Noto'g'ri IP manzil! Masalan: 10.0.0.25")
        parts = ip.split(".")
        for part in parts:
            if int(part) > 255:
                raise forms.ValidationError("IP 0-255 oralig'ida bo'lishi kerak!")
        return ip