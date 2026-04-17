from django.db import models
from django.contrib.auth.models import User


# Bank nomlari
class Bank(models.Model):

    name = models.CharField(max_length=200)

    def __str__(self):
        return self.name


# Qurilmalar ro'yxati
class Device(models.Model):

    name = models.CharField(max_length=200)

    def __str__(self):
        return self.name


# Asosiy inventar jadvali
class Inventory(models.Model):
    bank = models.ForeignKey(Bank, on_delete=models.CASCADE)
    floor_number = models.CharField(max_length=100, blank=True, default="")
    device = models.ForeignKey(Device, on_delete=models.CASCADE)
    model_name = models.CharField(max_length=200, blank=True, default="")
    room_number = models.CharField(max_length=100, blank=True, default="")
    desk_number = models.CharField(max_length=100, blank=True, default="")
    port_number = models.CharField(max_length=100, blank=True, default="")
    serial_number = models.CharField(max_length=200, blank=True, default="")
    ip_address = models.CharField(max_length=50,null=True, blank=True)
    operator = models.ForeignKey(User, on_delete=models.CASCADE)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.device} - {self.room_number}"

class UserProfile(models.Model):
    ROLE_CHOICES = [
        ('admin', 'Admin'),
        ('operator', 'Operator'),
    ]
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='profile')
    first_name = models.CharField(max_length=100, blank=True)
    last_name = models.CharField(max_length=100, blank=True)
    lavozim = models.CharField(max_length=100, blank=True)
    role = models.CharField(max_length=20, choices=ROLE_CHOICES, default='operator')

    def __str__(self):
        return f"{self.user.username} - {self.role}"

class LoginHistory(models.Model):
    user = models.ForeignKey(User, on_delete=models.CASCADE)
    login_time = models.DateTimeField(auto_now_add=True)
    ip_address = models.GenericIPAddressField(null=True, blank=True)

    def __str__(self):
        return f"{self.user.username} - {self.login_time}"