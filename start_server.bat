@echo off
cd C:\Users\user\Desktop\projects\Bank
call .venv\Scripts\activate
python manage.py runserver 0.0.0.0:8000
pause