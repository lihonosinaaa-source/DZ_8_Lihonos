"""
URL-маршруты приложения tasks (общая часть ЛР4).
Регистрирует представление index по корневому пути приложения.
"""
from django.urls import path
from . import views

app_name = 'tasks'

urlpatterns = [
    # Корневой URL приложения возвращает страницу со списком задач
    path('', views.index, name='index'),
]
