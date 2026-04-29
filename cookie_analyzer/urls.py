"""
URL-маршруты приложения cookie_analyzer.
Регистрирует функцию-представление index по корневому пути приложения.
"""
from django.urls import path
from . import views

app_name = 'cookie_analyzer'

urlpatterns = [
    # Корневой URL приложения — главная страница анализатора
    path('', views.index, name='index'),
]
