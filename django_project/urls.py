"""
Конфигурация URL-адресов проекта django_project.
Главный диспетчер маршрутов: подключает админку Django и URL-маршруты
приложения cookie_analyzer (индивидуальная часть ЛР4 — компонент
интеграции с веб-интерфейсом, реализующий анализ безопасности cookies).
"""
from django.contrib import admin
from django.urls import path, include

urlpatterns = [
    path('admin/', admin.site.urls),
    # Корневой URL ведёт на приложение анализатора cookies
    path('', include('cookie_analyzer.urls')),
]
