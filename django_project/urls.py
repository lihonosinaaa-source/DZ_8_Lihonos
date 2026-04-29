"""
Конфигурация URL-адресов проекта django_project.
Главный диспетчер URL: подключает админку и URL-маршруты приложений
'tasks' (общая часть ЛР4) и 'cookie_analyzer' (индивидуальная часть ЛР4).
"""
from django.contrib import admin
from django.urls import path, include

urlpatterns = [
    path('admin/', admin.site.urls),
    # Главная страница — приложение tasks (список задач)
    path('', include('tasks.urls')),
    # Приложение индивидуального задания — анализатор cookies
    path('cookies/', include('cookie_analyzer.urls')),
]
