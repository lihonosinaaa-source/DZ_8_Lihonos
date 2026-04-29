"""
Модуль анализа безопасности cookies.
Содержит чистую бизнес-логику (адаптировано из исходного скрипта ЛР1):
правила проверки атрибутов cookies и формирование списка угроз.
Логика отделена от Django-представления, чтобы её удобно было
переиспользовать (например, в скриптах командной строки или тестах).
"""
from __future__ import annotations
from typing import Any


# Исходные данные: список анализируемых cookies с их атрибутами.
# Эти значения соответствуют примеру из ЛР1 и могут быть изменены
# для проверки правил безопасности на собственных данных.
COOKIES: list[dict[str, Any]] = [
    {
        "name": "session_id", "secure": False, "httponly": False,
        "samesite": None, "domain": ".example.com",
        "max_age": None, "host_prefix": False,
    },
    {
        "name": "user_token", "secure": True, "httponly": True,
        "samesite": "Strict", "domain": "app.example.com",
        "max_age": 70 * 70 * 24 * 365, "host_prefix": False,
    },
    {
        "name": "tracking_id", "secure": False, "httponly": False,
        "samesite": "None", "domain": ".example.com",
        "max_age": None, "host_prefix": False,
    },
    {
        "name": "__Host-csrf", "secure": True, "httponly": True,
        "samesite": "Strict", "domain": "app.example.com",
        "max_age": 3600, "host_prefix": True,
    },
]

# Порядок уровней опасности (используется для сортировки)
LEVEL_ORDER = ["Критический", "Высокий", "Средний", "Низкий"]


def _add_threat(threats: list[dict[str, str]], cookie: dict[str, Any],
                category: str, threat: str, level: str,
                recommendation: str) -> None:
    """Добавляет запись об угрозе в общий список."""
    threats.append({
        "cookie": cookie["name"],
        "category": category,
        "threat": threat,
        "level": level,
        "recommendation": recommendation,
    })


def analyze_cookie(cookie: dict[str, Any]) -> list[dict[str, str]]:
    """Анализирует одну cookie на наличие уязвимостей безопасности."""
    threats: list[dict[str, str]] = []

    # Проверка 1: отсутствие флага Secure -> риск перехвата по HTTP
    if not cookie["secure"]:
        _add_threat(threats, cookie, "Перехват",
                    "Cookie может быть перехвачена при передаче по HTTP",
                    "Критический", "Добавить флаг Secure")

    # Проверка 2: неправильный SameSite -> риск CSRF-атак
    if cookie["samesite"] is None or cookie["samesite"] == "None":
        _add_threat(threats, cookie, "Перехват",
                    "Cookie может передаваться при межсайтовых запросах",
                    "Высокий", "Использовать SameSite=Lax или Strict")

    # Проверка 3: отсутствие HttpOnly -> риск кражи через XSS
    if not cookie["httponly"]:
        _add_threat(threats, cookie, "Доступ",
                    "Cookie доступна через JavaScript при XSS-атаке",
                    "Критический", "Добавить флаг HttpOnly")

    # Проверка 4: domain начинается с точки -> доступ для всех поддоменов
    if cookie["domain"].startswith("."):
        _add_threat(threats, cookie, "Доступ",
                    "Cookie доступна всем поддоменам",
                    "Средний", "Указать точный домен без точки в начале")

    # Проверка 5: отсутствие префикса __Host- -> недостаточная защита
    if not cookie["host_prefix"]:
        _add_threat(threats, cookie, "Изменение",
                    "Cookie не использует защитный префикс __Host-",
                    "Высокий", "Использовать имя cookie с префиксом __Host-")

    # Проверка 6: отсутствие и Secure, и HttpOnly -> риск MitM-атак
    if not cookie["secure"] and not cookie["httponly"]:
        _add_threat(threats, cookie, "Изменение",
                    "Cookie можно подменить через Man-in-the-Middle",
                    "Критический", "Добавить Secure и HttpOnly")

    # Проверка 7: срок жизни cookie (бесконечный или слишком долгий)
    month = 60 * 60 * 24 * 30
    if cookie["max_age"] is None:
        _add_threat(threats, cookie, "Изменение",
                    "Cookie не имеет заданного срока жизни",
                    "Средний", "Установить max_age или expires")
    elif cookie["max_age"] > month:
        _add_threat(threats, cookie, "Изменение",
                    "Cookie хранится слишком долго",
                    "Средний", "Сократить срок хранения cookie")

    return threats


def analyze_all_cookies(
        cookies_list: list[dict[str, Any]]) -> list[dict[str, str]]:
    """Анализирует все cookies и возвращает отсортированный список угроз."""
    all_threats: list[dict[str, str]] = []
    for cookie in cookies_list:
        all_threats.extend(analyze_cookie(cookie))
    # Сортировка по уровню опасности (критические выше) и по категории
    level_index = {lvl: i for i, lvl in enumerate(LEVEL_ORDER)}
    all_threats.sort(
        key=lambda t: (level_index.get(t["level"], 99), t["category"]))
    # Нумерация (поле "n") добавляется после сортировки
    for i, t in enumerate(all_threats, start=1):
        t["n"] = i
    return all_threats


def count_by_category(threats: list[dict[str, str]]) -> dict[str, int]:
    """Подсчитывает количество угроз по категориям."""
    counts = {"Перехват": 0, "Доступ": 0, "Изменение": 0}
    for t in threats:
        counts[t["category"]] = counts.get(t["category"], 0) + 1
    return counts
