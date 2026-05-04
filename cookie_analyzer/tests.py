"""
Автоматические тесты cookie_analyzer.
Покрывают тест-кейсы TC-02…TC-10 из ПМИ (ГОСТ 19.301-79).
TC-01, TC-11..TC-14 проверяются вручную (зависят от среды Replit / HTTPS).

Запуск:
    python manage.py test cookie_analyzer -v 2
"""
from django.test import TestCase, Client
from unittest.mock import patch

from cookie_analyzer.analyzer import (
    COOKIES, LEVEL_ORDER,
    analyze_cookie, analyze_all_cookies, count_by_category,
)


# ---------------------------------------------------------------------------
# TC-02  Доступность главной страницы
# ---------------------------------------------------------------------------
class TC02_MainPageAccessible(TestCase):
    """Главная страница возвращает HTTP 200 и ожидаемый заголовок."""

    def setUp(self):
        self.client = Client()

    def test_status_200(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 200,
                         "TC-02: ожидался HTTP 200")

    def test_content_type_html(self):
        response = self.client.get("/")
        self.assertIn("text/html", response["Content-Type"],
                      "TC-02: Content-Type должен быть text/html")

    def test_page_title_present(self):
        response = self.client.get("/")
        self.assertContains(response, "Анализатор безопасности cookies",
                            msg_prefix="TC-02: заголовок страницы не найден")

    def test_author_present(self):
        response = self.client.get("/")
        self.assertContains(response, "Лихонос П. Ю.",
                            msg_prefix="TC-02: ФИО автора не найдено")


# ---------------------------------------------------------------------------
# TC-03  Корректность алгоритма анализа — 16 угроз, верные счётчики
# ---------------------------------------------------------------------------
class TC03_AnalysisCorrectness(TestCase):
    """4 cookies × 7 правил → 16 угроз; распределение: 4/4/8."""

    def setUp(self):
        self.threats = analyze_all_cookies(COOKIES)
        self.counts  = count_by_category(self.threats)

    def test_total_threats_16(self):
        self.assertEqual(len(self.threats), 16,
                         "TC-03: ожидалось 16 угроз")

    def test_count_perekhvat(self):
        self.assertEqual(self.counts["Перехват"], 4,
                         "TC-03: Перехват ≠ 4")

    def test_count_dostup(self):
        self.assertEqual(self.counts["Доступ"], 4,
                         "TC-03: Доступ ≠ 4")

    def test_count_izmenenie(self):
        self.assertEqual(self.counts["Изменение"], 8,
                         "TC-03: Изменение ≠ 8")

    def test_page_shows_16(self):
        response = self.client.get("/")
        self.assertContains(response, "16",
                            msg_prefix="TC-03: число угроз не отображено")


# ---------------------------------------------------------------------------
# TC-04  Сортировка угроз по уровню опасности
# ---------------------------------------------------------------------------
class TC04_SortingByLevel(TestCase):
    """Список угроз отсортирован Критический → Высокий → Средний."""

    def setUp(self):
        self.threats = analyze_all_cookies(COOKIES)

    def test_no_lower_before_higher(self):
        level_index = {lvl: i for i, lvl in enumerate(LEVEL_ORDER)}
        for i in range(len(self.threats) - 1):
            a = level_index.get(self.threats[i]["level"], 99)
            b = level_index.get(self.threats[i + 1]["level"], 99)
            self.assertLessEqual(
                a, b,
                f"TC-04: нарушение порядка на позиции {i}: "
                f"{self.threats[i]['level']} → {self.threats[i+1]['level']}")

    def test_first_threat_critical(self):
        self.assertEqual(self.threats[0]["level"], "Критический",
                         "TC-04: первая угроза должна быть Критической")


# ---------------------------------------------------------------------------
# TC-05  Цветовая индикация уровней (CSS-классы)
# ---------------------------------------------------------------------------
class TC05_LevelColorClasses(TestCase):
    """HTML содержит CSS-классы для каждого уровня опасности."""

    def setUp(self):
        self.response = self.client.get("/")

    def test_class_critical(self):
        self.assertContains(self.response, "level-Критический",
                            msg_prefix="TC-05: CSS-класс level-Критический не найден")

    def test_class_high(self):
        self.assertContains(self.response, "level-Высокий",
                            msg_prefix="TC-05: CSS-класс level-Высокий не найден")

    def test_class_medium(self):
        self.assertContains(self.response, "level-Средний",
                            msg_prefix="TC-05: CSS-класс level-Средний не найден")


# ---------------------------------------------------------------------------
# TC-06  Круговая диаграмма встроена как base64 PNG
# ---------------------------------------------------------------------------
class TC06_PieChartEmbedded(TestCase):
    """Страница содержит круговую диаграмму (data:image/png;base64)."""

    def setUp(self):
        self.response = self.client.get("/")

    def test_pie_data_uri_present(self):
        self.assertContains(self.response, "data:image/png;base64",
                            msg_prefix="TC-06: base64 PNG не найден")

    def test_two_images_present(self):
        content = self.response.content.decode()
        count = content.count("data:image/png;base64")
        self.assertGreaterEqual(count, 2,
                                "TC-06/07: ожидалось минимум 2 PNG (пирог + гистограмма)")


# ---------------------------------------------------------------------------
# TC-07  Гистограмма — три столбца в заданном порядке
# ---------------------------------------------------------------------------
class TC07_BarChartLabels(TestCase):
    """Страница содержит метки трёх категорий для гистограммы."""

    def setUp(self):
        self.response = self.client.get("/")

    def test_categories_present(self):
        for cat in ("Перехват", "Доступ", "Изменение"):
            self.assertContains(self.response, cat,
                                msg_prefix=f"TC-07: категория «{cat}» не найдена")


# ---------------------------------------------------------------------------
# TC-08  analyze_cookie — каждая функция модуля отрабатывает корректно
# ---------------------------------------------------------------------------
class TC08_AnalyzerUnit(TestCase):
    """Юнит-тесты бизнес-логики analyzer.py (аналог ручной проверки TC-08)."""

    def test_secure_flag_raises_threat(self):
        cookie = {"name": "x", "secure": False, "httponly": True,
                  "samesite": "Strict", "domain": "x.com",
                  "max_age": 3600, "host_prefix": True}
        threats = analyze_cookie(cookie)
        levels  = [t["level"] for t in threats]
        self.assertIn("Критический", levels,
                      "TC-08: отсутствие Secure должно давать Критическую угрозу")

    def test_httponly_flag_raises_threat(self):
        cookie = {"name": "x", "secure": True, "httponly": False,
                  "samesite": "Strict", "domain": "x.com",
                  "max_age": 3600, "host_prefix": True}
        threats = analyze_cookie(cookie)
        cats = [t["category"] for t in threats]
        self.assertIn("Доступ", cats,
                      "TC-08: отсутствие HttpOnly должно давать угрозу Доступ")

    def test_perfect_cookie_no_threats(self):
        cookie = {"name": "__Host-good", "secure": True, "httponly": True,
                  "samesite": "Strict", "domain": "app.example.com",
                  "max_age": 3600, "host_prefix": True}
        threats = analyze_cookie(cookie)
        self.assertEqual(threats, [],
                         "TC-08: идеальная cookie не должна иметь угроз")


# ---------------------------------------------------------------------------
# TC-10  Устойчивость при пустом наборе COOKIES
# ---------------------------------------------------------------------------
class TC10_EmptyCookies(TestCase):
    """При COOKIES=[] страница загружается без ошибок, счётчики = 0."""

    def test_empty_cookies_no_exception(self):
        with patch("cookie_analyzer.views.COOKIES", []):
            response = self.client.get("/")
        self.assertEqual(response.status_code, 200,
                         "TC-10: при пустом COOKIES ожидался HTTP 200")

    def test_empty_cookies_zero_counts(self):
        with patch("cookie_analyzer.views.COOKIES", []):
            response = self.client.get("/")
        threats = analyze_all_cookies([])
        counts  = count_by_category(threats)
        self.assertEqual(len(threats), 0,
                         "TC-10: при пустом COOKIES список угроз должен быть пуст")
        self.assertEqual(sum(counts.values()), 0,
                         "TC-10: при пустом COOKIES все счётчики должны быть 0")
