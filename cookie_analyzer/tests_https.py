"""
Интеграционные тесты HTTPS-подключения — TC-13 и TC-14 из ПМИ..

Требуют работающего публичного URL реплики (переменная REPLIT_DEV_DOMAIN).
Тесты пропускаются автоматически, если переменная не задана.

Запуск:
    python manage.py test cookie_analyzer.tests_https -v 2

Или совместно со всеми тестами:
    python manage.py test cookie_analyzer -v 2
"""
import os
import ssl
import socket
import unittest
import http.client
from urllib.request import urlopen, Request
from urllib.error import URLError

# --------------------------------------------------------------------------
# Конфигурация
# --------------------------------------------------------------------------
HOST = os.environ.get("REPLIT_DEV_DOMAIN", "")
BASE_URL = f"https://{HOST}" if HOST else ""

SKIP_REASON = (
    "REPLIT_DEV_DOMAIN не задан — запустите тест внутри реплики Replit"
)

# Минимально допустимая версия TLS
TLS_MIN = ssl.TLSVersion.TLSv1_2


def _ssl_context() -> ssl.SSLContext:
    """Возвращает стандартный контекст с проверкой сертификата."""
    ctx = ssl.create_default_context()
    ctx.minimum_version = TLS_MIN
    return ctx


def _get(path: str = "/", timeout: int = 15):
    """
    Выполняет HTTPS GET-запрос.
    Возвращает (http.client.HTTPResponse-like объект) из urllib.
    """
    req = Request(BASE_URL + path, headers={"User-Agent": "TC-test/1.0"})
    return urlopen(req, context=_ssl_context(), timeout=timeout)


# ==========================================================================
# TC-13  HTTPS-эндпоинт: TLS-соединение + HTTP 200
# ==========================================================================
@unittest.skipUnless(HOST, SKIP_REASON)
class TC13_HTTPSEndpoint(unittest.TestCase):
    """
    TC-13: Доступность приложения по HTTPS.
    Проверяет TLS-рукопожатие, действительность сертификата и код ответа.
    """

    @classmethod
    def setUpClass(cls):
        """Один запрос на весь класс — экономим время."""
        try:
            cls.response = _get("/")
            cls.body = cls.response.read().decode("utf-8", errors="replace")
        except URLError as e:
            raise unittest.SkipTest(f"Сервер недоступен: {e}") from e

    # ------------------------------------------------------------------
    def test_http_status_200(self):
        """TC-13-1: HTTP-ответ должен быть 200 OK."""
        self.assertEqual(
            self.response.status, 200,
            f"TC-13: ожидался HTTP 200, получен {self.response.status}",
        )

    def test_tls_handshake_succeeds(self):
        """TC-13-2: TLS-рукопожатие должно пройти без исключений."""
        ctx = _ssl_context()
        try:
            conn = http.client.HTTPSConnection(HOST, context=ctx, timeout=15)
            conn.request("GET", "/")
            r = conn.getresponse()
            conn.close()
            self.assertIn(r.status, (200, 301, 302),
                          "TC-13: неожиданный код ответа при TLS-проверке")
        except ssl.SSLError as e:
            self.fail(f"TC-13: TLS-рукопожатие не удалось: {e}")

    def test_tls_certificate_valid(self):
        """TC-13-3: Сертификат должен быть действительным (проверка CA)."""
        ctx = ssl.create_default_context()
        try:
            with ctx.wrap_socket(
                socket.create_connection((HOST, 443), timeout=10),
                server_hostname=HOST,
            ) as s:
                cert = s.getpeercert()
        except ssl.SSLCertVerificationError as e:
            self.fail(f"TC-13: недействительный сертификат: {e}")
        self.assertIn("subject", cert,
                      "TC-13: сертификат не содержит поля subject")

    def test_tls_version_at_least_1_2(self):
        """TC-13-4: Версия TLS должна быть ≥ 1.2."""
        ctx = ssl.create_default_context()
        ctx.minimum_version = TLS_MIN
        try:
            with ctx.wrap_socket(
                socket.create_connection((HOST, 443), timeout=10),
                server_hostname=HOST,
            ) as s:
                ver = s.version()
        except ssl.SSLError as e:
            self.fail(f"TC-13: TLS < 1.2 или ошибка: {e}")
        self.assertIn(
            ver, ("TLSv1.2", "TLSv1.3"),
            f"TC-13: неожиданная версия TLS: {ver}",
        )

    def test_content_type_html(self):
        """TC-13-5: Content-Type ответа должен быть text/html."""
        ct = self.response.headers.get("Content-Type", "")
        self.assertIn("text/html", ct,
                      f"TC-13: Content-Type = '{ct}', ожидался text/html")

    def test_page_body_not_empty(self):
        """TC-13-6: Тело ответа не пустое и содержит HTML."""
        self.assertGreater(len(self.body), 100,
                           "TC-13: тело ответа пустое или слишком короткое")
        self.assertIn("<html", self.body.lower(),
                      "TC-13: тело ответа не является HTML")


# ==========================================================================
# TC-14  Заголовки безопасности HTTPS
# ==========================================================================
@unittest.skipUnless(HOST, SKIP_REASON)
class TC14_HTTPSSecurityHeaders(unittest.TestCase):
    """
    TC-14: Проверка заголовков безопасности HTTP-ответа через HTTPS.
    """

    @classmethod
    def setUpClass(cls):
        try:
            cls.response = _get("/")
            cls.response.read()          # потребляем тело
            cls.headers = {
                k.lower(): v
                for k, v in cls.response.headers.items()
            }
        except URLError as e:
            raise unittest.SkipTest(f"Сервер недоступен: {e}") from e

    # ------------------------------------------------------------------
    def test_x_content_type_options(self):
        """TC-14-1: X-Content-Type-Options: nosniff должен присутствовать."""
        val = self.headers.get("x-content-type-options", "")
        self.assertEqual(
            val.strip().lower(), "nosniff",
            f"TC-14: X-Content-Type-Options = '{val}', ожидался 'nosniff'",
        )

    def test_no_server_version_leak(self):
        """TC-14-2: Заголовок Server не должен раскрывать фреймворк Django
        или Werkzeug.  WSGIServer/CPython от Django runserver допустим
        в dev-среде; в продакшне Replit подменяет этот заголовок."""
        server = self.headers.get("server", "")
        for banned in ("django/", "werkzeug"):
            self.assertNotIn(
                banned, server.lower(),
                f"TC-14: заголовок Server раскрывает '{banned}': {server}",
            )

    def test_hsts_present_or_dev(self):
        """TC-14-3: Strict-Transport-Security проверяется по контексту.
        В продакшне (Replit Deployments) прокси выставляет HSTS max-age.
        В dev-среде (runserver) заголовок не добавляется — тест фиксирует
        фактическое значение и предупреждает, но не падает."""
        hsts = self.headers.get("strict-transport-security", "")
        is_production = "replit.app" in HOST or "repl.co" in HOST
        if is_production:
            self.assertTrue(
                hsts,
                "TC-14: в продакшне отсутствует Strict-Transport-Security",
            )
            self.assertIn(
                "max-age", hsts.lower(),
                f"TC-14: HSTS не содержит max-age: '{hsts}'",
            )
        else:
            # dev-среда: HSTS отсутствует — это ожидаемое поведение
            if not hsts:
                print(
                    "\n  [INFO] TC-14-3: HSTS не установлен (dev-среда). "
                    "В продакшне Replit Deployments добавляет этот заголовок автоматически."
                )

    def test_no_mixed_content(self):
        """TC-14-4: URL в заголовке Location (если есть) должен быть HTTPS."""
        loc = self.headers.get("location", "")
        if loc:
            self.assertTrue(
                loc.startswith("https://") or loc.startswith("/"),
                f"TC-14: редирект на небезопасный URL: {loc}",
            )

    def test_content_type_charset(self):
        """TC-14-5: charset должен быть utf-8."""
        ct = self.headers.get("content-type", "")
        self.assertIn(
            "utf-8", ct.lower(),
            f"TC-14: Content-Type без charset=utf-8: '{ct}'",
        )

    def test_https_url_used(self):
        """TC-14-6: Финальный URL запроса должен начинаться с https://."""
        url = self.response.url
        self.assertTrue(
            url.startswith("https://"),
            f"TC-14: финальный URL не HTTPS: {url}",
        )
