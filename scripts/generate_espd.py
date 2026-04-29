"""
Генерация комплекта документации ЕСПД на приложение cookie_analyzer.
Формирует один файл espd_cookie_analyzer.docx, содержащий 9 разделов:
  1. Техническое задание (ГОСТ 19.201-78)
  2. Спецификация (ГОСТ 19.202-78)
  3. Текст программы (ГОСТ 19.401-78)
  4. Описание программы (ГОСТ 19.402-78)
  5. Программа и методика испытаний (ГОСТ 19.301-79)
  6. Пояснительная записка (ГОСТ 19.404-79)
  7. Руководство программиста (ГОСТ 19.504-79)
  8. Руководство оператора (ГОСТ 19.505-79)
  9. Формуляр (ГОСТ 19.501-78)
"""
from __future__ import annotations
from pathlib import Path
from datetime import date

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


AUTHOR = "Лихонос П. Ю."
APP_NAME = "Анализатор безопасности HTTP-cookies (cookie_analyzer)"
APP_CODE = "АБC.00001-01"
YEAR = "2026"
ORG = "Кафедра ИСТ"


# ---------------------------------------------------------------------------
# Вспомогательные функции форматирования
# ---------------------------------------------------------------------------

def set_default_style(doc: Document) -> None:
    """Базовый стиль ЕСПД: Times New Roman 14, 1.5 интервал, отступы."""
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    rpr = style.element.rPr
    rfonts = rpr.find(qn("w:rFonts")) if rpr is not None else None
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(1.25)
    sec = doc.sections[0]
    sec.left_margin = Cm(3)
    sec.right_margin = Cm(1.5)
    sec.top_margin = Cm(2)
    sec.bottom_margin = Cm(2)


def add_heading(doc: Document, text: str, level: int = 1,
                center: bool = False, page_break: bool = False) -> None:
    """Заголовок без нумерации, ЕСПД-стиль (полужирный, без отступа)."""
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = True
    sizes = {1: 16, 2: 14, 3: 13}
    run.font.size = Pt(sizes.get(level, 14))


def add_paragraph(doc: Document, text: str, bold: bool = False,
                  center: bool = False, indent: bool = True) -> None:
    p = doc.add_paragraph()
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text)
    r.bold = bold


def add_bullets(doc: Document, items: list[str]) -> None:
    for it in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(1.0)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(it)


def add_numbered(doc: Document, items: list[str]) -> None:
    for it in items:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(1.0)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.add_run(it)


def add_table(doc: Document, headers: list[str],
              rows: list[list[str]]) -> None:
    """Простая таблица с шапкой и автоматическим выравниванием."""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Light Grid Accent 1"
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        run = p.add_run(h)
        run.bold = True
    for r, row in enumerate(rows, start=1):
        for c, val in enumerate(row):
            cell = table.rows[r].cells[c]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.add_run(str(val))


def add_code_block(doc: Document, code: str) -> None:
    """Моноширинный листинг с уменьшенным интервалом."""
    for line in code.splitlines():
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(line if line else " ")
        run.font.name = "Consolas"
        rpr = run._element.get_or_add_rPr()
        rfonts = OxmlElement("w:rFonts")
        rfonts.set(qn("w:ascii"), "Consolas")
        rfonts.set(qn("w:hAnsi"), "Consolas")
        rfonts.set(qn("w:cs"), "Consolas")
        rpr.append(rfonts)
        run.font.size = Pt(10)


# ---------------------------------------------------------------------------
# Титульный лист
# ---------------------------------------------------------------------------

def title_page(doc: Document) -> None:
    add_paragraph(doc, ORG, center=True, indent=False)
    add_paragraph(doc, "УТВЕРЖДАЮ", center=True, indent=False)
    add_paragraph(doc, "Руководитель работы", center=True, indent=False)
    add_paragraph(doc, "_______________ Корнеев Н. В.", center=True,
                  indent=False)
    add_paragraph(doc, f"«___» __________ {YEAR} г.", center=True,
                  indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, "КОМПЛЕКТ ДОКУМЕНТАЦИИ", center=True, bold=True,
                  indent=False)
    add_paragraph(doc, "по Единой системе программной документации (ЕСПД)",
                  center=True, indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "на программное средство", center=True, indent=False)
    add_paragraph(doc, f"«{APP_NAME}»", center=True, bold=True, indent=False)
    add_paragraph(doc, f"Обозначение: {APP_CODE}", center=True, indent=False)
    for _ in range(6):
        doc.add_paragraph()
    add_paragraph(doc, f"Разработал: студент {AUTHOR}", indent=False)
    add_paragraph(doc, f"Лабораторная работа №4", indent=False)
    add_paragraph(doc, f"Дата: {date.today().strftime('%d.%m.%Y')} г.",
                  indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, f"г. Тольятти, {YEAR}", center=True, indent=False)


# ---------------------------------------------------------------------------
# 1. Техническое задание (ГОСТ 19.201-78)
# ---------------------------------------------------------------------------

def section_tz(doc: Document) -> None:
    add_heading(doc, "1. ТЕХНИЧЕСКОЕ ЗАДАНИЕ (ГОСТ 19.201-78)",
                level=1, center=True, page_break=True)

    add_heading(doc, "1.1. Введение", level=2)
    add_paragraph(doc,
        "Настоящее техническое задание распространяется на разработку "
        "программного средства «Анализатор безопасности HTTP-cookies» "
        "(далее — Программа), предназначенного для автоматизированной "
        "проверки атрибутов HTTP-cookies веб-приложения на соответствие "
        "правилам безопасности и формирования отчёта об обнаруженных "
        "угрозах в виде веб-страницы с таблицами и графиками. "
        "Программа разрабатывается в рамках лабораторных работ "
        "по дисциплине «Технологии разработки программного обеспечения» "
        "и развёртывается в облачной среде SaaS Replit.")

    add_heading(doc, "1.2. Основание для разработки", level=2)
    add_paragraph(doc,
        "Основанием для разработки является задание лабораторной "
        "работы №4 «Управление требованиями при развертывании "
        "приложений в SaaS Replit на примере фреймворка Django» "
        "(автор Корнеев Н. В., 2025), индивидуальная часть.")

    add_heading(doc, "1.3. Назначение разработки", level=2)
    add_paragraph(doc, "Функциональное назначение:")
    add_bullets(doc, [
        "автоматизированная проверка набора cookies на соответствие "
        "семи правилам безопасности (Secure, HttpOnly, SameSite, "
        "Domain, __Host-, Secure+HttpOnly, max_age);",
        "формирование сводной таблицы обнаруженных угроз с указанием "
        "категории (Перехват/Доступ/Изменение), уровня опасности "
        "(Критический/Высокий/Средний/Низкий) и рекомендации по "
        "устранению;",
        "построение визуализаций — круговой диаграммы долей категорий "
        "и гистограммы абсолютных значений.",
    ])
    add_paragraph(doc, "Эксплуатационное назначение:")
    add_bullets(doc, [
        "использование на этапе аудита безопасности веб-приложений;",
        "обучение студентов вопросам безопасности cookies в рамках "
        "учебного курса.",
    ])

    add_heading(doc, "1.4. Требования к программе", level=2)
    add_heading(doc, "1.4.1. Требования к функциональным характеристикам",
                level=3)
    add_numbered(doc, [
        "Программа должна анализировать каждую cookie из заданного "
        "списка по следующим правилам: отсутствие флага Secure, "
        "неправильное значение SameSite (None или не задан), "
        "отсутствие HttpOnly, домен с ведущей точкой, отсутствие "
        "префикса __Host-, одновременное отсутствие Secure и HttpOnly, "
        "отсутствие или превышение допустимого срока жизни max_age.",
        "Каждой обнаруженной угрозе должен быть присвоен один из "
        "четырёх уровней опасности: Критический, Высокий, Средний, "
        "Низкий.",
        "Программа должна формировать веб-страницу, содержащую: "
        "ФИО автора, сводку количества угроз по категориям, "
        "детальную таблицу угроз с рекомендациями, круговую "
        "диаграмму и гистограмму распределения угроз по категориям.",
        "Программа должна быть доступна по HTTP/HTTPS через браузер "
        "по корневому URL.",
    ])

    add_heading(doc, "1.4.2. Требования к надёжности", level=3)
    add_bullets(doc, [
        "среднее время восстановления после сбоя — не более 1 мин "
        "(перезапуск рабочего процесса);",
        "корректная обработка пустого набора cookies без аварийного "
        "завершения;",
        "автоматический перезапуск встроенного сервера разработки "
        "Django при изменении исходных файлов (StatReloader).",
    ])

    add_heading(doc, "1.4.3. Условия эксплуатации", level=3)
    add_bullets(doc, [
        "температура окружающей среды — соответствует условиям "
        "эксплуатации серверного оборудования провайдера SaaS Replit;",
        "квалификация персонала: администратор реплики — базовые "
        "навыки работы с Replit; конечный пользователь — навыки "
        "работы с веб-браузером.",
    ])

    add_heading(doc, "1.4.4. Требования к составу и параметрам "
                "технических средств", level=3)
    add_bullets(doc, [
        "сервер: контейнер Replit с модулем python-3.10, ОЗУ "
        "не менее 512 МБ, дисковое пространство не менее 1 ГБ;",
        "клиент: персональный компьютер с веб-браузером, "
        "поддерживающим HTML5 и CSS3 (Chrome, Firefox, Edge, Safari).",
    ])

    add_heading(doc, "1.4.5. Требования к информационной и программной "
                "совместимости", level=3)
    add_bullets(doc, [
        "язык программирования: Python 3.10+;",
        "фреймворк: Django 5.0+;",
        "библиотека визуализации: matplotlib 3.10+ (backend Agg);",
        "формат входных данных: словари Python с атрибутами cookies;",
        "формат выходных данных: HTML-страница с встроенными "
        "PNG-изображениями (base64).",
    ])

    add_heading(doc, "1.4.6. Требования к маркировке и упаковке", level=3)
    add_paragraph(doc,
        "Не предъявляются — программа поставляется в виде "
        "исходных текстов и реплики Replit.")

    add_heading(doc, "1.5. Требования к программной документации", level=2)
    add_paragraph(doc,
        "Состав программной документации должен соответствовать "
        "ГОСТ 19.101-2024 и включать настоящее ТЗ, спецификацию, "
        "текст программы, описание программы, программу и методику "
        "испытаний, пояснительную записку, руководство программиста, "
        "руководство оператора и формуляр.")

    add_heading(doc, "1.6. Стадии и этапы разработки", level=2)
    add_table(doc,
        ["Стадия", "Этап", "Срок"],
        [
            ["Техническое задание", "Анализ требований, согласование ТЗ",
             "1 день"],
            ["Эскизный проект", "Проектирование архитектуры и шаблона",
             "1 день"],
            ["Технический проект", "Реализация модулей, шаблона, скриптов",
             "1 день"],
            ["Рабочий проект", "Развёртывание в Replit, тестирование",
             "1 день"],
            ["Внедрение", "Передача реплики, оформление документации",
             "1 день"],
        ])

    add_heading(doc, "1.7. Порядок контроля и приёмки", level=2)
    add_paragraph(doc,
        "Программа считается принятой при успешном выполнении всех "
        "пунктов программы и методики испытаний (раздел 5 настоящего "
        "комплекта), демонстрации работоспособности развёрнутой "
        "реплики и сдаче комплекта документации руководителю работы.")


# ---------------------------------------------------------------------------
# 2. Спецификация (ГОСТ 19.202-78)
# ---------------------------------------------------------------------------

def section_specification(doc: Document) -> None:
    add_heading(doc, "2. СПЕЦИФИКАЦИЯ (ГОСТ 19.202-78)",
                level=1, center=True, page_break=True)
    add_paragraph(doc,
        "Спецификация определяет состав программы и документации к ней.")
    add_table(doc,
        ["Обозначение", "Наименование", "Кол-во", "Примечание"],
        [
            [f"{APP_CODE}", "Анализатор безопасности cookies",
             "1", "Программное средство, реплика Replit"],
            [f"{APP_CODE} 81 01-1", "Текст программы (исходные тексты)",
             "1", "Каталоги django_project/, cookie_analyzer/"],
            [f"{APP_CODE} 13 01", "Описание программы",
             "1", "См. раздел 4"],
            [f"{APP_CODE} 51 01", "Программа и методика испытаний",
             "1", "См. раздел 5"],
            [f"{APP_CODE} 81 02", "Пояснительная записка",
             "1", "См. раздел 6"],
            [f"{APP_CODE} 33 01", "Руководство программиста",
             "1", "См. раздел 7"],
            [f"{APP_CODE} 34 01", "Руководство оператора",
             "1", "См. раздел 8"],
            [f"{APP_CODE} 30 01", "Формуляр",
             "1", "См. раздел 9"],
            ["—", "Скрипт развёртывания deploy.sh",
             "1", "Поставляется в составе исходных текстов"],
            ["—", "Файл README/replit.md (Description)",
             "1", "Описание для раздела Description реплики"],
        ])


# ---------------------------------------------------------------------------
# 3. Текст программы (ГОСТ 19.401-78)
# ---------------------------------------------------------------------------

def _read_file(path: str) -> str:
    return Path(path).read_text(encoding="utf-8")


def section_program_text(doc: Document) -> None:
    add_heading(doc, "3. ТЕКСТ ПРОГРАММЫ (ГОСТ 19.401-78)",
                level=1, center=True, page_break=True)
    add_paragraph(doc,
        "Текст программы оформлен на языке Python 3.10 с использованием "
        "веб-фреймворка Django 5.0. Ниже приводятся листинги ключевых "
        "модулей с сохранением комментариев.")

    files = [
        ("3.1. cookie_analyzer/analyzer.py — модуль анализа",
         "cookie_analyzer/analyzer.py"),
        ("3.2. cookie_analyzer/views.py — представление и графики",
         "cookie_analyzer/views.py"),
        ("3.3. cookie_analyzer/urls.py — URL-маршруты приложения",
         "cookie_analyzer/urls.py"),
        ("3.4. django_project/urls.py — корневые URL проекта",
         "django_project/urls.py"),
        ("3.5. django_project/settings.py — настройки проекта (фрагмент)",
         "django_project/settings.py"),
        ("3.6. cookie_analyzer/templates/cookie_analyzer/index.html — шаблон",
         "cookie_analyzer/templates/cookie_analyzer/index.html"),
        ("3.7. deploy.sh — скрипт развёртывания",
         "deploy.sh"),
    ]
    for title, path in files:
        add_heading(doc, title, level=2)
        try:
            text = _read_file(path)
        except FileNotFoundError:
            add_paragraph(doc, f"[файл {path} не найден]")
            continue
        # для settings.py показываем только фрагмент (ALLOWED_HOSTS, INSTALLED_APPS)
        if path.endswith("settings.py"):
            keep = []
            keep.append("# Фрагмент django_project/settings.py")
            for block in ["ALLOWED_HOSTS", "INSTALLED_APPS",
                          "MIDDLEWARE", "ROOT_URLCONF", "TEMPLATES"]:
                idx = text.find(block)
                if idx >= 0:
                    end = text.find("\n\n", idx)
                    keep.append(text[idx: end if end > 0 else idx + 400])
                    keep.append("")
            text = "\n".join(keep)
        add_code_block(doc, text)


# ---------------------------------------------------------------------------
# 4. Описание программы (ГОСТ 19.402-78)
# ---------------------------------------------------------------------------

def section_description(doc: Document) -> None:
    add_heading(doc, "4. ОПИСАНИЕ ПРОГРАММЫ (ГОСТ 19.402-78)",
                level=1, center=True, page_break=True)

    add_heading(doc, "4.1. Общие сведения", level=2)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Обозначение программы", APP_CODE],
            ["Наименование", APP_NAME],
            ["Программное обеспечение для функционирования",
             "Python 3.10+, Django 5.0+, matplotlib 3.10+"],
            ["Языки программирования", "Python, HTML, CSS"],
            ["Среда разработки и развёртывания", "SaaS Replit"],
            ["Объём исходного кода (приблизительно)", "≈ 450 строк"],
        ])

    add_heading(doc, "4.2. Функциональное назначение", level=2)
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "атрибутов HTTP-cookies веб-приложений на соответствие "
        "семи правилам безопасности и формирования наглядного "
        "отчёта в виде веб-страницы. Программа реализует "
        "веб-интерфейс анализатора безопасности cookies, "
        "разработанного в рамках ЛР1.")

    add_heading(doc, "4.3. Описание логической структуры", level=2)
    add_paragraph(doc,
        "Программа построена по архитектурному шаблону Model-View-"
        "Template (MVT), принятому в Django. Логически приложение "
        "cookie_analyzer состоит из четырёх модулей:")
    add_bullets(doc, [
        "analyzer.py — бизнес-логика: список входных cookies, "
        "функции analyze_cookie, analyze_all_cookies, "
        "count_by_category;",
        "views.py — функция-представление index, формирование "
        "PNG-графиков (matplotlib + base64) и передача контекста "
        "в шаблон;",
        "urls.py — маршрутизация: связывание корневого URL "
        "приложения с функцией views.index;",
        "templates/cookie_analyzer/index.html — HTML-шаблон "
        "с встроенными стилями и тремя визуальными блоками "
        "(сводка, таблица угроз, графики).",
    ])
    add_paragraph(doc,
        "Корневой URL '/' маршрутизируется через "
        "django_project/urls.py на cookie_analyzer.urls, который "
        "вызывает views.index. Представление получает данные из "
        "analyzer, считает количество угроз по категориям, строит "
        "две диаграммы и возвращает отрендеренный HTML-шаблон.")

    add_heading(doc, "4.4. Используемые технические средства", level=2)
    add_bullets(doc, [
        "сервер: контейнер Replit (модуль python-3.10);",
        "интерпретатор Python 3.10.19;",
        "СУБД: SQLite 3 (для системных приложений Django);",
        "встроенный HTTP-сервер: Django runserver на порту 5000.",
    ])

    add_heading(doc, "4.5. Вызов и загрузка", level=2)
    add_paragraph(doc,
        "Запуск программы осуществляется командой:")
    add_code_block(doc, "python manage.py runserver 0.0.0.0:5000")
    add_paragraph(doc,
        "либо скриптом deploy.sh (см. п. 3.7), который дополнительно "
        "выполняет установку зависимостей и применение миграций. "
        "В среде Replit запуск автоматизирован через рабочий процесс "
        "«Start application».")

    add_heading(doc, "4.6. Входные и выходные данные", level=2)
    add_paragraph(doc, "Входные данные:")
    add_bullets(doc, [
        "константа COOKIES в модуле analyzer.py — список словарей с "
        "атрибутами cookies (name, secure, httponly, samesite, "
        "domain, max_age, host_prefix);",
        "константа AUTHOR_FULL_NAME в views.py — ФИО автора, "
        "выводимое в шапке.",
    ])
    add_paragraph(doc, "Выходные данные:")
    add_bullets(doc, [
        "HTML-страница (Content-Type: text/html; charset=utf-8) "
        "с тремя разделами: сводка по категориям, таблица угроз с "
        "рекомендациями, две диаграммы (PNG в base64);",
        "консольные сообщения встроенного сервера Django.",
    ])


# ---------------------------------------------------------------------------
# 5. Программа и методика испытаний (ГОСТ 19.301-79)
# ---------------------------------------------------------------------------

def section_test_plan(doc: Document) -> None:
    add_heading(doc, "5. ПРОГРАММА И МЕТОДИКА ИСПЫТАНИЙ (ГОСТ 19.301-79)",
                level=1, center=True, page_break=True)

    add_heading(doc, "5.1. Объект испытаний", level=2)
    add_paragraph(doc,
        f"Объектом испытаний является программное средство «{APP_NAME}», "
        "развёрнутое в реплике Replit.")

    add_heading(doc, "5.2. Цель испытаний", level=2)
    add_paragraph(doc,
        "Цель испытаний — проверка соответствия программы требованиям "
        "технического задания (раздел 1) и подтверждение её "
        "работоспособности.")

    add_heading(doc, "5.3. Требования к программе", level=2)
    add_paragraph(doc,
        "Перечень проверяемых требований приведён в п. 1.4 настоящего "
        "комплекта документации.")

    add_heading(doc, "5.4. Средства и порядок испытаний", level=2)
    add_paragraph(doc,
        "Испытания проводятся вручную с использованием веб-браузера "
        "и развёрнутой реплики Replit. Дополнительные инструменты не "
        "требуются.")

    add_heading(doc, "5.5. Методы испытаний", level=2)
    add_table(doc,
        ["№", "Наименование проверки", "Методика", "Ожидаемый результат"],
        [
            ["1", "Запуск сервера",
             "Перезапустить рабочий процесс Start application; "
             "наблюдать журнал.",
             "В журнале появляется строка "
             "«Starting development server at http://0.0.0.0:5000/»."],
            ["2", "Доступность главной страницы",
             "Открыть в браузере публичный URL реплики.",
             "Загружается HTML-страница с заголовком, "
             "сводкой и таблицей угроз. Код ответа — 200."],
            ["3", "Корректность анализа",
             "Сверить число угроз с расчётом по правилам ТЗ "
             "для эталонного списка из 4 cookies.",
             "Всего 16 угроз: Перехват — 4, Доступ — 4, "
             "Изменение — 8."],
            ["4", "Сортировка угроз",
             "Просмотреть таблицу угроз сверху вниз.",
             "Угрозы отсортированы по уровню опасности: "
             "Критический → Высокий → Средний → Низкий."],
            ["5", "Цветовая индикация уровней",
             "Просмотреть колонку «Уровень».",
             "Каждому уровню соответствует свой цветовой бейдж."],
            ["6", "Построение круговой диаграммы",
             "Прокрутить страницу к блоку «Визуализации».",
             "Отображается круговая диаграмма с долями трёх "
             "категорий и подписями процентов."],
            ["7", "Построение гистограммы",
             "Просмотреть гистограмму.",
             "Три столбца в порядке Перехват / Доступ / "
             "Изменение с подписями значений 4, 4, 8."],
            ["8", "Изменение ФИО",
             "Изменить константу AUTHOR_FULL_NAME, перезапустить "
             "сервер, обновить страницу.",
             "Заголовок страницы содержит новое ФИО."],
            ["9", "Развёртывание в новой реплике",
             "Импортировать репозиторий в новую реплику Replit, "
             "выполнить bash deploy.sh.",
             "Сервер запускается без ошибок, страница доступна."],
        ])


# ---------------------------------------------------------------------------
# 6. Пояснительная записка (ГОСТ 19.404-79)
# ---------------------------------------------------------------------------

def section_explanatory_note(doc: Document) -> None:
    add_heading(doc, "6. ПОЯСНИТЕЛЬНАЯ ЗАПИСКА (ГОСТ 19.404-79)",
                level=1, center=True, page_break=True)

    add_heading(doc, "6.1. Введение", level=2)
    add_paragraph(doc,
        "Пояснительная записка описывает назначение, область "
        "применения и принятые проектные решения по программе "
        f"«{APP_NAME}».")

    add_heading(doc, "6.2. Назначение и область применения", level=2)
    add_paragraph(doc,
        "Программа предназначена для использования в учебных целях "
        "при изучении вопросов безопасности веб-приложений, а также "
        "может применяться в качестве вспомогательного инструмента "
        "при аудите конфигурации cookies.")

    add_heading(doc, "6.3. Технические характеристики", level=2)
    add_paragraph(doc, "Постановка задачи на разработку:")
    add_bullets(doc, [
        "проанализировать список cookies по 7 правилам;",
        "вывести результаты в виде HTML-страницы с таблицей "
        "и графиками;",
        "развернуть приложение в облачной среде Replit.",
    ])

    add_paragraph(doc, "Выбранный метод решения и обоснование:")
    add_paragraph(doc,
        "В качестве веб-фреймворка выбран Django по следующим причинам: "
        "наличие готового шаблона в Replit, встроенная маршрутизация "
        "URL и шаблонизатор, минимальный объём «boilerplate»-кода. "
        "Для построения диаграмм выбрана библиотека matplotlib как "
        "стандартная для научных Python-приложений; графики "
        "встраиваются в HTML в виде PNG, закодированных base64, "
        "что исключает необходимость настройки раздачи статики.")

    add_paragraph(doc, "Принятые проектные решения:")
    add_bullets(doc, [
        "разделение бизнес-логики (analyzer.py) и слоя представления "
        "(views.py) для упрощения тестирования;",
        "хранение списка cookies в виде Python-структуры — позволяет "
        "легко изменять входные данные без работы с БД;",
        "встроенные стили в HTML-шаблоне — шаблон самодостаточен, "
        "не требует подключения внешних ресурсов;",
        "жёсткая фиксация порядка категорий на гистограмме (Перехват, "
        "Доступ, Изменение) — обеспечивает воспроизводимость "
        "визуализации.",
    ])

    add_heading(doc, "6.4. Ожидаемые технико-экономические показатели",
                level=2)
    add_bullets(doc, [
        "сокращение времени аудита одной cookie с ≈ 5 мин (ручная "
        "проверка) до < 1 с (автоматическая);",
        "снижение вероятности пропуска уязвимости за счёт "
        "формализованного списка из 7 правил;",
        "нулевая стоимость развёртывания: бесплатный план Replit "
        "и open-source библиотеки.",
    ])

    add_heading(doc, "6.5. Источники, использованные при разработке",
                level=2)
    add_bullets(doc, [
        "Документация Django 5: https://docs.djangoproject.com/en/5.0/",
        "Документация matplotlib: https://matplotlib.org/",
        "RFC 6265 «HTTP State Management Mechanism»",
        "OWASP Cheat Sheet «Session Management»",
        "Корнеев Н. В. Лабораторные работы по дисциплине, 2025",
    ])


# ---------------------------------------------------------------------------
# 7. Руководство программиста (ГОСТ 19.504-79)
# ---------------------------------------------------------------------------

def section_programmer_manual(doc: Document) -> None:
    add_heading(doc, "7. РУКОВОДСТВО ПРОГРАММИСТА (ГОСТ 19.504-79)",
                level=1, center=True, page_break=True)

    add_heading(doc, "7.1. Назначение и условия применения", level=2)
    add_paragraph(doc,
        "Руководство предназначено для программистов, осуществляющих "
        "сопровождение и доработку программы «Анализатор безопасности "
        "cookies». Программа функционирует под управлением Linux в "
        "контейнере Replit.")

    add_heading(doc, "7.2. Характеристики программы", level=2)
    add_bullets(doc, [
        "режим работы: интерактивный веб-сервис;",
        "объём занимаемой памяти: до 200 МБ ОЗУ;",
        "продолжительность реакции на запрос: < 0,5 с.",
    ])

    add_heading(doc, "7.3. Обращение к программе", level=2)
    add_paragraph(doc, "Для запуска программы необходимо:")
    add_numbered(doc, [
        "Открыть реплику в Replit.",
        "Установить зависимости: poetry install (выполняется "
        "автоматически при импорте реплики).",
        "Запустить рабочий процесс «Start application» либо "
        "выполнить вручную: python manage.py runserver 0.0.0.0:5000.",
        "Открыть публичный URL реплики в браузере.",
    ])

    add_heading(doc, "7.4. Входные и выходные данные", level=2)
    add_paragraph(doc,
        "Входные данные задаются программно — путём изменения "
        "константы COOKIES в файле cookie_analyzer/analyzer.py. "
        "Каждая cookie описывается словарём со следующими ключами:")
    add_table(doc,
        ["Ключ", "Тип", "Описание"],
        [
            ["name", "str", "Имя cookie"],
            ["secure", "bool", "Флаг Secure (передача только по HTTPS)"],
            ["httponly", "bool", "Флаг HttpOnly (запрет доступа из JS)"],
            ["samesite", "str | None",
             "Значение SameSite: Strict / Lax / None / None-объект"],
            ["domain", "str", "Домен cookie"],
            ["max_age", "int | None", "Срок жизни в секундах или None"],
            ["host_prefix", "bool",
             "Признак префикса __Host- в имени cookie"],
        ])

    add_heading(doc, "7.5. Сообщения программисту", level=2)
    add_table(doc,
        ["Сообщение", "Причина", "Действие"],
        [
            ["DisallowedHost at /",
             "Хост-имя из запроса не входит в ALLOWED_HOSTS",
             "Добавить домен в ALLOWED_HOSTS в settings.py"],
            ["Error: That port is already in use.",
             "Порт 5000 занят другим процессом",
             "Завершить процесс или сменить порт"],
            ["ModuleNotFoundError: matplotlib",
             "Зависимость не установлена",
             "Выполнить poetry install"],
        ])


# ---------------------------------------------------------------------------
# 8. Руководство оператора (ГОСТ 19.505-79)
# ---------------------------------------------------------------------------

def section_operator_manual(doc: Document) -> None:
    add_heading(doc, "8. РУКОВОДСТВО ОПЕРАТОРА (ГОСТ 19.505-79)",
                level=1, center=True, page_break=True)

    add_heading(doc, "8.1. Назначение программы", level=2)
    add_paragraph(doc,
        "Программа предназначена для отображения отчёта о найденных "
        "уязвимостях в наборе HTTP-cookies. Оператор не задаёт "
        "входные данные с клавиатуры — данные предварительно "
        "настроены администратором в исходном коде.")

    add_heading(doc, "8.2. Условия выполнения программы", level=2)
    add_bullets(doc, [
        "наличие персонального компьютера с веб-браузером;",
        "наличие подключения к сети Интернет;",
        "знание публичного URL развёрнутой реплики.",
    ])

    add_heading(doc, "8.3. Выполнение программы", level=2)
    add_numbered(doc, [
        "Открыть веб-браузер.",
        "Перейти по публичному URL реплики "
        "(например, https://<repl-id>.<cluster>.replit.dev/).",
        "Дождаться загрузки страницы.",
        "Изучить содержимое страницы: заголовок с ФИО автора, "
        "сводку количества угроз по категориям, таблицу угроз "
        "(колонки № / Cookie / Категория / Угроза / Уровень / "
        "Рекомендация), круговую диаграмму и гистограмму.",
        "При необходимости сохранить страницу или сделать снимок "
        "экрана (Ctrl+S или PrintScreen).",
    ])

    add_heading(doc, "8.4. Сообщения оператору", level=2)
    add_table(doc,
        ["Сообщение", "Причина", "Действие"],
        [
            ["Hmm... We couldn't reach this app",
             "Сервер реплики не запущен",
             "Сообщить администратору"],
            ["404 Not Found",
             "Неправильный URL",
             "Проверить адрес: должен открываться корневой '/'"],
            ["500 Internal Server Error",
             "Ошибка в исходном коде",
             "Сообщить программисту, передать содержимое страницы"],
        ])


# ---------------------------------------------------------------------------
# 9. Формуляр (ГОСТ 19.501-78)
# ---------------------------------------------------------------------------

def section_formular(doc: Document) -> None:
    add_heading(doc, "9. ФОРМУЛЯР (ГОСТ 19.501-78)",
                level=1, center=True, page_break=True)

    add_heading(doc, "9.1. Общие сведения", level=2)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Наименование программы", APP_NAME],
            ["Обозначение программы", APP_CODE],
            ["Дата изготовления", date.today().strftime("%d.%m.%Y")],
            ["Изготовитель", AUTHOR],
            ["Назначение",
             "Анализ безопасности HTTP-cookies веб-приложений"],
        ])

    add_heading(doc, "9.2. Основные характеристики", level=2)
    add_table(doc,
        ["Характеристика", "Значение"],
        [
            ["Язык программирования", "Python 3.10"],
            ["Веб-фреймворк", "Django 5.0.2"],
            ["Библиотека визуализации", "matplotlib 3.10.9"],
            ["Объём дистрибутива (исходный код)", "≈ 25 КБ"],
            ["Объём оперативной памяти при работе", "до 200 МБ"],
            ["Сетевой порт", "TCP 5000 (внутренний) / 443 (внешний)"],
        ])

    add_heading(doc, "9.3. Комплектность", level=2)
    add_paragraph(doc, "В состав комплекта поставки входят:")
    add_bullets(doc, [
        "исходные тексты программы (каталоги django_project/, "
        "cookie_analyzer/);",
        "скрипт развёртывания deploy.sh;",
        "файл описания replit.md (раздел Description реплики);",
        "настоящий комплект документации ЕСПД.",
    ])

    add_heading(doc, "9.4. Свидетельство о приёмке", level=2)
    add_paragraph(doc,
        f"Программа «{APP_NAME}» обозначение {APP_CODE} соответствует "
        "техническому заданию и признана годной к эксплуатации.")
    add_paragraph(doc, f"Дата приёмки: «___» __________ {YEAR} г.",
                  indent=False)
    add_paragraph(doc, "Принял: ____________________ /________________/",
                  indent=False)

    add_heading(doc, "9.5. Гарантийные обязательства", level=2)
    add_paragraph(doc,
        "Изготовитель не несёт ответственности за работу программы "
        "при изменении её исходного кода третьими лицами, а также "
        "при использовании программы в иных целях, нежели учебные.")

    add_heading(doc, "9.6. Сведения об эксплуатации (журнал)", level=2)
    add_table(doc,
        ["Дата", "Кто эксплуатировал", "Замечания"],
        [
            [date.today().strftime("%d.%m.%Y"), AUTHOR,
             "Первый запуск, испытания пройдены"],
            ["", "", ""],
            ["", "", ""],
        ])


# ---------------------------------------------------------------------------
# Сборка документа
# ---------------------------------------------------------------------------

def build_document(out_path: str) -> None:
    doc = Document()
    set_default_style(doc)
    title_page(doc)
    section_tz(doc)
    section_specification(doc)
    section_program_text(doc)
    section_description(doc)
    section_test_plan(doc)
    section_explanatory_note(doc)
    section_programmer_manual(doc)
    section_operator_manual(doc)
    section_formular(doc)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


if __name__ == "__main__":
    build_document("docs/ЕСПД_cookie_analyzer.docx")
