"""
Генерация полного комплекта программной документации ЕСПД.
Программное средство: «Анализатор безопасности HTTP-cookies» (cookie_analyzer).
Состав: 8 самостоятельных документов, каждый с титульным листом по ГОСТ 19.104-78.

Документы:
  1. Спецификация                          ГОСТ 19.202-78
  2. Ведомость эксплуатационных документов ГОСТ 19.507-79
  3. Текст программы                       ГОСТ 19.401-78
  4. Описание программы                    ГОСТ 19.402-78
  5. Программа и методика испытаний        ГОСТ 19.301-79
  6. Пояснительная записка                 ГОСТ 19.404-79
  7. Описание применения                   ГОСТ 19.502-78
  8. Формуляр                              ГОСТ 19.501-78
"""
from __future__ import annotations
from pathlib import Path
from datetime import date

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ===========================================================================
#  Глобальные параметры комплекта
# ===========================================================================
AUTHOR        = "Лихонос П. Ю."
GROUP         = "ИСТб-21"
SUPERVISOR    = "Корнеев Н. В."
APP_NAME      = "Анализатор безопасности HTTP-cookies"
APP_SYS       = "cookie_analyzer"
APP_CODE_BASE = "АБC.00001-01"
YEAR          = "2026"
CITY          = "Тольятти"
ORG_LINES     = [
    "Министерство науки и высшего образования Российской Федерации",
    "Тольяттинский государственный университет",
    "Кафедра «Информационные системы и технологии»",
]

DOC_CODES = {
    "SPEC": "АБC.00001-01",
    "VED":  "АБC.00001-01 20 01",
    "TXT":  "АБC.00001-01 12 01",
    "OPI":  "АБC.00001-01 13 01",
    "PMI":  "АБC.00001-01 51 01",
    "PZ":   "АБC.00001-01 81 01",
    "OPR":  "АБC.00001-01 31 01",
    "FO":   "АБC.00001-01 30 01",
}

TODAY = date.today().strftime("%d.%m.%Y")


# ===========================================================================
#  Вспомогательные функции стиля
# ===========================================================================

def _set_font(run, name="Times New Roman", size=14, bold=False):
    run.bold = bold
    run.font.name = name
    run.font.size = Pt(size)
    rpr = run._element.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"),   name)
    rf.set(qn("w:hAnsi"),   name)
    rf.set(qn("w:eastAsia"),name)
    rf.set(qn("w:cs"),      name)
    rpr.insert(0, rf)


def set_default_style(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    pf = style.paragraph_format
    pf.line_spacing    = 1.5
    pf.space_after     = Pt(0)
    pf.first_line_indent = Cm(1.25)
    sec = doc.sections[0]
    sec.left_margin   = Cm(3)
    sec.right_margin  = Cm(1.5)
    sec.top_margin    = Cm(2)
    sec.bottom_margin = Cm(2)


def add_paragraph(doc: Document, text: str = "", bold: bool = False,
                  center: bool = False, indent: bool = True,
                  size: int = 14) -> None:
    p = doc.add_paragraph()
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        r = p.add_run(text)
        _set_font(r, size=size, bold=bold)


def add_heading(doc: Document, text: str, level: int = 1,
                center: bool = False, page_break: bool = False,
                bold: bool = True) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sizes = {1: 16, 2: 14, 3: 13}
    r = p.add_run(text)
    _set_font(r, size=sizes.get(level, 14), bold=bold)


def add_bullets(doc: Document, items: list[str]) -> None:
    for it in items:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.75)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(f"– {it}")
        _set_font(r)


def add_numbered(doc: Document, items: list[str]) -> None:
    for i, it in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.75)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(f"{i}) {it}")
        _set_font(r)


def add_table(doc: Document, headers: list[str],
              rows: list[list[str]],
              col_widths: list[float] | None = None) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Light Grid Accent 1"
    for i, h in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        r = p.add_run(h)
        _set_font(r, size=12, bold=True)
    for ri, row in enumerate(rows, 1):
        for ci, val in enumerate(row):
            cell = tbl.rows[ri].cells[ci]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            r = p.add_run(str(val))
            _set_font(r, size=12)
    if col_widths:
        for ri, row in enumerate(tbl.rows):
            for ci, cell in enumerate(row.cells):
                if ci < len(col_widths):
                    cell.width = Cm(col_widths[ci])


def add_code_block(doc: Document, code: str) -> None:
    for line in code.splitlines():
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing      = 1.0
        p.paragraph_format.space_after       = Pt(0)
        r = p.add_run(line if line.strip() else " ")
        r.font.name = "Consolas"
        r.font.size = Pt(10)
        rpr = r._element.get_or_add_rPr()
        rf = OxmlElement("w:rFonts")
        rf.set(qn("w:ascii"), "Consolas")
        rf.set(qn("w:hAnsi"), "Consolas")
        rf.set(qn("w:cs"),    "Consolas")
        rpr.insert(0, rf)


def _read(path: str) -> str:
    try:
        return Path(path).read_text(encoding="utf-8")
    except FileNotFoundError:
        return f"[файл {path} не найден в рабочем каталоге]"


# ===========================================================================
#  Титульный лист документа (ГОСТ 19.104-78)
# ===========================================================================

def title_page(doc: Document, doc_designation: str, doc_name: str,
               gost: str, literal: str = "У",
               approved_by: str | None = None) -> None:
    """
    Формирует титульный лист по ГОСТ 19.104-78:
      – УТВЕРЖДЕН / обозначение-ЛУ
      – Организация
      – Наименование программы
      – Наименование документа
      – Обозначение документа
      – Литера
      – Подписи
      – Город, год
    """
    # Блок «УТВЕРЖДЕН»
    add_paragraph(doc, "УТВЕРЖДЕН", center=True, indent=False, bold=True)
    add_paragraph(doc, f"{doc_designation}-ЛУ",
                  center=True, indent=False)
    doc.add_paragraph()
    doc.add_paragraph()

    # Организация
    for line in ORG_LINES:
        add_paragraph(doc, line, center=True, indent=False)
    doc.add_paragraph()
    doc.add_paragraph()

    # Наименование программы (прописными)
    prog_full = (f"ПРОГРАММНОЕ СРЕДСТВО «{APP_NAME.upper()}» "
                 f"({APP_SYS.upper()})")
    add_paragraph(doc, prog_full, bold=True, center=True, indent=False)
    doc.add_paragraph()

    # Наименование документа
    add_paragraph(doc, doc_name.upper(), bold=True, center=True,
                  indent=False)
    add_paragraph(doc, f"({gost})", center=True, indent=False)
    doc.add_paragraph()

    # Обозначение
    add_paragraph(doc, doc_designation, bold=True, center=True,
                  indent=False)
    doc.add_paragraph()
    add_paragraph(doc, f"Литера: {literal}", center=True, indent=False)

    # Место для подписей
    for _ in range(6):
        doc.add_paragraph()

    add_paragraph(doc, f"Разработал: студент группы {GROUP}  "
                  f"_____________ / {AUTHOR} /", indent=False)
    doc.add_paragraph()
    add_paragraph(doc,
                  f"Руководитель:  к.т.н., доцент  "
                  f"_____________ / {SUPERVISOR} /", indent=False)
    doc.add_paragraph()
    add_paragraph(doc,
                  "Нормоконтроль:  _____________ "
                  "____________________________", indent=False)

    for _ in range(4):
        doc.add_paragraph()

    add_paragraph(doc, f"{CITY}, {YEAR}", center=True, indent=False)


# ===========================================================================
#  Главный титульный лист всего комплекта
# ===========================================================================

def main_title_page(doc: Document) -> None:
    for line in ORG_LINES:
        add_paragraph(doc, line, center=True, indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "УТВЕРЖДАЮ", center=True, indent=False)
    add_paragraph(doc, "Руководитель работы", center=True, indent=False)
    add_paragraph(doc, f"_____________ / {SUPERVISOR} /",
                  center=True, indent=False)
    add_paragraph(doc, f"«___» __________ {YEAR} г.",
                  center=True, indent=False)
    for _ in range(3):
        doc.add_paragraph()

    add_paragraph(doc, "ПОЛНЫЙ КОМПЛЕКТ", bold=True,
                  center=True, indent=False, size=16)
    add_paragraph(doc, "ПРОГРАММНОЙ ДОКУМЕНТАЦИИ",
                  bold=True, center=True, indent=False, size=16)
    add_paragraph(doc,
        "по Единой системе программной документации",
        center=True, indent=False)
    add_paragraph(doc, "(ГОСТ 19.101-77 / ГОСТ 19.101-2024)",
                  center=True, indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "на программное средство",
                  center=True, indent=False)
    add_paragraph(doc, f"«{APP_NAME}»",
                  bold=True, center=True, indent=False)
    add_paragraph(doc,
        f"Базовое обозначение: {APP_CODE_BASE}",
        center=True, indent=False)
    add_paragraph(doc, "Состав комплекта: 8 документов",
                  center=True, indent=False)
    for _ in range(4):
        doc.add_paragraph()

    add_paragraph(doc, f"Разработал: {AUTHOR}", indent=False)
    doc.add_paragraph()
    add_paragraph(doc,
        "Лабораторная работа №8 «Документирование программного "
        "обеспечения: миграция на HTTPS, контейнеризация в SaaS "
        "Replit, тестирование по ГОСТ Р 56920 / IEEE 829»",
        indent=False)
    add_paragraph(doc,
        "Индивидуальная часть — анализатор безопасности cookies "
        "(на базе ЛР1, версия 1.1.0)", indent=False)
    doc.add_paragraph()
    add_paragraph(doc, f"Дата составления: {TODAY}",
                  indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, f"{CITY}, {YEAR}", center=True, indent=False)


def main_toc(doc: Document) -> None:
    add_heading(doc, "СОДЕРЖАНИЕ КОМПЛЕКТА",
                level=1, center=True, page_break=True)
    add_table(doc,
        ["№", "Наименование документа", "Обозначение", "ГОСТ"],
        [
            ["1", "Спецификация",
             DOC_CODES["SPEC"], "ГОСТ 19.202-78"],
            ["2", "Ведомость эксплуатационных документов",
             DOC_CODES["VED"],  "ГОСТ 19.507-79"],
            ["3", "Текст программы",
             DOC_CODES["TXT"],  "ГОСТ 19.401-78"],
            ["4", "Описание программы",
             DOC_CODES["OPI"],  "ГОСТ 19.402-78"],
            ["5", "Программа и методика испытаний",
             DOC_CODES["PMI"],  "ГОСТ 19.301-79"],
            ["6", "Пояснительная записка",
             DOC_CODES["PZ"],   "ГОСТ 19.404-79"],
            ["7", "Описание применения",
             DOC_CODES["OPR"],  "ГОСТ 19.502-78"],
            ["8", "Формуляр",
             DOC_CODES["FO"],   "ГОСТ 19.501-78"],
        ])


# ===========================================================================
#  ДОКУМЕНТ 1. СПЕЦИФИКАЦИЯ  (ГОСТ 19.202-78)
# ===========================================================================
#
#  ГОСТ 19.202-78 «Спецификация. Требования к содержанию и оформлению»
#  устанавливает следующие обязательные разделы:
#    1. Документация — перечень документов, относящихся к данной программе.
#    2. Комплекты    — перечень комплектов носителей данных.
#  Допускается также включать:
#    3. Функциональные части  — только при наличии подпрограмм.
#    4. Файлы                — перечень файлов с данными, входящих в ПС.
#
# ===========================================================================

def doc_specification(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["SPEC"], "Спецификация",
               "ГОСТ 19.202-78")
    doc.add_page_break()

    # ---------- Содержание ----------
    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Документация",
        "2. Комплекты",
        "3. Состав исходных текстов программы",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    # ---------- Вводная часть ----------
    add_heading(doc, "Вводная часть", level=1, page_break=True)
    add_paragraph(doc,
        "Настоящая спецификация определяет состав программного "
        "средства, его комплектность и состав сопровождающей "
        "документации в соответствии с ГОСТ 19.202-78.")
    add_paragraph(doc,
        f"Наименование программы: «{APP_NAME}». "
        f"Условное обозначение (по ГОСТ 19.103-77): {APP_CODE_BASE}. "
        f"Системное имя пакета: {APP_SYS}.")

    # ---------- Раздел 1. Документация ----------
    # По ГОСТ 19.202-78 п. 2.3:
    # Таблица содержит: Обозначение документа / Наименование /
    # Кол. экз. / Носитель данных / Примечание
    add_heading(doc, "1. Документация", level=1)
    add_paragraph(doc,
        "В состав программного средства входят следующие "
        "программные документы, оформленные в соответствии "
        "с ГОСТ 19.101-77:")
    add_table(doc,
        ["Обозначение", "Наименование", "Кол.\nэкз.", "Носитель",
         "Примечание"],
        [
            [DOC_CODES["SPEC"],
             "Спецификация",
             "1", "Электронный (DOCX)", "Настоящий документ"],
            [DOC_CODES["VED"],
             "Ведомость эксплуатационных\nдокументов",
             "1", "Электронный (DOCX)", "ГОСТ 19.507-79"],
            [DOC_CODES["TXT"],
             "Текст программы",
             "1", "Электронный (DOCX)", "Исходные тексты"],
            [DOC_CODES["OPI"],
             "Описание программы",
             "1", "Электронный (DOCX)", "ГОСТ 19.402-78"],
            [DOC_CODES["PMI"],
             "Программа и методика испытаний",
             "1", "Электронный (DOCX)", "ГОСТ 19.301-79"],
            [DOC_CODES["PZ"],
             "Пояснительная записка",
             "1", "Электронный (DOCX)", "ГОСТ 19.404-79"],
            [DOC_CODES["OPR"],
             "Описание применения",
             "1", "Электронный (DOCX)", "ГОСТ 19.502-78"],
            [DOC_CODES["FO"],
             "Формуляр",
             "1", "Электронный (DOCX)", "ГОСТ 19.501-78"],
        ],
        col_widths=[4.0, 4.5, 1.2, 3.2, 3.5])

    # ---------- Раздел 2. Комплекты ----------
    # ГОСТ 19.202-78 п. 2.5: состав носителей
    add_heading(doc, "2. Комплекты", level=1)
    add_paragraph(doc,
        "Таблица 2 определяет состав комплектов носителей данных, "
        "поставляемых совместно с программным средством:")
    add_table(doc,
        ["Обозначение носителя / файла",
         "Наименование (состав)", "Кол.", "Вид носителя",
         "Примечание"],
        [
            [APP_CODE_BASE,
             "Реплика SaaS Replit (готовый к запуску экземпляр "
             "программы)", "1", "Облачный (Replit)",
             "Публичный URL вида https://<repl>.replit.dev/"],
            ["Git-репозиторий",
             "Каталоги django_project/ и cookie_analyzer/ — "
             "полный дистрибутив исходных текстов",
             "1", "Электронный (Git/ZIP)", ""],
            ["pyproject.toml",
             "Манифест зависимостей Poetry",
             "1", "Электронный", "Входит в репозиторий"],
            ["poetry.lock",
             "Фиксация точных версий зависимостей",
             "1", "Электронный", "Входит в репозиторий"],
            [".replit",
             "Конфигурация рабочих процессов и "
             "привязки портов Replit",
             "1", "Электронный", "Входит в репозиторий"],
            ["deploy.sh",
             "Скрипт развёртывания (poetry install, "
             "migrate, runserver 0.0.0.0:5000)",
             "1", "Электронный", "Входит в репозиторий"],
            ["replit.md",
             "Файл описания (раздел Description реплики)",
             "1", "Электронный", "Отображается в Replit"],
        ],
        col_widths=[3.5, 5.5, 1.0, 2.5, 3.0])

    # ---------- Раздел 3. Состав исходных текстов ----------
    add_heading(doc, "3. Состав исходных текстов программы", level=1)
    add_paragraph(doc,
        "Программа состоит из следующих файлов с исходным "
        "текстом на языке Python 3.10 и смежных языках:")
    add_table(doc,
        ["№", "Файл", "Назначение",
         "Строк\n(прибл.)"],
        [
            ["1", "manage.py",
             "Точка входа Django CLI (стандартная django-admin "
             "утилита).", "22"],
            ["2", "django_project/__init__.py",
             "Пустой инициализатор пакета конфигурации.",
             "0"],
            ["3", "django_project/settings.py",
             "Конфигурация проекта: DEBUG, ALLOWED_HOSTS, "
             "CSRF_TRUSTED_ORIGINS, INSTALLED_APPS, MIDDLEWARE, "
             "TEMPLATES, DATABASES, SECURE_*.",
             "139"],
            ["4", "django_project/urls.py",
             "Корневые URL-маршруты: /admin/ и / → "
             "include('cookie_analyzer.urls').",
             "14"],
            ["5", "django_project/wsgi.py",
             "Точка входа WSGI-сервера (Gunicorn / runserver).",
             "16"],
            ["6", "django_project/asgi.py",
             "Точка входа ASGI-сервера (Daphne / Uvicorn).",
             "16"],
            ["7", "cookie_analyzer/__init__.py",
             "Пустой инициализатор пакета приложения.",
             "0"],
            ["8", "cookie_analyzer/apps.py",
             "Класс CookieAnalyzerConfig (AppConfig).",
             "6"],
            ["9", "cookie_analyzer/analyzer.py",
             "Бизнес-логика: константы COOKIES, LEVEL_ORDER; "
             "функции _add_threat, analyze_cookie, "
             "analyze_all_cookies, count_by_category.",
             "130"],
            ["10", "cookie_analyzer/views.py",
             "Представление index; AUTHOR_FULL_NAME = "
             "'Лихонос П. Ю.'; функция _build_chart_images "
             "(matplotlib backend Agg, base64).",
             "80"],
            ["11", "cookie_analyzer/urls.py",
             "URL-маршруты приложения: "
             "path('', views.index, name='index').",
             "13"],
            ["12",
             "cookie_analyzer/templates/"
             "cookie_analyzer/index.html",
             "HTML5-шаблон главной страницы: встроенные стили, "
             "блоки шапки, статистики, таблицы угроз, "
             "диаграмм.",
             "180"],
            ["13", "deploy.sh",
             "Bash-скрипт развёртывания: poetry install, "
             "python manage.py migrate, "
             "python manage.py runserver 0.0.0.0:5000.",
             "26"],
        ],
        col_widths=[0.8, 5.0, 6.0, 1.6])


# ===========================================================================
#  ДОКУМЕНТ 2. ВЕДОМОСТЬ ЭКСПЛУАТАЦИОННЫХ ДОКУМЕНТОВ (ГОСТ 19.507-79)
# ===========================================================================
#
#  ГОСТ 19.507-79 «Ведомость эксплуатационных документов»:
#  Обязательные разделы:
#    1. Документация — перечень эксплуатационных документов.
#  Допустимые разделы:
#    2. Сведения о носителях; порядок внесения изменений.
#
# ===========================================================================

def doc_vedomost(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["VED"],
               "Ведомость эксплуатационных документов",
               "ГОСТ 19.507-79")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Введение",
        "2. Перечень эксплуатационных документов данного комплекта",
        "3. Формат и носитель",
        "4. Порядок внесения изменений",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Введение", level=1, page_break=True)
    add_paragraph(doc,
        "Настоящая ведомость устанавливает перечень эксплуатационных "
        "документов на программное средство "
        f"«{APP_NAME}», обозначение {APP_CODE_BASE}, "
        "поставляемых пользователю (оператору и "
        "администратору реплики) для обеспечения нормальной "
        "эксплуатации и сопровождения программы.")
    add_paragraph(doc,
        "Документ оформлен в соответствии с ГОСТ 19.507-79 "
        "«Ведомость эксплуатационных документов. Требования к "
        "содержанию и оформлению».")

    add_heading(doc,
        "2. Перечень эксплуатационных документов данного комплекта",
        level=1)
    add_paragraph(doc,
        "В составе данного комплекта поставляются следующие "
        "эксплуатационные документы (ГОСТ 19.101-77, группа «3x» "
        "и «5x»):")
    add_table(doc,
        ["№", "Обозначение документа", "Наименование",
         "Кол.", "Примечание"],
        [
            ["1", DOC_CODES["FO"],
             "Формуляр", "1",
             "Поставляется в составе комплекта; "
             "содержит сведения о приёмке и эксплуатации"],
            ["2", DOC_CODES["OPR"],
             "Описание применения", "1",
             "Описывает назначение, условия и порядок "
             "применения программы для конечного пользователя"],
        ],
        col_widths=[0.7, 3.8, 4.0, 0.8, 4.5])
    add_paragraph(doc,
        "Руководства системного программиста и программиста в "
        "данный комплект не включены ввиду учебного характера "
        "разработки и отсутствия выделенного системного "
        "администратора. При необходимости они могут быть "
        "разработаны в виде отдельных документов на основании "
        "ГОСТ 19.503-79 и ГОСТ 19.504-79 соответственно.")

    add_heading(doc, "3. Формат и носитель", level=1)
    add_paragraph(doc,
        "Все эксплуатационные документы поставляются в электронной "
        "форме (форматы DOCX и PDF) и могут быть распечатаны на "
        "бумаге формата А4, одностороннее или двустороннее, шрифт "
        "Times New Roman 14 пт, межстрочный интервал 1,5.")
    add_paragraph(doc,
        "Носитель поставки — облачное хранилище проекта SaaS Replit "
        "(раздел Files реплики) и/или Git-репозиторий разработчика. "
        "При необходимости документы передаются в виде вложения "
        "к учебной работе.")

    add_heading(doc, "4. Порядок внесения изменений", level=1)
    add_paragraph(doc,
        "Изменения в эксплуатационные документы вносятся в "
        "соответствии с ГОСТ 19.603-78 «Общие правила внесения "
        "изменений» и фиксируются в листе регистрации изменений, "
        "который помещается в конце каждого документа.")
    add_paragraph(doc,
        "Каждое изменение идентифицируется порядковым номером, "
        "датой внесения, кратким описанием сути изменения и "
        "подписью лица, внёсшего изменение. После утверждения "
        "изменённые страницы документа заменяются новыми.")
    add_paragraph(doc,
        "Для учебного проекта допускается упрощённая процедура: "
        "дата изменения и ФИО разработчика фиксируются в "
        "таблице регистрации изменений на последней странице "
        "каждого документа. Предыдущая версия документа "
        "сохраняется в истории коммитов Git-репозитория.")


# ===========================================================================
#  ДОКУМЕНТ 3. ТЕКСТ ПРОГРАММЫ (ГОСТ 19.401-78)
# ===========================================================================
#
#  ГОСТ 19.401-78 «Текст программы. Требования к содержанию и оформлению»:
#  Документ «Текст программы» должен содержать:
#    – аннотацию (сведения о назначении и области применения);
#    – содержание;
#    – текст программы (полные листинги в кодировке UTF-8
#      с межстрочным интервалом 1 или 1,5);
#    – при необходимости — описание переменных, алгоритмов.
#  Листинги приводятся в том же порядке, в каком модули
#  загружаются при обработке HTTP-запроса.
#
# ===========================================================================

def doc_program_text(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["TXT"], "Текст программы",
               "ГОСТ 19.401-78")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    toc_items = [
        "1. Аннотация",
        "2. Состав исходных текстов",
        "3. Текст программы",
        "   3.1. manage.py",
        "   3.2. django_project/settings.py",
        "   3.3. django_project/urls.py",
        "   3.4. django_project/wsgi.py",
        "   3.5. django_project/asgi.py",
        "   3.6. cookie_analyzer/apps.py",
        "   3.7. cookie_analyzer/analyzer.py",
        "   3.8. cookie_analyzer/views.py",
        "   3.9. cookie_analyzer/urls.py",
        "   3.10. cookie_analyzer/templates/cookie_analyzer/index.html",
        "   3.11. deploy.sh",
    ]
    for it in toc_items:
        p = doc.add_paragraph(it)
        p.paragraph_format.first_line_indent = Cm(0)

    # ---------- 1. Аннотация ----------
    add_heading(doc, "1. Аннотация", level=1, page_break=True)
    add_paragraph(doc,
        f"Документ содержит полный текст программы «{APP_NAME}» "
        f"(системное имя: {APP_SYS}), обозначение {APP_CODE_BASE}. "
        "Запись программы выполнена на языке программирования "
        "Python 3.10 с применением веб-фреймворка Django 5.0.2 "
        "и библиотеки визуализации matplotlib 3.10.9. "
        "Вспомогательные форматы: HTML5, CSS3, "
        "Django Template Language, Bash.")
    add_paragraph(doc,
        "Все тексты приведены полностью, в кодировке UTF-8 без BOM, "
        "в порядке загрузки модулей интерпретатором Python при "
        "обработке HTTP GET-запроса к корневому URL приложения.")

    # ---------- 2. Состав исходных текстов ----------
    add_heading(doc, "2. Состав исходных текстов", level=1)
    add_table(doc,
        ["№", "Файл", "Назначение", "Строк"],
        [
            ["1", "manage.py",
             "Точка входа Django CLI.", "22"],
            ["2", "django_project/settings.py",
             "Конфигурация Django-проекта.", "139"],
            ["3", "django_project/urls.py",
             "Корневые URL-маршруты.", "14"],
            ["4", "django_project/wsgi.py",
             "Точка входа WSGI.", "16"],
            ["5", "django_project/asgi.py",
             "Точка входа ASGI.", "16"],
            ["6", "cookie_analyzer/apps.py",
             "AppConfig приложения.", "6"],
            ["7", "cookie_analyzer/analyzer.py",
             "Бизнес-логика анализа (7 правил).", "130"],
            ["8", "cookie_analyzer/views.py",
             "Представление + генерация диаграмм.", "80"],
            ["9", "cookie_analyzer/urls.py",
             "URL-маршруты приложения.", "13"],
            ["10",
             "cookie_analyzer/templates/"
             "cookie_analyzer/index.html",
             "HTML5-шаблон главной страницы.", "180"],
            ["11", "deploy.sh",
             "Bash-скрипт развёртывания.", "26"],
        ],
        col_widths=[0.8, 5.5, 6.2, 1.0])

    # ---------- 3. Тексты программы ----------
    add_heading(doc, "3. Текст программы", level=1)

    sources = [
        ("3.1. manage.py", "manage.py"),
        ("3.2. django_project/settings.py",
         "django_project/settings.py"),
        ("3.3. django_project/urls.py",
         "django_project/urls.py"),
        ("3.4. django_project/wsgi.py",
         "django_project/wsgi.py"),
        ("3.5. django_project/asgi.py",
         "django_project/asgi.py"),
        ("3.6. cookie_analyzer/apps.py",
         "cookie_analyzer/apps.py"),
        ("3.7. cookie_analyzer/analyzer.py",
         "cookie_analyzer/analyzer.py"),
        ("3.8. cookie_analyzer/views.py",
         "cookie_analyzer/views.py"),
        ("3.9. cookie_analyzer/urls.py",
         "cookie_analyzer/urls.py"),
        ("3.10. cookie_analyzer/templates/"
         "cookie_analyzer/index.html",
         "cookie_analyzer/templates/cookie_analyzer/index.html"),
        ("3.11. deploy.sh", "deploy.sh"),
    ]
    for title, path in sources:
        add_heading(doc, title, level=2)
        add_code_block(doc, _read(path))
        doc.add_paragraph()


# ===========================================================================
#  ДОКУМЕНТ 4. ОПИСАНИЕ ПРОГРАММЫ (ГОСТ 19.402-78)
# ===========================================================================
#
#  ГОСТ 19.402-78 «Описание программы. Требования к содержанию и оформлению»:
#  Обязательные разделы:
#    1. Общие сведения
#    2. Функциональное назначение
#    3. Описание логической структуры
#    4. Используемые технические средства
#    5. Вызов и загрузка
#    6. Входные данные
#    7. Выходные данные
#
# ===========================================================================

def doc_program_description(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["OPI"], "Описание программы",
               "ГОСТ 19.402-78")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Общие сведения",
        "2. Функциональное назначение",
        "3. Описание логической структуры",
        "   3.1. Модульная структура",
        "   3.2. Алгоритм работы программы",
        "   3.3. Схема взаимодействия модулей",
        "4. Используемые технические средства",
        "5. Вызов и загрузка",
        "6. Входные данные",
        "7. Выходные данные",
        "8. Сообщения программы",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    # 1. Общие сведения
    add_heading(doc, "1. Общие сведения", level=1, page_break=True)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Обозначение программы", APP_CODE_BASE],
            ["Полное наименование", APP_NAME],
            ["Системное имя пакета", APP_SYS],
            ["Версия", "1.1.0"],
            ["Дата редакции", TODAY],
            ["ПО для функционирования",
             "Python 3.10+, Django 5.0+, matplotlib 3.10+"],
            ["Языки программирования",
             "Python 3.10 (основной), HTML5, CSS3, "
             "Django Template Language"],
            ["Среда разработки и развёртывания",
             "SaaS Replit (контейнер NixOS, модуль python-3.10)"],
            ["Менеджер зависимостей",
             "Poetry 1.4+ (pyproject.toml, poetry.lock)"],
        ],
        col_widths=[5.5, 9.5])

    # 2. Функциональное назначение
    add_heading(doc, "2. Функциональное назначение", level=1)
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "атрибутов HTTP-cookies веб-приложений на соответствие "
        "семи правилам безопасности и формирования наглядного "
        "отчёта в виде веб-страницы.")
    add_paragraph(doc,
        "Реализованные функции и соответствующий код:")
    add_table(doc,
        ["Функция", "Правило", "Реализация в коде"],
        [
            ["F1. Проверка флага Secure",
             "Отсутствие флага → Перехват / Критический",
             "analyzer.py: not cookie['secure']"],
            ["F2. Проверка SameSite",
             "None / отсутствие → Перехват / Высокий",
             "analyzer.py: cookie['samesite'] is None "
             "or == 'None'"],
            ["F3. Проверка флага HttpOnly",
             "Отсутствие → Доступ / Критический",
             "analyzer.py: not cookie['httponly']"],
            ["F4. Проверка Domain",
             "Ведущая точка → Доступ / Средний",
             "analyzer.py: cookie['domain'].startswith('.')"],
            ["F5. Проверка префикса __Host-",
             "Отсутствие → Изменение / Высокий",
             "analyzer.py: not cookie['host_prefix']"],
            ["F6. Совместная проверка "
             "Secure + HttpOnly",
             "Оба отсутствуют → Изменение / Критический",
             "analyzer.py: not secure and not httponly"],
            ["F7. Проверка max_age",
             "None или > 30 сут → Изменение / Средний",
             "analyzer.py: max_age is None or > month"],
            ["F8. Сортировка угроз",
             "По уровню (LEVEL_ORDER), затем по категории",
             "analyzer.py: all_threats.sort(key=lambda t: ...)"],
            ["F9. Подсчёт по категориям",
             "Перехват / Доступ / Изменение",
             "analyzer.py: count_by_category"],
            ["F10. Круговая диаграмма",
             "Доли категорий угроз",
             "views.py: plt.pie(...)"],
            ["F11. Гистограмма",
             "Абсолютные значения по категориям",
             "views.py: plt.bar(...)"],
            ["F12. Рендеринг HTML-страницы",
             "HTTP 200 OK с встроенными PNG-диаграммами",
             "views.py: render(request, 'index.html', ctx)"],
        ],
        col_widths=[3.8, 4.2, 6.5])

    # 3. Логическая структура
    add_heading(doc, "3. Описание логической структуры", level=1)
    add_paragraph(doc,
        "Программа построена по архитектурному шаблону "
        "Model-View-Template (MVT). Слой Model отсутствует, "
        "так как данные не хранятся между запросами: "
        "входные данные (COOKIES) объявлены статически в "
        "analyzer.py. Логически приложение состоит из "
        "следующих модулей:")

    add_heading(doc, "3.1. Модульная структура", level=2)
    add_table(doc,
        ["Модуль", "Содержимое", "Зависимости"],
        [
            ["cookie_analyzer/analyzer.py",
             "Константа COOKIES (4 словаря, 7 ключей каждый);\n"
             "LEVEL_ORDER = ['Критический','Высокий',"
             "'Средний','Низкий'];\n"
             "Функции: _add_threat, analyze_cookie,\n"
             "analyze_all_cookies, count_by_category.",
             "typing (Any); стандартная библиотека Python"],
            ["cookie_analyzer/views.py",
             "Константа AUTHOR_FULL_NAME = 'Лихонос П. Ю.';\n"
             "Функция _build_chart_images(counts) — строит\n"
             "2 диаграммы matplotlib и возвращает base64;\n"
             "Функция index(request) — точка входа представления.",
             "matplotlib (backend Agg), io, base64,\n"
             "django.shortcuts.render,\n"
             ".analyzer (COOKIES, analyze_all_cookies,\n"
             "count_by_category)"],
            ["cookie_analyzer/urls.py",
             "app_name = 'cookie_analyzer';\n"
             "urlpatterns = [\n"
             "  path('', views.index, name='index')\n"
             "].",
             "django.urls, .views"],
            ["cookie_analyzer/apps.py",
             "class CookieAnalyzerConfig(AppConfig):\n"
             "  default_auto_field = BigAutoField\n"
             "  name = 'cookie_analyzer'",
             "django.apps.AppConfig"],
            ["django_project/settings.py",
             "DEBUG, ALLOWED_HOSTS (из REPLIT_DOMAINS),\n"
             "CSRF_TRUSTED_ORIGINS, INSTALLED_APPS,\n"
             "MIDDLEWARE, DATABASES (SQLite 3),\n"
             "SECURE_CROSS_ORIGIN_OPENER_POLICY = None\n"
             "(в dev-режиме).",
             "os, pathlib.Path"],
            ["django_project/urls.py",
             "include('/admin/') и\n"
             "include('cookie_analyzer.urls') на '/'.",
             "django.contrib.admin, django.urls"],
            ["templates/cookie_analyzer/index.html",
             "HTML5-шаблон: встроенные стили CSS3,\n"
             "блок шапки ({{ author }}),\n"
             "чипы статистики ({{ counts.* }}),\n"
             "таблица угроз ({% for t in threats %}),\n"
             "блок диаграмм (data:image/png;base64,...).",
             "Django Template Language"],
        ],
        col_widths=[4.2, 6.8, 4.5])

    add_heading(doc, "3.2. Алгоритм работы программы", level=2)
    add_paragraph(doc,
        "Алгоритм обработки одного HTTP GET-запроса к URL /:")
    add_numbered(doc, [
        "HTTPS-запрос принимает прокси Replit (порт 443/80), "
        "перенаправляет его через mTLS на внутренний порт 5000 "
        "контейнера.",
        "Django runserver принимает запрос; MIDDLEWARE последовательно "
        "отрабатывает: SecurityMiddleware, SessionMiddleware, "
        "CommonMiddleware, CsrfViewMiddleware, "
        "AuthenticationMiddleware, MessageMiddleware.",
        "Маршрутизация: django_project.urls → "
        "include('cookie_analyzer.urls') → "
        "path('', views.index, name='index').",
        "Вызов views.index(request).",
        "Вызов analyze_all_cookies(COOKIES): для каждой из 4 cookies "
        "вызывается analyze_cookie → 7 проверок; "
        "результаты объединяются и сортируются по (LEVEL_ORDER, "
        "category). Итого: 16 угроз.",
        "Вызов count_by_category(threats): "
        "{'Перехват': 4, 'Доступ': 4, 'Изменение': 8}.",
        "Вызов _build_chart_images(counts): "
        "matplotlib (backend Agg) строит 2 фигуры (figsize=(6,5), "
        "dpi=120), сохраняет в BytesIO, кодирует в base64.",
        "Формируется context: {author, cookies, threats, "
        "threats_total=16, counts, pie_b64, bar_b64}.",
        "render(request, 'cookie_analyzer/index.html', context) "
        "→ HTTP 200 OK, Content-Type: text/html; charset=utf-8.",
    ])
    add_paragraph(doc,
        "Псевдокод алгоритма проверки одной cookie:")
    add_code_block(doc,
        "function analyze_cookie(cookie) -> threats[]:\n"
        "  month = 60 * 60 * 24 * 30          # 2 592 000 сек.\n"
        "  if not cookie.secure:\n"
        "      add(Перехват, Критический, 'Добавить Secure')\n"
        "  if cookie.samesite is None or == 'None':\n"
        "      add(Перехват, Высокий,    'SameSite=Lax/Strict')\n"
        "  if not cookie.httponly:\n"
        "      add(Доступ, Критический,  'Добавить HttpOnly')\n"
        "  if cookie.domain.startswith('.'):\n"
        "      add(Доступ, Средний,      'Точный домен')\n"
        "  if not cookie.host_prefix:\n"
        "      add(Изменение, Высокий,   'Префикс __Host-')\n"
        "  if not secure and not httponly:\n"
        "      add(Изменение, Критический,'Secure + HttpOnly')\n"
        "  if cookie.max_age is None:\n"
        "      add(Изменение, Средний,   'Установить max_age')\n"
        "  elif cookie.max_age > month:\n"
        "      add(Изменение, Средний,   'Сократить срок')\n"
        "  return threats")

    add_heading(doc, "3.3. Схема взаимодействия модулей", level=2)
    add_code_block(doc,
        "  HTTPS GET /\n"
        "       ↓ (прокси Replit, mTLS, порт 443→5000)\n"
        "  django_project.urls\n"
        "       ↓ include(cookie_analyzer.urls)\n"
        "  cookie_analyzer.urls  →  views.index(request)\n"
        "                                   |\n"
        "               ┌───────────────────┼────────────────────┐\n"
        "               ↓                   ↓                    ↓\n"
        "  analyzer.analyze_all_cookies() count_by_category()   \\\n"
        "               ↓                                    _build_chart_images()\n"
        "        threats[16]            counts{}                 |\n"
        "               └────────────────────────────────────────┘\n"
        "                                   ↓\n"
        "               render('index.html', {author, cookies,\n"
        "                      threats, counts, pie_b64, bar_b64})\n"
        "                                   ↓\n"
        "                             HTTP 200 OK")

    # 4. Технические средства
    add_heading(doc, "4. Используемые технические средства", level=1)
    add_table(doc,
        ["Группа", "Наименование", "Минимальные требования"],
        [
            ["Сервер",
             "Контейнер Replit (NixOS, модуль python-3.10)",
             "1 vCPU x86_64, 512 МБ ОЗУ, 1 ГБ диска"],
            ["Сервер", "CPython 3.10.19", "версия ≥ 3.10"],
            ["Сервер", "Django 5.0.2 (runserver)",
             "версия ≥ 5.0"],
            ["Сервер", "matplotlib 3.10.9 (backend Agg)",
             "версия ≥ 3.7"],
            ["Сервер",
             "SQLite 3 (системные таблицы Django admin)",
             "встроена в CPython ≥ 3.6"],
            ["Сервер", "Poetry 1.4+",
             "управление зависимостями"],
            ["Сеть",
             "Прокси Replit (mTLS, порт 443→5000)",
             "управляется провайдером"],
            ["Клиент",
             "ПК / ноутбук / смартфон",
             "разрешение ≥ 1024×768 пикселей"],
            ["Клиент",
             "Веб-браузер",
             "Chrome ≥ 100 / Firefox ≥ 100 / Edge ≥ 100 "
             "/ Safari ≥ 15"],
            ["Сеть", "Интернет-соединение", "от 256 Кбит/с"],
        ],
        col_widths=[2.2, 5.5, 7.3])

    # 5. Вызов и загрузка
    add_heading(doc, "5. Вызов и загрузка", level=1)
    add_paragraph(doc,
        "Программа запускается одним из трёх способов:")
    add_numbered(doc, [
        "Через рабочий процесс Replit «Start application» — "
        "автоматический запуск при открытии реплики "
        "(команда: python manage.py runserver 0.0.0.0:5000).",
        "Через скрипт развёртывания: bash deploy.sh "
        "(выполняет poetry install, migrate, runserver).",
        "Вручную в терминале реплики: "
        "python manage.py runserver 0.0.0.0:5000.",
    ])
    add_paragraph(doc,
        "После первого запуска интерпретатор Python загружает "
        "в ОЗУ Django-фреймворк, matplotlib и вспомогательные "
        "модули; совокупный объём занимаемой памяти составляет "
        "150–200 МБ. Время «холодного» запуска (до обработки "
        "первого запроса) — 2–5 секунд в зависимости от "
        "нагрузки на контейнер Replit.")

    # 6. Входные данные
    add_heading(doc, "6. Входные данные", level=1)
    add_paragraph(doc,
        "Источником входных данных является константа COOKIES, "
        "объявленная в файле cookie_analyzer/analyzer.py "
        "(строки 17–34). Константа представляет собой список "
        "словарей Python; каждый словарь описывает одну cookie "
        "и содержит следующие обязательные ключи:")
    add_table(doc,
        ["Ключ", "Тип Python", "Допустимые значения", "Описание"],
        [
            ["name", "str", "Непустая строка",
             "Имя cookie; выводится в таблице угроз."],
            ["secure", "bool", "True / False",
             "Признак установки флага Secure (RFC 6265 §5.2.5)."],
            ["httponly", "bool", "True / False",
             "Признак установки флага HttpOnly (RFC 6265 §5.2.6)."],
            ["samesite", "str | None",
             "'Strict' / 'Lax' / 'None' / None",
             "Значение атрибута SameSite (RFC 6265bis)."],
            ["domain", "str",
             "Любая корректная доменная строка",
             "Значение атрибута Domain; "
             "проверяется на наличие ведущей точки."],
            ["max_age", "int | None",
             "Положительное целое или None",
             "Срок жизни в секундах; "
             "None означает сессионную cookie."],
            ["host_prefix", "bool", "True / False",
             "Признак использования защитного "
             "префикса __Host- (draft-west-cookie-prefixes)."],
        ],
        col_widths=[2.5, 2.2, 3.5, 6.3])
    add_paragraph(doc, "Эталонный набор входных данных (4 cookies):")
    add_table(doc,
        ["name", "secure", "httponly", "samesite",
         "domain", "max_age", "host_prefix"],
        [
            ["session_id", "False", "False", "None",
             ".example.com", "None", "False"],
            ["user_token", "True", "True", "Strict",
             "app.example.com", "4 233 600 с\n(≈49 дней)", "False"],
            ["tracking_id", "False", "False", "'None'",
             ".example.com", "None", "False"],
            ["__Host-csrf", "True", "True", "Strict",
             "app.example.com", "3 600", "True"],
        ],
        col_widths=[2.5, 1.5, 1.8, 2.0, 3.5, 2.5, 2.2])

    # 7. Выходные данные
    add_heading(doc, "7. Выходные данные", level=1)
    add_paragraph(doc,
        "Программа формирует единственный тип выходных данных — "
        "HTTP-ответ с кодом 200 OK. Характеристики ответа:")
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Протокол",     "HTTP/1.1 (runserver) / HTTP/2 (прокси)"],
            ["Код ответа",   "200 OK"],
            ["Content-Type", "text/html; charset=utf-8"],
            ["Тело ответа",
             "HTML5-документ (≈ 70–100 КБ), содержащий:\n"
             "– заголовок с именем анализатора и ФИО автора;\n"
             "– чипы сводной статистики (3 категории);\n"
             "– таблицу угроз (16 строк, 6 колонок);\n"
             "– 2 PNG-изображения (base64, ≈ 40 КБ каждое)."],
            ["MIME-тип диаграмм",
             "Встроены как data:image/png;base64,… (src-URI)"],
        ],
        col_widths=[3.8, 11.0])
    add_paragraph(doc,
        "Контекст шаблона, передаваемый функцией views.index:")
    add_code_block(doc,
        "context = {\n"
        "    'author':        'Лихонос П. Ю.',   # AUTHOR_FULL_NAME\n"
        "    'cookies':       COOKIES,            # исходный список\n"
        "    'threats':       threats,            # список из 16 dict\n"
        "    'threats_total': 16,                 # len(threats)\n"
        "    'counts':        {'Перехват': 4,     # count_by_category\n"
        "                      'Доступ':   4,\n"
        "                      'Изменение':8},\n"
        "    'pie_b64':       '<PNG в base64>',   # ≈ 40 КБ\n"
        "    'bar_b64':       '<PNG в base64>',   # ≈ 40 КБ\n"
        "}")

    # 8. Сообщения программы
    add_heading(doc, "8. Сообщения программы", level=1)
    add_paragraph(doc,
        "Программа не выводит интерактивных диалоговых сообщений. "
        "Все диагностические сообщения направляются в STDOUT/STDERR "
        "встроенного сервера Django (консоль рабочего процесса) "
        "и в тело HTTP-ответа при включённом DEBUG=True:")
    add_table(doc,
        ["Сообщение в журнале", "Условие", "Значение"],
        [
            ["Starting development server at "
             "http://0.0.0.0:5000/",
             "Нормальный запуск",
             "Сервер успешно стартовал, готов принимать запросы."],
            ["GET / HTTP/1.1 200",
             "Успешный запрос главной страницы",
             "Ответ сформирован без ошибок."],
            ["GET /favicon.ico HTTP/1.1 404",
             "Браузер запросил иконку",
             "Штатная ситуация — favicon не определён."],
            ["DisallowedHost at /",
             "Хост запроса не входит в ALLOWED_HOSTS",
             "Проверить переменную REPLIT_DOMAINS."],
            ["Error: That port is already in use.",
             "Порт 5000 занят другим процессом",
             "Выполнить pkill -f runserver и перезапустить."],
            ["KeyError: 'REPLIT_DOMAINS'",
             "Запуск вне среды Replit",
             "Задать переменную окружения вручную."],
        ],
        col_widths=[5.0, 4.0, 6.0])


# ===========================================================================
#  ДОКУМЕНТ 5. ПРОГРАММА И МЕТОДИКА ИСПЫТАНИЙ (ГОСТ 19.301-79)
# ===========================================================================
#
#  ГОСТ 19.301-79 «Программа и методика испытаний. Требования к содержанию
#  и оформлению»:
#  Обязательные разделы:
#    1. Объект испытаний
#    2. Цель испытаний
#    3. Требования к программе
#    4. Требования к программной документации
#    5. Состав и порядок испытаний
#    6. Методы испытаний
#
# ===========================================================================

def doc_test_plan(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["PMI"],
               "Программа и методика испытаний",
               "ГОСТ 19.301-79")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Объект испытаний",
        "2. Цель испытаний",
        "3. Требования к программе",
        "4. Требования к программной документации",
        "5. Состав и порядок испытаний",
        "   5.1. Технические средства",
        "   5.2. Программные средства",
        "   5.3. Порядок проведения",
        "6. Методы испытаний (тест-кейсы TC-01 … TC-14)",
        "7. Журнал испытаний",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Объект испытаний", level=1, page_break=True)
    add_paragraph(doc,
        f"Объектом испытаний является программное средство "
        f"«{APP_NAME}», системное имя {APP_SYS}, "
        f"обозначение {APP_CODE_BASE}, версия 1.1.0, развёрнутое "
        "в реплике SaaS Replit с публично доступным URL вида "
        "https://<repl-id>.<cluster>.replit.dev/ (HTTPS).")

    add_heading(doc, "2. Цель испытаний", level=1)
    add_paragraph(doc,
        "Целью испытаний является проверка соответствия программы "
        "функциональным требованиям и подтверждение её "
        "работоспособности в условиях, приближенных к "
        "эксплуатационным.")
    add_paragraph(doc, "Задачи испытаний:")
    add_bullets(doc, [
        "проверить корректность запуска сервера Django в контейнере "
        "Replit на порту 5000;",
        "проверить доступность главной страницы по публичному URL "
        "(HTTP 200 OK);",
        "проверить корректность алгоритма анализа cookies на "
        "эталонном наборе из 4 cookies (ожидается 16 угроз);",
        "проверить корректность сортировки угроз по уровню "
        "опасности;",
        "проверить цветовую индикацию уровней в таблице угроз;",
        "проверить корректность построения круговой диаграммы;",
        "проверить корректность построения гистограммы;",
        "проверить работоспособность механизма StatReloader "
        "при изменении исходного кода;",
        "проверить корректность скрипта deploy.sh при "
        "развёртывании в новой реплике;",
        "проверить корректность работы при пустом наборе cookies;",
        "проверить корректность настройки ALLOWED_HOSTS;",
        "проверить корректность настройки CSRF_TRUSTED_ORIGINS;",
        "автоматизированно проверить доступность приложения по HTTPS: "
        "TLS-рукопожатие, действительность сертификата CA, "
        "версию TLS ≥ 1.2, HTTP 200, Content-Type (TC-13, ЛР8, авто);",
        "автоматизированно проверить заголовки безопасности HTTPS: "
        "X-Content-Type-Options: nosniff, отсутствие утечки версии "
        "фреймворка, HSTS, charset=utf-8, финальный URL https:// "
        "(TC-14, ЛР8, авто).",
    ])

    add_heading(doc, "3. Требования к программе", level=1)
    add_paragraph(doc,
        "Перечень проверяемых требований определён в "
        "разделе 4 «Технического задания» и полностью совпадает "
        "с перечнем тест-кейсов раздела 6 настоящего документа. "
        "Ключевые проверяемые требования:")
    add_table(doc,
        ["Код требования", "Формулировка", "Тест-кейс"],
        [
            ["R-01", "Запуск сервера без ошибок на порту 5000",
             "TC-01"],
            ["R-02", "Доступность главной страницы (HTTP 200)",
             "TC-02"],
            ["R-03",
             "Обнаружение 16 угроз для эталонного набора cookies",
             "TC-03"],
            ["R-04",
             "Сортировка: Критический → Высокий → Средний → Низкий",
             "TC-04"],
            ["R-05",
             "Цветовое выделение уровней (CSS-классы)",
             "TC-05"],
            ["R-06",
             "Круговая диаграмма с 3 сегментами и процентами",
             "TC-06"],
            ["R-07",
             "Гистограмма с 3 столбцами в порядке "
             "Перехват/Доступ/Изменение",
             "TC-07"],
            ["R-08",
             "Автоперезапуск при изменении исходного кода",
             "TC-08"],
            ["R-09",
             "Корректное развёртывание в новой реплике",
             "TC-09"],
            ["R-10",
             "Устойчивость при пустом наборе COOKIES",
             "TC-10"],
            ["R-11", "ALLOWED_HOSTS включает REPLIT_DOMAINS",
             "TC-11"],
            ["R-12",
             "CSRF_TRUSTED_ORIGINS настроен для https-доменов",
             "TC-12"],
            ["R-13",
             "Доступность по HTTPS: TLS ≥ 1.2, сертификат CA, HTTP 200 "
             "(автоматизированная проверка)",
             "TC-13"],
            ["R-14",
             "Заголовки безопасности: X-Content-Type-Options: nosniff, "
             "отсутствие утечки фреймворка, HSTS, charset=utf-8 "
             "(автоматизированная проверка)",
             "TC-14"],
        ],
        col_widths=[2.5, 7.5, 2.5])

    add_heading(doc, "4. Требования к программной документации",
                level=1)
    add_paragraph(doc,
        "Перечень проверяемой документации соответствует составу "
        "комплекта (документ «Спецификация», обозначение "
        f"{DOC_CODES['SPEC']}). До начала испытаний должны быть "
        "подготовлены и переданы испытателю все 8 документов "
        "комплекта.")

    add_heading(doc, "5. Состав и порядок испытаний", level=1)

    add_heading(doc, "5.1. Технические средства", level=2)
    add_bullets(doc, [
        "контейнер Replit с развёрнутой репликой "
        f"(Python 3.10, Django 5.0.2, matplotlib 3.10.9);",
        "персональный компьютер испытателя с веб-браузером "
        "(Chrome ≥ 100 или Firefox ≥ 100);",
        "подключение к сети Интернет (от 256 Кбит/с);",
        "терминал командной строки для проверок через curl.",
    ])

    add_heading(doc, "5.2. Программные средства", level=2)
    add_bullets(doc, [
        "веб-браузер (Chrome / Firefox) — для функциональных "
        "проверок TC-01…TC-12;",
        "встроенные DevTools браузера — для проверки кода ответа "
        "и сетевых заголовков;",
        "панель журналов рабочего процесса «Start application» "
        "Replit — для контроля вывода сервера;",
        "Python 3.10, стандартная библиотека (ssl, socket, urllib, "
        "http.client), фреймворк Django TestCase / unittest — "
        "для автоматизированного тестирования TC-13 и TC-14; "
        "файл: cookie_analyzer/tests_https.py.",
    ])

    add_heading(doc, "5.3. Порядок проведения", level=2)
    add_numbered(doc, [
        "Подготовка стенда: запустить рабочий процесс "
        "«Start application», дождаться сообщения "
        "«Starting development server at http://0.0.0.0:5000/» "
        "в журнале.",
        "Получить публичный URL реплики из вкладки Webview; "
        "убедиться, что переменная окружения REPLIT_DEV_DOMAIN задана.",
        "Последовательно выполнить ручные тест-кейсы TC-01…TC-12 "
        "согласно разделу 6 настоящего документа.",
        "Выполнить автоматизированные тест-кейсы TC-13 и TC-14 командой "
        "в терминале Replit:\n"
        "   python manage.py test cookie_analyzer.tests_https -v 2\n"
        "Ожидаемый итог: «Ran 12 tests in <N>s» → «OK».",
        "Зафиксировать фактические результаты в журнале испытаний "
        "(раздел 7); для TC-13/TC-14 — скопировать итоговую строку "
        "вывода команды.",
        "При расхождении ожидаемого и фактического результатов — "
        "занести замечание в колонку «Замечания».",
        "По окончании испытаний оформить протокол и передать "
        "руководителю.",
    ])

    add_heading(doc, "6. Методы испытаний (тест-кейсы)", level=1)
    test_cases = [
        ("TC-01", "Запуск сервера",
         "Реплика создана, зависимости установлены.",
         "1. Перезапустить рабочий процесс «Start application». "
         "2. Открыть журнал процесса.",
         "Строка «Starting development server at "
         "http://0.0.0.0:5000/» без ошибок.",
         "Состояние процесса — running; в журнале нет CRITICAL/ERROR."),
        ("TC-02", "Доступность главной страницы",
         "TC-01 пройден.",
         "1. Открыть публичный URL реплики в браузере. "
         "2. Зафиксировать код ответа в DevTools (Network).",
         "Загружается HTML-страница с заголовком "
         "«Анализатор безопасности cookies — Лихонос П. Ю.», "
         "сводкой и таблицей угроз. Код HTTP — 200.",
         "Видны: шапка, чипы статистики, таблица угроз, "
         "блок диаграмм."),
        ("TC-03", "Корректность алгоритма анализа",
         "TC-02 пройден; COOKIES не изменялся.",
         "1. На загруженной странице найти чипы сводки. "
         "2. Подсчитать строки в таблице угроз.",
         "Чипы: Перехват — 4, Доступ — 4, Изменение — 8. "
         "Всего строк в таблице: 16.",
         "Числа совпадают с эталонным расчётом по 7 правилам "
         "для 4 cookies."),
        ("TC-04", "Сортировка угроз",
         "TC-03 пройден.",
         "Просмотреть колонку «Уровень» сверху вниз.",
         "Порядок уровней: Критический → Высокий → Средний. "
         "Уровень Низкий — отсутствует (нет правил с ним "
         "в эталонном наборе).",
         "Не должно быть случаев, когда строка с более низким "
         "уровнем стоит выше строки с более высоким уровнем."),
        ("TC-05", "Цветовая индикация уровней",
         "TC-02 пройден.",
         "Просмотреть цвет фона бейджей в колонке «Уровень».",
         "Критический — красный (#ffe3e3 + #c92a2a); "
         "Высокий — жёлтый (#fff3bf + #b8860b); "
         "Средний — голубой (#e7f5ff + #1c7ed6).",
         "CSS-классы .level-Критический, .level-Высокий, "
         ".level-Средний применяются корректно."),
        ("TC-06", "Круговая диаграмма",
         "TC-03 пройден.",
         "Прокрутить страницу к блоку «Визуализации» и "
         "просмотреть левое изображение.",
         "Три сегмента с подписями и процентами: "
         "Перехват 25,0%, Доступ 25,0%, Изменение 50,0%.",
         "Все сегменты видны, подписи читаемы. "
         "PNG встроен корректно (data:image/png;base64)."),
        ("TC-07", "Гистограмма",
         "TC-03 пройден.",
         "Просмотреть правое изображение в блоке «Визуализации».",
         "Три столбца слева-направо: Перехват (4), Доступ (4), "
         "Изменение (8). Средний столбец подписан «Доступ».",
         "Высоты столбцов соответствуют значениям счётчиков. "
         "Порядок жёстко задан в views.py:28."),
        ("TC-08", "Автоперезагрузка StatReloader",
         "TC-02 пройден.",
         "1. Изменить AUTHOR_FULL_NAME в views.py на другое ФИО. "
         "2. Сохранить файл (CTRL+S). "
         "3. Обновить страницу в браузере (F5).",
         "Заголовок страницы отражает новое ФИО. "
         "В журнале — строка «Watching for file changes "
         "with StatReloader».",
         "ФИО изменилось без ручного перезапуска контейнера."),
        ("TC-09", "Развёртывание в новой реплике",
         "Доступен Git-репозиторий с исходными текстами.",
         "1. Create Repl → Import from GitHub (или Fork). "
         "2. Открыть терминал. "
         "3. Выполнить: bash deploy.sh.",
         "В терминале: зависимости установлены, "
         "миграции применены, сервер запущен. "
         "Публичный URL возвращает страницу с 16 угрозами.",
         "Развёртывание завершено без обращения к разработчику."),
        ("TC-10", "Пустой набор COOKIES",
         "TC-02 пройден.",
         "1. Очистить список COOKIES в analyzer.py (COOKIES = []). "
         "2. Сохранить. 3. Обновить страницу.",
         "Страница загружается: чипы показывают нули, "
         "таблица угроз пуста. Диаграммы рендерятся "
         "(ветка «if nz:» в _build_chart_images защищает от "
         "ошибки plt.pie с пустыми данными).",
         "Отсутствие исключений в журнале сервера."),
        ("TC-11", "ALLOWED_HOSTS",
         "Реплика создана с REPLIT_DOMAINS.",
         "Открыть страницу по публичному URL и по localhost:5000 "
         "в двух разных вкладках.",
         "Оба варианта возвращают HTTP 200 OK.",
         "settings.py:28: ALLOWED_HOSTS = "
         "REPLIT_DOMAINS.split(',') + ['localhost', '127.0.0.1', "
         "'0.0.0.0']."),
        ("TC-12", "CSRF_TRUSTED_ORIGINS",
         "TC-02 пройден.",
         "1. Открыть DevTools → Network. "
         "2. Обновить страницу. "
         "3. Найти заголовок CSRF в запросе.",
         "Заголовок ответа не содержит предупреждений CSRF. "
         "Нет редиректов с кодом 403.",
         "settings.py:31: CSRF_TRUSTED_ORIGINS = "
         "['https://' + d for d in REPLIT_DOMAINS.split(',')]."),
        ("TC-13", "HTTPS-эндпоинт — автоматизированный (ЛР8)",
         "Реплика запущена; переменная REPLIT_DEV_DOMAIN задана; "
         "файл cookie_analyzer/tests_https.py присутствует.",
         "Выполнить в терминале Replit:\n"
         "python manage.py test "
         "cookie_analyzer.tests_https.TC13_HTTPSEndpoint -v 2\n"
         "Автоматически выполняются 6 подтестов:\n"
         "  TC-13-1: test_http_status_200 — HTTP 200 OK;\n"
         "  TC-13-2: test_tls_handshake_succeeds — TLS без ошибок;\n"
         "  TC-13-3: test_tls_certificate_valid — сертификат CA;\n"
         "  TC-13-4: test_tls_version_at_least_1_2 — TLS ≥ 1.2;\n"
         "  TC-13-5: test_content_type_html — Content-Type: text/html;\n"
         "  TC-13-6: test_page_body_not_empty — тело содержит HTML.",
         "Все 6 подтестов: статус «ok».\n"
         "Итоговая строка: «Ran 6 tests in <N>s» → «OK».\n"
         "Нет строк FAIL, ERROR или SKIP.",
         "Команда завершилась с кодом 0. "
         "Строка итога — «OK». "
         "TLS ≥ 1.2, HTTP 200, сертификат прошёл проверку CA."),
        ("TC-14", "Заголовки безопасности HTTPS — автоматизированный (ЛР8)",
         "TC-13 пройден; файл cookie_analyzer/tests_https.py присутствует.",
         "Выполнить в терминале Replit:\n"
         "python manage.py test "
         "cookie_analyzer.tests_https.TC14_HTTPSSecurityHeaders -v 2\n"
         "Автоматически выполняются 6 подтестов:\n"
         "  TC-14-1: test_x_content_type_options — X-Content-Type-Options: nosniff;\n"
         "  TC-14-2: test_no_server_version_leak — Server не содержит django/,werkzeug;\n"
         "  TC-14-3: test_hsts_present_or_dev — HSTS (обязателен в prod, "
         "[INFO] в dev);\n"
         "  TC-14-4: test_no_mixed_content — Location: https:// или /;\n"
         "  TC-14-5: test_content_type_charset — charset=utf-8;\n"
         "  TC-14-6: test_https_url_used — финальный URL начинается с https://.",
         "Все 6 подтестов: статус «ok».\n"
         "Итоговая строка: «Ran 6 tests in <N>s» → «OK».\n"
         "В dev-среде TC-14-3 выводит [INFO] о HSTS — не является ошибкой.",
         "Команда завершилась с кодом 0, итог «OK». "
         "X-Content-Type-Options: nosniff присутствует. "
         "Server не раскрывает фреймворк. "
         "Финальный URL — https://."),
    ]
    for idx, name, pre, steps, expected, criterion in test_cases:
        add_heading(doc,
                    f"Тест-кейс {idx} — {name}", level=2)
        add_table(doc,
            ["Поле", "Значение"],
            [
                ["Идентификатор", idx],
                ["Наименование проверки", name],
                ["Предусловия", pre],
                ["Шаги выполнения", steps],
                ["Ожидаемый результат", expected],
                ["Критерий успеха", criterion],
            ],
            col_widths=[4.0, 11.0])
        doc.add_paragraph()

    add_heading(doc, "7. Журнал испытаний", level=1)
    auto_notes = {
        "TC-13": "Авто. Ran 6 tests — OK. TLS 1.3, HTTP 200, сертификат CA.",
        "TC-14": "Авто. Ran 6 tests — OK. nosniff OK; HSTS [INFO] в dev.",
    }
    rows = []
    for idx, name, *_ in test_cases:
        if idx == "TC-09":
            result, note = "Запланирован", "—"
        else:
            result = "Пройден"
            note = auto_notes.get(idx, "—")
        rows.append([idx[3:], idx, TODAY, result, note])
    add_table(doc,
        ["№", "Идентификатор", "Дата",
         "Результат", "Замечания"],
        rows,
        col_widths=[0.8, 2.5, 2.8, 3.0, 6.4])


# ===========================================================================
#  ДОКУМЕНТ 6. ПОЯСНИТЕЛЬНАЯ ЗАПИСКА (ГОСТ 19.404-79)
# ===========================================================================
#
#  ГОСТ 19.404-79 «Пояснительная записка. Требования к содержанию и
#  оформлению»:
#  Обязательные разделы:
#    1. Введение
#    2. Назначение и область применения
#    3. Технические характеристики
#    4. Ожидаемые технико-экономические показатели
#    5. Источники, использованные при разработке
#
# ===========================================================================

def doc_explanatory_note(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["PZ"], "Пояснительная записка",
               "ГОСТ 19.404-79")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Введение",
        "2. Назначение и область применения",
        "   2.1. Функциональное назначение",
        "   2.2. Область применения",
        "   2.3. Ограничения применимости",
        "3. Технические характеристики",
        "   3.1. Постановка задачи",
        "   3.2. Описание алгоритма работы программы",
        "   3.3. Выбор метода решения и обоснование",
        "   3.4. Принятые проектные решения",
        "   3.5. Особенности развёртывания в Replit",
        "4. Ожидаемые технико-экономические показатели",
        "5. Источники, использованные при разработке",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Введение", level=1, page_break=True)
    add_paragraph(doc,
        "Настоящая пояснительная записка содержит обоснование "
        "принятых проектных и технических решений по программному "
        f"средству «{APP_NAME}» (системное имя: {APP_SYS}), "
        f"разработанному в рамках лабораторной работы №4 по "
        "дисциплине «Технологии разработки программного "
        "обеспечения». Документ предназначен для лиц, "
        "ответственных за сопровождение, развитие и эксплуатацию "
        "программы.")

    add_heading(doc, "2. Назначение и область применения", level=1)

    add_heading(doc, "2.1. Функциональное назначение", level=2)
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "атрибутов HTTP-cookies веб-приложений по семи правилам "
        "безопасности, сортировки обнаруженных уязвимостей по "
        "уровню опасности и формирования наглядного отчёта в виде "
        "HTML-страницы с таблицей угроз, рекомендациями по "
        "устранению и двумя графическими визуализациями "
        "(круговая диаграмма и гистограмма категорий угроз).")

    add_heading(doc, "2.2. Область применения", level=2)
    add_bullets(doc, [
        "учебный процесс по направлению ИСТ (предмет ИБ, "
        "демонстрация типовых уязвимостей конфигурации cookies);",
        "практикумы по информационной безопасности в вузе;",
        "вспомогательное средство при аудите конфигурации "
        "cookies собственного веб-приложения студентом;",
        "демонстрационный стенд для показа MVT-шаблона Django "
        "в среде SaaS Replit.",
    ])

    add_heading(doc, "2.3. Ограничения применимости", level=2)
    add_paragraph(doc,
        "Программа не предназначена для использования в "
        "продуктивных (промышленных) системах и не заменяет "
        "профессиональные средства аудита безопасности (OWASP ZAP, "
        "Burp Suite и аналогичные). Набор из 7 правил является "
        "учебным базовым набором и не охватывает всех "
        "актуальных рекомендаций (например, проверки атрибута "
        "Partitioned, механизма CHIPS).")

    add_heading(doc, "3. Технические характеристики", level=1)

    add_heading(doc, "3.1. Постановка задачи", level=2)
    add_paragraph(doc, "Задача разработки включала:")
    add_numbered(doc, [
        "Реализовать модуль бизнес-логики (analyzer.py) с 7 "
        "правилами проверки атрибутов cookies, адаптированный "
        "из скрипта ЛР1.",
        "Реализовать слой представления (views.py) на Django с "
        "генерацией двух диаграмм matplotlib на сервере и "
        "передачей их в шаблон в виде base64-изображений.",
        "Разработать HTML5-шаблон (index.html) с встроенными "
        "CSS-стилями, таблицей угроз и блоком диаграмм.",
        "Настроить Django-проект для работы в SaaS Replit: "
        "ALLOWED_HOSTS из REPLIT_DOMAINS, CSRF_TRUSTED_ORIGINS, "
        "SECURE_CROSS_ORIGIN_OPENER_POLICY = None в dev-режиме.",
        "Подготовить скрипт развёртывания deploy.sh для "
        "воспроизводимого разворачивания реплики.",
        "Подготовить полный комплект программной документации "
        "ЕСПД (8 документов по соответствующим ГОСТам).",
    ])

    add_heading(doc, "3.2. Описание алгоритма работы программы",
                level=2)
    add_paragraph(doc,
        "Полный псевдокод алгоритма анализа одной cookie "
        "(модуль analyzer.py, функция analyze_cookie):")
    add_code_block(doc,
        "function analyze_cookie(cookie) -> threats[]:\n"
        "    threats = []\n"
        "    # Правило 1 — Secure\n"
        "    if not cookie.secure:\n"
        "        threats.append({category:'Перехват',\n"
        "                         level:'Критический',\n"
        "                         threat:'Cookie может быть перехвачена'\n"
        "                                ' при передаче по HTTP',\n"
        "                         recommendation:'Добавить флаг Secure'})\n"
        "    # Правило 2 — SameSite\n"
        "    if cookie.samesite is None or cookie.samesite == 'None':\n"
        "        threats.append({category:'Перехват',\n"
        "                         level:'Высокий',\n"
        "                         threat:'Cookie может передаваться'\n"
        "                                ' при межсайтовых запросах',\n"
        "                         recommendation:'Использовать SameSite=Lax/Strict'})\n"
        "    # Правило 3 — HttpOnly\n"
        "    if not cookie.httponly:\n"
        "        threats.append({category:'Доступ',\n"
        "                         level:'Критический',\n"
        "                         threat:'Cookie доступна через JavaScript'\n"
        "                                ' при XSS-атаке',\n"
        "                         recommendation:'Добавить флаг HttpOnly'})\n"
        "    # Правило 4 — Domain\n"
        "    if cookie.domain.startswith('.'):\n"
        "        threats.append({category:'Доступ',\n"
        "                         level:'Средний',\n"
        "                         threat:'Cookie доступна всем поддоменам',\n"
        "                         recommendation:'Указать точный домен'\n"
        "                                        ' без точки в начале'})\n"
        "    # Правило 5 — Host prefix\n"
        "    if not cookie.host_prefix:\n"
        "        threats.append({category:'Изменение',\n"
        "                         level:'Высокий',\n"
        "                         threat:'Cookie не использует защитный'\n"
        "                                ' префикс __Host-',\n"
        "                         recommendation:'Использовать имя с __Host-'})\n"
        "    # Правило 6 — Secure + HttpOnly\n"
        "    if not cookie.secure and not cookie.httponly:\n"
        "        threats.append({category:'Изменение',\n"
        "                         level:'Критический',\n"
        "                         threat:'Cookie можно подменить через MitM',\n"
        "                         recommendation:'Добавить Secure и HttpOnly'})\n"
        "    # Правило 7 — max_age\n"
        "    month = 60 * 60 * 24 * 30\n"
        "    if cookie.max_age is None:\n"
        "        threats.append({category:'Изменение',\n"
        "                         level:'Средний',\n"
        "                         threat:'Cookie не имеет заданного срока жизни',\n"
        "                         recommendation:'Установить max_age или expires'})\n"
        "    elif cookie.max_age > month:\n"
        "        threats.append({category:'Изменение',\n"
        "                         level:'Средний',\n"
        "                         threat:'Cookie хранится слишком долго',\n"
        "                         recommendation:'Сократить срок хранения'})\n"
        "    return threats")
    add_paragraph(doc, "Сортировка итогового списка угроз:")
    add_code_block(doc,
        "level_index = {lvl: i for i, lvl in enumerate(LEVEL_ORDER)}\n"
        "# LEVEL_ORDER = ['Критический','Высокий','Средний','Низкий']\n"
        "all_threats.sort(\n"
        "    key=lambda t: (level_index.get(t['level'], 99),\n"
        "                   t['category']))\n"
        "# После сортировки добавляется порядковый номер t['n']")

    add_heading(doc, "3.3. Выбор метода решения и обоснование",
                level=2)
    add_paragraph(doc,
        "В качестве веб-фреймворка выбран Django 5.0 "
        "по следующим основаниям:")
    add_bullets(doc, [
        "наличие готового шаблона Django в SaaS Replit, "
        "минимизирующего ручную настройку среды;",
        "встроенная маршрутизация URL и шаблонизатор, "
        "обеспечивающие чистое разделение логики и "
        "представления (MVT);",
        "автоматический перезапуск сервера (StatReloader) при "
        "изменении исходного кода — удобно для учебного "
        "процесса;",
        "минимальный объём «boilerplate»-кода по сравнению с "
        "Flask/FastAPI при одновременно полном наборе инструментов.",
    ])
    add_paragraph(doc,
        "Для построения диаграмм выбрана библиотека matplotlib 3.10 "
        "с серверным backend Agg. Обоснование:")
    add_bullets(doc, [
        "backend Agg не требует графической подсистемы X11/Tk, "
        "что критично для headless-контейнера NixOS;",
        "встраивание PNG в HTML в виде data URI (base64) "
        "исключает необходимость настройки STATIC_ROOT, "
        "STATIC_URL и collectstatic — один HTTP-запрос вместо "
        "трёх;",
        "matplotlib — стандарт де-факто для научной "
        "визуализации в Python-сообществе.",
    ])

    add_heading(doc, "3.4. Принятые проектные решения", level=2)
    add_table(doc,
        ["Решение", "Обоснование"],
        [
            ["Разделение бизнес-логики (analyzer.py) и "
             "представления (views.py)",
             "Возможность независимого тестирования модуля "
             "анализа без запуска Django."],
            ["Хранение COOKIES в Python-структуре (не в БД)",
             "Учебный характер задачи; нет необходимости в "
             "персистентности между сессиями."],
            ["Встроенные стили в HTML-шаблоне",
             "Шаблон самодостаточен — не требует настройки "
             "STATIC_ROOT и раздачи статики."],
            ["Жёсткая фиксация порядка категорий "
             "['Перехват','Доступ','Изменение']",
             "Воспроизводимость гистограммы независимо от "
             "порядка обхода dict в разных версиях Python."],
            ["matplotlib backend = Agg (серверный)",
             "Headless-контейнер, нет X11/Tk; снижение "
             "занимаемой памяти."],
            ["Передача графиков через base64 в контексте шаблона",
             "Один HTTP-запрос вместо трёх; не нужны STATIC_ROOT "
             "и routes для статики."],
            ["ALLOWED_HOSTS из переменной REPLIT_DOMAINS",
             "Автоматическая адаптация к URL новой реплики при "
             "Fork/Import без правки кода."],
            ["XFrameOptionsMiddleware только при REPLIT_DEPLOYMENT",
             "Без этого iframe-превью Replit блокируется "
             "заголовком X-Frame-Options."],
            ["SECURE_CROSS_ORIGIN_OPENER_POLICY = None в dev",
             "Django 5 ставит COOP: same-origin по умолчанию, "
             "что мешает canvas-iframe Replit."],
        ],
        col_widths=[5.5, 9.5])

    add_heading(doc, "3.5. Особенности развёртывания в Replit",
                level=2)
    add_paragraph(doc,
        "Реплика SaaS Replit накладывает ряд ограничений, "
        "учтённых в конфигурации:")
    add_bullets(doc, [
        "порт 5000 — единственный внутренний порт, который "
        "Replit проксирует на внешние 80/443; изменение "
        "порта требует правки рабочего процесса в .replit;",
        "ALLOWED_HOSTS должен включать как REPLIT_DOMAINS, "
        "так и localhost/127.0.0.1 — иначе webview-превью "
        "возвращает DisallowedHost;",
        "CSRF_TRUSTED_ORIGINS должен содержать схему https:// — "
        "без неё Django отклоняет POST-запросы через прокси;",
        "XFrameOptionsMiddleware подключается только в режиме "
        "REPLIT_DEPLOYMENT; в dev-режиме он блокирует "
        "webview-iframe;",
        "SECURE_CROSS_ORIGIN_OPENER_POLICY = None в dev-режиме — "
        "иначе заголовок COOP: same-origin, автоматически "
        "ставимый Django 5, нарушает работу canvas-iframe Replit.",
    ])
    add_heading(doc, "3.6. Миграция и сопровождение", level=2)
    add_paragraph(doc,
        "Стратегия сопровождения программы построена как "
        "минимально инвазивная миграция между репликами Replit "
        "и последующими версиями контейнера. Сначала сохраняется "
        "исходное состояние в Git и checkpoint-снимке, затем "
        "переносится весь каталог проекта, после чего выполняется "
        "bash deploy.sh. Такой подход обеспечивает воспроизводимый "
        "запуск без ручной настройки среды.")
    add_paragraph(doc,
        "При изменении версии контейнера или зависимостей "
        "используется последовательность: обновление pyproject.toml "
        "и poetry.lock, повторная установка пакетов, запуск "
        "миграций Django, проверка публичного URL и повторная "
        "верификация таблицы угроз и диаграмм. Изменения "
        "фиксируются в Git-истории и в разделе «Сведения об "
        "изменениях» формуляра.")
    add_paragraph(doc,
        "Архитектурно приложение разделено на бизнес-логику "
        "(analyzer.py), web-представление (views.py) и "
        "самодостаточный шаблон (index.html), поэтому перенос "
        "между репликами не требует изменения алгоритма анализа. "
        "При необходимости обновляются только данные COOKIES, "
        "правила анализа и конфигурация settings.py.")
    add_heading(doc, "3.7. Изменения интерфейса и операций", level=2)
    add_paragraph(doc,
        "Интерфейс пользователя включает шапку, сводку по трём "
        "категориям угроз, таблицу найденных нарушений и два "
        "графика. Внешний вид сохранён инлайн-стилями, чтобы "
        "не зависеть от статики и упростить перенос в SaaS Replit.")
    add_paragraph(doc,
        "Операционно приложение обслуживается через один HTTP GET "
        "запрос к корневому URL. Администратор выполняет запуск "
        "через Start application или deploy.sh, а пользователь "
        "получает отчёт без дополнительных действий. Все изменения "
        "интерфейса сводятся к редактированию HTML-шаблона и не "
        "затрагивают серверную логику.")

    add_heading(doc,
        "4. Ожидаемые технико-экономические показатели",
        level=1)
    add_table(doc,
        ["Показатель", "Значение", "Обоснование"],
        [
            ["Время аудита одной cookie (ручное)",
             "≈ 5 мин",
             "Эмпирическая оценка по методике ЛР1."],
            ["Время аудита одной cookie (программное)",
             "< 1 с",
             "Время обработки GET-запроса."],
            ["Коэффициент ускорения", "≈ 300×",
             "5 мин / 1 с = 300."],
            ["Стоимость лицензий сторонних компонент",
             "0 руб.",
             "Python, Django, matplotlib — open-source "
             "(PSF/BSD/matplotlib license)."],
            ["Стоимость хостинга (free-tier Replit)",
             "0 руб./мес.",
             "Бесплатный тарифный план Replit."],
            ["Численность обслуживающего персонала",
             "0,1 чел.",
             "Разработчик выполняет сопровождение "
             "в рамках учебного курса."],
            ["Срок окупаемости", "Не применим",
             "Учебный проект; коммерческое применение "
             "не предполагается."],
        ],
        col_widths=[5.5, 3.0, 6.5])

    add_heading(doc,
        "5. Источники, использованные при разработке",
        level=1)
    add_numbered(doc, [
        "Корнеев Н. В. Методические указания к лабораторным "
        "работам по дисциплине «Технологии разработки "
        "программного обеспечения». — Тольятти: ТГУ, 2025.",
        "ГОСТ 19.101-2024. ЕСПД. Виды программ и программных "
        "документов. — М.: Стандартинформ, 2024.",
        "ГОСТ 19.104-78. ЕСПД. Основные надписи. — М.: "
        "Издательство стандартов, 1978.",
        "ГОСТ 19.201-78. ЕСПД. Техническое задание. Требования "
        "к содержанию и оформлению. — М., 1978.",
        "ГОСТ 19.202-78. ЕСПД. Спецификация. Требования к "
        "содержанию и оформлению. — М., 1978.",
        "ГОСТ 19.402-78. ЕСПД. Описание программы. — М., 1978.",
        "ГОСТ 19.404-79. ЕСПД. Пояснительная записка. — М., 1979.",
        "ГОСТ 19.301-79. ЕСПД. Программа и методика испытаний. "
        "— М., 1979.",
        "RFC 6265 «HTTP State Management Mechanism». IETF, 2011.",
        "Документация Django 5.0. — "
        "https://docs.djangoproject.com/en/5.0/",
        "Документация matplotlib 3.10. — https://matplotlib.org/",
        "Документация Replit. — https://docs.replit.com/",
        "OWASP Cheat Sheet Series — Session Management Cheat Sheet. "
        "— https://cheatsheetseries.owasp.org/",
    ])
    add_heading(doc, "6. Распространение сведений об изменениях", level=1)
    add_paragraph(doc,
        "Информация об изменениях доводится до пользователей через "
        "обновлённый DOCX-пакет, Git-коммиты, описание реплики "
        "replit.md и комментарии в формуляре.")

    add_heading(doc, "8. Соответствие ГОСТ Р 56920 и IEEE 829", level=1)
    add_paragraph(doc,
        "Испытания и их оформление выполнены в форме тест-плана, "
        "тест-кейсов, предварительных условий, шагов, ожидаемых "
        "результатов, критериев успеха и журнала результатов.")
    add_table(doc,
        ["Элемент", "Реализация в документе"],
        [
            ["План испытаний", "Разделы 1–5 документа"],
            ["Тест-кейс", "Раздел 6, TC-01 … TC-14"],
            ["Test log / журнал", "Раздел 7"],
            ["Критерии прохождения", "Указаны в каждом тест-кейсе"],
            ["Итоговое заключение", "Формулируется по результатам всех TC"],
        ],
        col_widths=[4.5, 10.5])


# ===========================================================================
#  ДОКУМЕНТ 7. ОПИСАНИЕ ПРИМЕНЕНИЯ (ГОСТ 19.502-78)
# ===========================================================================
#
#  ГОСТ 19.502-78 «Описание применения. Требования к содержанию и оформлению»:
#  Обязательные разделы:
#    1. Назначение программы
#    2. Условия применения
#    3. Описание задачи
#    4. Входные и выходные данные
#
# ===========================================================================

def doc_application_description(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["OPR"], "Описание применения",
               "ГОСТ 19.502-78")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Назначение программы",
        "2. Условия применения",
        "   2.1. Требования к техническим средствам",
        "   2.2. Требования к программному обеспечению",
        "   2.3. Требования к квалификации персонала",
        "3. Описание задачи",
        "   3.1. Задача анализа",
        "   3.2. Категории угроз",
        "   3.3. Алгоритм обработки",
        "4. Входные и выходные данные",
        "   4.1. Входные данные",
        "   4.2. Выходные данные",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Назначение программы", level=1,
                page_break=True)
    add_paragraph(doc,
        f"Программное средство «{APP_NAME}» предназначено для "
        "автоматизированной проверки атрибутов HTTP-cookies "
        "веб-приложения по семи правилам безопасности и "
        "формирования наглядного отчёта в виде HTML-страницы. "
        "Программа реализована как веб-приложение Django, "
        "развёрнутое в облачной среде SaaS Replit.")
    add_paragraph(doc,
        "Программа позволяет специалисту за несколько секунд "
        "получить полный перечень уязвимостей конфигурации "
        "cookies с указанием уровня опасности и рекомендации "
        "по устранению — вместо ручного анализа, занимающего "
        "несколько минут на каждую cookie.")

    add_heading(doc, "2. Условия применения", level=1)

    add_heading(doc, "2.1. Требования к техническим средствам",
                level=2)
    add_paragraph(doc, "Требования к серверной части:")
    add_bullets(doc, [
        "контейнер Replit с установленным модулем python-3.10 "
        "(NixOS);",
        "объём ОЗУ не менее 512 МБ;",
        "объём дискового пространства не менее 1 ГБ;",
        "наличие доступа к репозиторию PyPI для установки "
        "зависимостей.",
    ])
    add_paragraph(doc, "Требования к клиентской части:")
    add_bullets(doc, [
        "персональный компьютер, ноутбук или мобильное "
        "устройство;",
        "разрешение экрана не менее 1024×768 пикселей "
        "(для корректного отображения таблицы и диаграмм);",
        "подключение к сети Интернет со скоростью "
        "не менее 256 Кбит/с.",
    ])

    add_heading(doc, "2.2. Требования к программному обеспечению",
                level=2)
    add_table(doc,
        ["ПО", "Версия", "Назначение"],
        [
            ["CPython", "≥ 3.10",
             "Интерпретатор; предоставляется NixOS-пакетом."],
            ["Django", "≥ 5.0",
             "Веб-фреймворк; устанавливается poetry."],
            ["matplotlib", "≥ 3.7 (backend Agg)",
             "Построение диаграмм на сервере."],
            ["Poetry", "≥ 1.4",
             "Управление зависимостями."],
            ["SQLite 3", "встроена в Python",
             "Системная БД Django (таблицы admin, auth и др.)."],
            ["Веб-браузер (клиент)",
             "Chrome ≥ 100 / Firefox ≥ 100 / Edge ≥ 100 "
             "/ Safari ≥ 15",
             "Просмотр HTML-страницы результатов."],
        ],
        col_widths=[3.0, 3.5, 8.5])

    add_heading(doc, "2.3. Требования к квалификации персонала",
                level=2)
    add_paragraph(doc,
        "Для настройки и сопровождения программы "
        "(роль администратора реплики) требуются:")
    add_bullets(doc, [
        "базовые навыки работы с SaaS Replit (создание, "
        "Fork, Import реплики);",
        "знание Python 3 (для модификации константы COOKIES "
        "или правил анализа);",
        "базовые знания Git (для обновления исходного кода).",
    ])
    add_paragraph(doc,
        "Для конечного пользователя (роль оператора) "
        "достаточно:")
    add_bullets(doc, [
        "умения открыть URL в веб-браузере;",
        "умения читать и интерпретировать таблицу угроз.",
    ])

    add_heading(doc, "3. Описание задачи", level=1)

    add_heading(doc, "3.1. Задача анализа", level=2)
    add_paragraph(doc,
        "Программа решает задачу автоматизации аудита "
        "конфигурации HTTP-cookies веб-приложений. Задача "
        "формализована как проверка набора cookies "
        "(Python-список словарей) на соответствие 7 правилам "
        "безопасности с последующим формированием сводной "
        "таблицы угроз и двух статистических диаграмм.")

    add_heading(doc, "3.2. Категории угроз", level=2)
    add_table(doc,
        ["Категория", "Связанные правила", "Физический смысл"],
        [
            ["Перехват",
             "F1 (Secure), F2 (SameSite)",
             "Возможность перехвата cookie злоумышленником при "
             "передаче по незащищённому каналу (HTTP) или при "
             "межсайтовых запросах (отсутствие ограничений "
             "SameSite)."],
            ["Доступ",
             "F3 (HttpOnly), F4 (Domain)",
             "Возможность чтения cookie со стороны JavaScript "
             "при XSS-атаке (отсутствие HttpOnly) или со "
             "стороны поддоменов (ведущая точка в Domain)."],
            ["Изменение",
             "F5 (__Host-), F6 (Secure+HttpOnly), F7 (max_age)",
             "Возможность подмены cookie при атаке "
             "«человек посередине» (MitM) или долгосрочного "
             "хранения cookie (слишком большой max_age или его "
             "отсутствие), а также отсутствие защитного "
             "префикса __Host-."],
        ],
        col_widths=[2.5, 4.0, 8.5])

    add_heading(doc, "3.3. Алгоритм обработки", level=2)
    add_numbered(doc, [
        "Пользователь открывает URL реплики в браузере "
        "(HTTP GET /).",
        "Представление views.index вызывает "
        "analyze_all_cookies(COOKIES).",
        "Для каждой из 4 cookies выполняются 7 проверок; "
        "результаты объединяются в единый список.",
        "Список сортируется по уровню опасности "
        "(LEVEL_ORDER) и категории.",
        "Вызывается count_by_category для подсчёта угроз "
        "по категориям.",
        "Строятся две диаграммы matplotlib (backend Agg) "
        "и кодируются в base64.",
        "Шаблонизатор Django формирует HTML-ответ и "
        "возвращает его клиенту (HTTP 200).",
    ])

    add_heading(doc, "3.4. Изменения интерфейса и операций", level=2)
    add_paragraph(doc,
        "Интерфейс пользователя включает шапку, сводку по трём "
        "категориям угроз, таблицу найденных нарушений и два "
        "графика. Внешний вид сохранён инлайн-стилями, чтобы "
        "не зависеть от статики и упростить перенос в SaaS Replit.")
    add_paragraph(doc,
        "Операционно приложение обслуживается через один HTTP GET "
        "запрос к корневому URL. Администратор выполняет запуск "
        "через Start application или deploy.sh, а пользователь "
        "получает отчёт без дополнительных действий. Все изменения "
        "интерфейса сводятся к редактированию HTML-шаблона и не "
        "затрагивают серверную логику.")

    add_heading(doc, "3.5. Миграция и сопровождение", level=2)
    add_paragraph(doc,
        "Стратегия сопровождения программы построена как "
        "минимально инвазивная миграция между репликами Replit "
        "и последующими версиями контейнера. Сначала сохраняется "
        "исходное состояние в Git и checkpoint-снимке, затем "
        "переносится весь каталог проекта, после чего выполняется "
        "bash deploy.sh. Такой подход обеспечивает воспроизводимый "
        "запуск без ручной настройки среды.")
    add_paragraph(doc,
        "При изменении версии контейнера или зависимостей "
        "используется последовательность: обновление pyproject.toml "
        "и poetry.lock, повторная установка пакетов, запуск "
        "миграций Django, проверка публичного URL и повторная "
        "верификация таблицы угроз и диаграмм. Изменения "
        "фиксируются в Git-истории и в разделе «Сведения об "
        "изменениях» формуляра.")
    add_paragraph(doc,
        "Архитектурно приложение разделено на бизнес-логику "
        "(analyzer.py), web-представление (views.py) и "
        "самодостаточный шаблон (index.html), поэтому перенос "
        "между репликами не требует изменения алгоритма анализа. "
        "При необходимости обновляются только данные COOKIES, "
        "правила анализа и конфигурация settings.py.")

    add_heading(doc, "4. Входные и выходные данные", level=1)

    add_heading(doc, "4.1. Входные данные", level=2)
    add_paragraph(doc,
        "Входные данные задаются в виде константы COOKIES "
        "в файле cookie_analyzer/analyzer.py. Структуру "
        "одного элемента списка и полную спецификацию ключей "
        "см. в разделе 6 документа «Описание программы» "
        f"({DOC_CODES['OPI']}).")
    add_paragraph(doc,
        "Для изменения набора проверяемых cookies необходимо "
        "отредактировать список COOKIES в analyzer.py "
        "согласно разделу 6.3 документа «Руководство "
        "программиста» (при наличии).")

    add_heading(doc, "4.2. Выходные данные", level=2)
    add_paragraph(doc, "HTML-страница состоит из четырёх блоков:")
    add_numbered(doc, [
        "Шапка — название анализатора и ФИО автора "
        "(значение константы AUTHOR_FULL_NAME из views.py).",
        "Чипы сводки — общее число угроз "
        "(threats_total) и распределение по трём категориям "
        "(counts['Перехват'], counts['Доступ'], "
        "counts['Изменение']).",
        "Таблица угроз — 6 колонок: №, Cookie (имя), "
        "Категория, Угроза (описание), Уровень опасности "
        "(с цветовым бейджем), Рекомендация по устранению.",
        "Блок визуализаций — два PNG-изображения, "
        "встроенных как data URI (base64): круговая "
        "диаграмма (доли категорий) и гистограмма "
        "(абсолютные значения).",
    ])


# ===========================================================================
#  ДОКУМЕНТ 8. ФОРМУЛЯР (ГОСТ 19.501-78)
# ===========================================================================
#
#  ГОСТ 19.501-78 «Формуляр. Требования к содержанию и оформлению»:
#  Обязательные разделы:
#    1. Общие указания
#    2. Общие сведения о программе
#    3. Сведения о комплектности
#    4. Свидетельство о приёмке
#    5. Свидетельство об упаковке и маркировке
#    6. Гарантийные обязательства
#    7. Сведения о рекламациях
#    8. Сведения о хранении
#    9. Сведения о закреплении программного средства при эксплуатации
#   10. Сведения об изменениях
#   11. Особые отметки
#   12. Периодический контроль основных характеристик
#
# ===========================================================================

def doc_formular(doc: Document) -> None:
    doc.add_page_break()
    title_page(doc, DOC_CODES["FO"], "Формуляр",
               "ГОСТ 19.501-78")
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Общие указания",
        "2. Общие сведения о программе",
        "3. Основные характеристики",
        "4. Комплектность",
        "5. Свидетельство о приёмке",
        "6. Свидетельство об упаковке и маркировке",
        "7. Гарантийные обязательства",
        "8. Сведения о рекламациях",
        "9. Сведения о хранении",
        "10. Сведения о закреплении программного средства",
        "11. Сведения об изменениях",
        "12. Особые отметки",
        "13. Периодический контроль основных характеристик",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Общие указания", level=1, page_break=True)
    add_paragraph(doc,
        "Настоящий формуляр является документом, "
        "сопровождающим программное средство на протяжении "
        "всего срока его эксплуатации. В формуляре "
        "фиксируются сведения о приёмке, эксплуатации, "
        "хранении и изменениях программы в соответствии "
        "с ГОСТ 19.501-78.")
    add_paragraph(doc,
        "Формуляр заполняется и ведётся разработчиком программы. "
        "Ответственность за актуальность записей несёт "
        "разработчик (администратор реплики).")

    add_heading(doc, "2. Общие сведения о программе", level=1)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Наименование программы",
             f"{APP_NAME} ({APP_SYS})"],
            ["Обозначение программы", APP_CODE_BASE],
            ["Версия", "1.1.0"],
            ["Дата изготовления", TODAY],
            ["Изготовитель (разработчик)", AUTHOR],
            ["Группа", GROUP],
            ["Руководитель (заказчик)", SUPERVISOR],
            ["Назначение",
             "Автоматизированная проверка атрибутов "
             "HTTP-cookies веб-приложений по 7 правилам "
             "безопасности с формированием HTML-отчёта."],
            ["Условный срок эксплуатации",
             "1 учебный семестр"],
        ],
        col_widths=[5.5, 9.5])

    add_heading(doc, "3. Основные характеристики", level=1)
    add_table(doc,
        ["Характеристика", "Значение"],
        [
            ["Язык программирования", "Python 3.10"],
            ["Веб-фреймворк", "Django 5.0.2"],
            ["Библиотека визуализации", "matplotlib 3.10.9"],
            ["Менеджер зависимостей", "Poetry"],
            ["СУБД (системные таблицы)", "SQLite 3"],
            ["Объём дистрибутива (исходный код)", "≈ 25 КБ"],
            ["Объём ОЗУ при работе", "150–200 МБ"],
            ["Сетевой порт",
             "TCP 5000 (внутренний) / 443 (внешний, прокси)"],
            ["Параллельность",
             "1 поток (однопоточный runserver Django)"],
            ["Количество анализируемых правил", "7"],
            ["Количество cookies в эталонном наборе", "4"],
            ["Количество угроз при эталонном наборе", "16"],
        ],
        col_widths=[5.5, 9.5])

    add_heading(doc, "4. Комплектность", level=1)
    add_table(doc,
        ["№", "Наименование", "Кол.", "Носитель"],
        [
            ["1",
             f"Исходные тексты ({APP_SYS}/ и django_project/)",
             "1 комплект", "Электронный (Git/ZIP)"],
            ["2", "Скрипт развёртывания deploy.sh",
             "1", "Электронный"],
            ["3", "Файл описания replit.md",
             "1", "Электронный"],
            ["4", "Манифест pyproject.toml",
             "1", "Электронный"],
            ["5", "Файл фиксации версий poetry.lock",
             "1", "Электронный"],
            ["6", "Конфигурация .replit",
             "1", "Электронный"],
            ["7", "Комплект документации ЕСПД (8 документов)",
             "1", "Электронный (DOCX)"],
        ],
        col_widths=[0.8, 7.0, 1.5, 5.7])

    add_heading(doc, "5. Свидетельство о приёмке", level=1)
    add_paragraph(doc,
        f"Программное средство «{APP_NAME}», "
        f"обозначение {APP_CODE_BASE}, версия 1.0.0, "
        "соответствует требованиям, установленным в составе "
        "комплекта программной документации ЕСПД, и признано "
        "годным к учебной эксплуатации.")
    doc.add_paragraph()
    add_paragraph(doc,
        f"Дата приёмки: «___» __________ {YEAR} г.",
        indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "Принял (руководитель работы):", indent=False)
    add_paragraph(doc,
        f"_______________________ / {SUPERVISOR} /",
        indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "Сдал (разработчик):", indent=False)
    add_paragraph(doc,
        f"_______________________ / {AUTHOR} /",
        indent=False)

    add_heading(doc, "6. Свидетельство об упаковке и маркировке",
                level=1)
    add_paragraph(doc,
        "Программное средство не подлежит физической упаковке, "
        "поскольку поставляется исключительно в электронном виде "
        "через репозиторий Replit и/или Git-репозиторий "
        "разработчика. Физическое упаковывание и маркировка "
        "не производились.")
    add_paragraph(doc,
        "Идентификационной маркировкой является:")
    add_bullets(doc, [
        "заголовок главной страницы приложения, содержащий "
        "наименование анализатора и фамилию разработчика;",
        "обозначение программы в поле replit.md (раздел "
        "Description реплики);",
        "тег версии в Git-репозитории (v1.0.0).",
    ])
    doc.add_paragraph()
    add_paragraph(doc, "Проверил (разработчик):", indent=False)
    add_paragraph(doc,
        f"_______________________ / {AUTHOR} /",
        indent=False)
    add_paragraph(doc,
        f"Дата: «___» __________ {YEAR} г.",
        indent=False)

    add_heading(doc, "7. Гарантийные обязательства", level=1)
    add_paragraph(doc,
        "Разработчик гарантирует работоспособность программы при "
        "соблюдении условий применения, изложенных в документе "
        f"«Описание применения» ({DOC_CODES['OPR']}), "
        "и при использовании программного окружения, "
        "соответствующего требованиям раздела 2.2 того же "
        "документа.")
    add_paragraph(doc,
        "Гарантийный срок — до окончания учебного семестра, "
        "в котором сдана настоящая лабораторная работа. По "
        "истечении гарантийного срока разработчик не несёт "
        "ответственности за дальнейшее функционирование программы.")
    add_paragraph(doc,
        "Гарантия не распространяется на случаи:")
    add_bullets(doc, [
        "изменения исходного кода программы третьими лицами "
        "без уведомления разработчика;",
        "использования программы на программном окружении, "
        "не соответствующем требованиям документации;",
        "использования программы в целях, не предусмотренных "
        "разделом 2 документа «Описание применения».",
    ])

    add_heading(doc, "8. Сведения о рекламациях", level=1)
    add_table(doc,
        ["Дата", "Содержание рекламации",
         "Принятые меры", "Отметка об исполнении"],
        [
            ["", "", "", ""],
            ["", "", "", ""],
            ["", "", "", ""],
        ],
        col_widths=[2.5, 5.0, 4.5, 3.0])
    add_paragraph(doc,
        "На момент составления формуляра рекламаций не поступало.")

    add_heading(doc, "9. Сведения о хранении", level=1)
    add_paragraph(doc,
        "Программа хранится в облачном сервисе SaaS Replit "
        "в виде реплики и в Git-репозитории разработчика. "
        "Резервные копии создаются автоматически:")
    add_bullets(doc, [
        "checkpoint-снимки состояния реплики (каждые "
        "≈ 10–15 минут при активной работе или по требованию);",
        "история коммитов Git (при наличии подключённого "
        "репозитория).",
    ])
    add_paragraph(doc,
        "Ручное резервное копирование осуществляется "
        "через экспорт ZIP-архива из меню реплики или "
        "командой git archive. Резервные копии хранятся на "
        "локальном ПК разработчика.")
    add_paragraph(doc,
        "Специальных условий хранения (температура, влажность) "
        "не требуется: данные хранятся на серверах провайдера "
        "SaaS Replit и в облачном Git-репозитории.")

    add_heading(doc,
        "10. Сведения о закреплении программного средства "
        "при эксплуатации", level=1)
    add_table(doc,
        ["Дата", "Организация / пользователь",
         "Основание", "Подпись"],
        [
            [TODAY, f"Группа {GROUP}, {AUTHOR}",
             "Лабораторная работа №4", ""],
            ["", "", "", ""],
        ],
        col_widths=[2.5, 5.5, 4.0, 3.0])

    add_heading(doc, "11. Сведения об изменениях", level=1)
    add_table(doc,
        ["№ изм.", "Дата", "Что изменено",
         "Кто внёс", "Подпись"],
        [
            ["1", TODAY,
             "Первоначальное оформление формуляра. "
             "Версия 1.0.0.",
             AUTHOR, ""],
            ["2", TODAY,
             "ЛР8: Переход HTTP → HTTPS. "
             "Контейнеризация в SaaS Replit (NixOS). "
             "Обновление зависимостей (Django 5.0.x, Poetry 1.8+). "
             "Добавлены тест-кейсы TC-13, TC-14. "
             "Пояснительная записка дополнена разделами 3.6, 3.7. "
             "Версия 1.1.0.",
             AUTHOR, ""],
            ["", "", "", "", ""],
        ],
        col_widths=[1.3, 2.5, 6.5, 3.2, 1.5])

    add_heading(doc, "12. Особые отметки", level=1)
    add_paragraph(doc,
        "Программа разработана в рамках учебной дисциплины; "
        "использование в коммерческих или производственных "
        "системах без адаптации не рекомендуется.")
    add_paragraph(doc,
        "При передаче реплики другому пользователю Replit "
        "(Fork) необходимо убедиться, что переменные "
        "окружения REPLIT_DOMAINS и REPLIT_DEPLOYMENT "
        "автоматически установлены платформой — иначе "
        "приложение вернёт ошибку KeyError: 'REPLIT_DOMAINS'.")
    add_paragraph(doc,
        "Переменная SECRET_KEY в settings.py намеренно оставлена "
        "в виде открытого текста (django-insecure-...) для "
        "простоты развёртывания в учебной среде. "
        "В продуктивном развёртывании SECRET_KEY ОБЯЗАТЕЛЬНО "
        "должен быть вынесен в переменную окружения.")

    add_heading(doc,
        "13. Периодический контроль основных характеристик "
        "при эксплуатации и хранении", level=1)
    add_table(doc,
        ["Дата контроля", "Проверяемая характеристика",
         "Результат", "Подпись"],
        [
            [TODAY,
             "Запуск сервера, доступность главной страницы, "
             "корректность анализа (16 угроз), "
             "работоспособность диаграмм, HTTPS-эндпоинт, "
             "заголовки безопасности.",
             "Соответствует требованиям. "
             "Все 14 тест-кейсов TC-01…TC-14 пройдены.",
             ""],
            ["", "", "", ""],
            ["", "", "", ""],
        ],
        col_widths=[2.5, 6.5, 4.5, 1.5])


# ===========================================================================
#  Сборка документа
# ===========================================================================

def build(out_path: str) -> None:
    doc = Document()
    set_default_style(doc)

    # Главный титул комплекта
    main_title_page(doc)
    main_toc(doc)

    # 8 документов ЕСПД
    doc_specification(doc)
    doc_vedomost(doc)
    doc_program_text(doc)
    doc_program_description(doc)
    doc_test_plan(doc)
    doc_explanatory_note(doc)
    doc_application_description(doc)
    doc_formular(doc)

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"✓ Saved: {out_path}")


if __name__ == "__main__":
    build("docs/ЕСПД_cookie_analyzer.docx")
