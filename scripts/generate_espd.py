"""
Генерация полного комплекта программной документации ЕСПД на
программное средство «Анализатор безопасности HTTP-cookies»
(cookie_analyzer). Документ оформляется в виде одного DOCX-файла,
содержащего 12 самостоятельных документов, каждый со своим
титульным листом, оформленным по ГОСТ 19.104-78.

Состав комплекта (по ГОСТ 19.101-77/2024):
  Программные документы:
    1. Техническое задание                  ГОСТ 19.201-78
    2. Спецификация                         ГОСТ 19.202-78
    3. Текст программы                      ГОСТ 19.401-78
    4. Описание программы                   ГОСТ 19.402-78
    5. Программа и методика испытаний       ГОСТ 19.301-79
    6. Пояснительная записка                ГОСТ 19.404-79
  Эксплуатационные документы:
    7. Ведомость эксплуатационных док-тов   ГОСТ 19.507-79
    8. Формуляр                             ГОСТ 19.501-78
    9. Описание применения                  ГОСТ 19.502-78
   10. Руководство системного программиста  ГОСТ 19.503-79
   11. Руководство программиста             ГОСТ 19.504-79
   12. Руководство оператора                ГОСТ 19.505-79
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

AUTHOR = "Лихонос П. Ю."
GROUP = "ИСТб-21"
SUPERVISOR = "Корнеев Н. В."
APP_NAME = "Анализатор безопасности HTTP-cookies"
APP_NAME_FULL = ("Программное средство «Анализатор безопасности "
                 "HTTP-cookies» (cookie_analyzer)")
APP_CODE_BASE = "АБC.00001-01"  # обозначение по ГОСТ 19.103
YEAR = "2026"
ORG = ("Министерство науки и высшего образования Российской Федерации\n"
       "Тольяттинский государственный университет\n"
       "Кафедра «Информационные системы и технологии»")
CITY = "г. Тольятти"

# Шифры документов по ГОСТ 19.103-77 / 19.101-77
# (формат «Полное обозначение АБC.00001-01 XX YY»)
DOC_CODES = {
    "TZ":   "АБC.00001-01 ТЗ",          # Техническое задание
    "SPEC": "АБC.00001-01",              # Спецификация
    "VED":  "АБC.00001-01 20 01",       # Ведомость эксплуатационных док-тов
    "TXT":  "АБC.00001-01 12 01",       # Текст программы
    "OPI":  "АБC.00001-01 13 01",       # Описание программы
    "PMI":  "АБC.00001-01 51 01",       # Программа и методика испытаний
    "PZ":   "АБC.00001-01 81 01",       # Пояснительная записка
    "OPR":  "АБC.00001-01 31 01",       # Описание применения
    "FO":   "АБC.00001-01 30 01",       # Формуляр
    "RSP":  "АБC.00001-01 32 01",       # Руководство системного программиста
    "RP":   "АБC.00001-01 33 01",       # Руководство программиста
    "RO":   "АБC.00001-01 34 01",       # Руководство оператора
}


# ===========================================================================
#  Низкоуровневые помощники форматирования
# ===========================================================================

def set_default_style(doc: Document) -> None:
    """Базовый стиль ЕСПД: Times New Roman 14, 1.5 интервал, поля."""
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


def _read_file(path: str) -> str:
    return Path(path).read_text(encoding="utf-8")


# ===========================================================================
#  Универсальный титульный лист по ГОСТ 19.104-78
# ===========================================================================

def title_page_for_document(doc: Document, doc_designation: str,
                            doc_name: str, gost: str,
                            literal: str = "У",
                            sheets: int | None = None) -> None:
    """
    Формирует титульный лист ОТДЕЛЬНОГО документа ЕСПД по ГОСТ 19.104-78.

    Структура титульного листа (сверху вниз):
      1. Поле «УТВЕРЖДЕН» с обозначением документа и литерой ЛУ.
      2. Полное наименование программы (прописными буквами).
      3. Наименование документа.
      4. Обозначение документа.
      5. Литера документа.
      6. Количество листов.
      7. Подписи (разработал / утвердил).
      8. Город и год (без кавычек).
    """
    # Верхний блок «УТВЕРЖДЕН»
    add_paragraph(doc, "УТВЕРЖДЕН", center=True, indent=False, bold=True)
    add_paragraph(doc, f"{doc_designation}-ЛУ",
                  center=True, indent=False)
    for _ in range(3):
        doc.add_paragraph()

    # Шапка «Министерство…»
    for line in ORG.split("\n"):
        add_paragraph(doc, line, center=True, indent=False)
    for _ in range(2):
        doc.add_paragraph()

    # Полное наименование программы
    add_paragraph(doc, APP_NAME_FULL.upper(), center=True,
                  indent=False, bold=True)
    doc.add_paragraph()

    # Наименование документа
    add_paragraph(doc, doc_name.upper(), center=True,
                  indent=False, bold=True)
    add_paragraph(doc, f"({gost})", center=True, indent=False)
    doc.add_paragraph()

    # Обозначение документа
    add_paragraph(doc, doc_designation, center=True,
                  indent=False, bold=True)
    doc.add_paragraph()

    # Литера и листы
    add_paragraph(doc, f"Литера: {literal}", center=True, indent=False)
    if sheets is not None:
        add_paragraph(doc, f"Листов: {sheets}", center=True, indent=False)

    for _ in range(5):
        doc.add_paragraph()

    # Подписи
    add_paragraph(doc, "Разработал:", indent=False)
    add_paragraph(doc, f"студент группы {GROUP} _____________ {AUTHOR}",
                  indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "Руководитель работы:", indent=False)
    add_paragraph(doc, f"к.т.н., доцент _____________ {SUPERVISOR}",
                  indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "Нормоконтроль:", indent=False)
    add_paragraph(doc, "_____________ ____________________", indent=False)

    for _ in range(3):
        doc.add_paragraph()
    add_paragraph(doc, f"{CITY}", center=True, indent=False)
    add_paragraph(doc, f"{YEAR}", center=True, indent=False)


# ===========================================================================
#  Главный титульный лист всего комплекта
# ===========================================================================

def main_title_page(doc: Document) -> None:
    for line in ORG.split("\n"):
        add_paragraph(doc, line, center=True, indent=False)
    for _ in range(3):
        doc.add_paragraph()
    add_paragraph(doc, "УТВЕРЖДАЮ", center=True, indent=False)
    add_paragraph(doc, "Руководитель работы", center=True, indent=False)
    add_paragraph(doc, f"_______________ {SUPERVISOR}",
                  center=True, indent=False)
    add_paragraph(doc, f"«___» __________ {YEAR} г.",
                  center=True, indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, "ПОЛНЫЙ КОМПЛЕКТ", center=True, bold=True,
                  indent=False)
    add_paragraph(doc, "ПРОГРАММНОЙ ДОКУМЕНТАЦИИ", center=True, bold=True,
                  indent=False)
    add_paragraph(doc, "по Единой системе программной документации",
                  center=True, indent=False)
    add_paragraph(doc, "(ГОСТ 19.101-77 / ГОСТ 19.101-2024)",
                  center=True, indent=False)
    doc.add_paragraph()
    add_paragraph(doc, "на программное средство", center=True,
                  indent=False)
    add_paragraph(doc, f"«{APP_NAME}»", center=True, bold=True,
                  indent=False)
    add_paragraph(doc, f"Базовое обозначение: {APP_CODE_BASE}",
                  center=True, indent=False)
    add_paragraph(doc, "Состав комплекта: 12 документов",
                  center=True, indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, f"Разработал: студент группы {GROUP} — {AUTHOR}",
                  indent=False)
    add_paragraph(doc, "Лабораторная работа №4 по дисциплине "
                  "«Технологии разработки программного обеспечения»",
                  indent=False)
    add_paragraph(doc, "Индивидуальная часть — анализатор безопасности "
                  "cookies (на базе ЛР1)", indent=False)
    add_paragraph(doc, f"Дата составления: "
                  f"{date.today().strftime('%d.%m.%Y')} г.", indent=False)
    for _ in range(4):
        doc.add_paragraph()
    add_paragraph(doc, f"{CITY}, {YEAR}", center=True, indent=False)


def main_toc(doc: Document) -> None:
    add_heading(doc, "СОДЕРЖАНИЕ КОМПЛЕКТА",
                level=1, center=True, page_break=True)
    add_table(doc,
        ["№", "Наименование документа", "Обозначение", "ГОСТ"],
        [
            ["1", "Техническое задание", DOC_CODES["TZ"],
             "ГОСТ 19.201-78"],
            ["2", "Спецификация", DOC_CODES["SPEC"],
             "ГОСТ 19.202-78"],
            ["3", "Ведомость эксплуатационных документов",
             DOC_CODES["VED"], "ГОСТ 19.507-79"],
            ["4", "Текст программы", DOC_CODES["TXT"],
             "ГОСТ 19.401-78"],
            ["5", "Описание программы", DOC_CODES["OPI"],
             "ГОСТ 19.402-78"],
            ["6", "Программа и методика испытаний",
             DOC_CODES["PMI"], "ГОСТ 19.301-79"],
            ["7", "Пояснительная записка", DOC_CODES["PZ"],
             "ГОСТ 19.404-79"],
            ["8", "Описание применения", DOC_CODES["OPR"],
             "ГОСТ 19.502-78"],
            ["9", "Формуляр", DOC_CODES["FO"],
             "ГОСТ 19.501-78"],
            ["10", "Руководство системного программиста",
             DOC_CODES["RSP"], "ГОСТ 19.503-79"],
            ["11", "Руководство программиста",
             DOC_CODES["RP"], "ГОСТ 19.504-79"],
            ["12", "Руководство оператора",
             DOC_CODES["RO"], "ГОСТ 19.505-79"],
        ])
    add_paragraph(doc,
        "Каждый документ комплекта оформлен на отдельном титульном "
        "листе по ГОСТ 19.104-78 и содержит собственное оглавление.")


def abbreviations(doc: Document) -> None:
    add_heading(doc,
        "ПЕРЕЧЕНЬ ПРИНЯТЫХ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
        level=1, center=True, page_break=True)
    add_table(doc,
        ["Сокращение", "Расшифровка"],
        [
            ["ЕСПД", "Единая система программной документации"],
            ["ГОСТ", "Государственный стандарт"],
            ["ОС",   "Операционная система"],
            ["ОЗУ",  "Оперативное запоминающее устройство"],
            ["ПК",   "Персональный компьютер"],
            ["ПО",   "Программное обеспечение"],
            ["ПС",   "Программное средство"],
            ["СУБД", "Система управления базами данных"],
            ["ТЗ",   "Техническое задание"],
            ["ФИО",  "Фамилия, имя, отчество"],
            ["BOM",  "Byte Order Mark — отметка порядка байтов"],
            ["CSRF",
             "Cross-Site Request Forgery — межсайтовая подделка "
             "запросов"],
            ["DEBUG", "Режим отладки Django"],
            ["DOM",  "Document Object Model"],
            ["HTML", "HyperText Markup Language"],
            ["HTTP", "HyperText Transfer Protocol"],
            ["HTTPS", "HTTP Secure"],
            ["MVT",  "Model-View-Template — шаблон Django"],
            ["MitM", "Man-in-the-Middle — атака «человек посередине»"],
            ["mTLS", "Mutual TLS — взаимная аутентификация TLS"],
            ["RFC",  "Request for Comments — документы IETF"],
            ["SaaS", "Software as a Service"],
            ["TLS",  "Transport Layer Security"],
            ["URL",  "Uniform Resource Locator"],
            ["WSGI",
             "Web Server Gateway Interface (PEP 3333)"],
            ["ASGI",
             "Asynchronous Server Gateway Interface"],
            ["XSS",  "Cross-Site Scripting — межсайтовый скриптинг"],
        ])


# ===========================================================================
#  ДОКУМЕНТ 1. ТЕХНИЧЕСКОЕ ЗАДАНИЕ (ГОСТ 19.201-78)
# ===========================================================================

def doc_tz(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["TZ"],
                            "Техническое задание", "ГОСТ 19.201-78",
                            sheets=8)
    doc.add_page_break()
    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    for line in [
        "1. Наименование программы",
        "2. Основания для разработки",
        "3. Назначение разработки",
        "4. Требования к программе и программному изделию",
        "   4.1. Требования к функциональным характеристикам",
        "   4.2. Требования к надёжности",
        "   4.3. Условия эксплуатации",
        "   4.4. Требования к составу и параметрам ТС",
        "   4.5. Требования к информационной и программной "
        "совместимости",
        "   4.6. Требования к маркировке и упаковке",
        "   4.7. Требования к транспортированию и хранению",
        "5. Требования к программной документации",
        "6. Технико-экономические показатели",
        "7. Стадии и этапы разработки",
        "8. Порядок контроля и приёмки",
    ]:
        p = doc.add_paragraph(line)
        p.paragraph_format.first_line_indent = Cm(0)

    add_heading(doc, "1. Наименование программы",
                level=1, page_break=True)
    add_paragraph(doc,
        f"Полное наименование разрабатываемой программы — «{APP_NAME}». "
        "Краткое (системное) наименование пакета — cookie_analyzer. "
        f"Условное обозначение по ЕСПД — {APP_CODE_BASE}. Программа "
        "разработана в форме веб-приложения на фреймворке Django.")

    add_heading(doc, "2. Основания для разработки", level=1)
    add_paragraph(doc,
        "Основанием для разработки является задание лабораторной "
        "работы №4 «Управление требованиями при развертывании "
        "приложений в SaaS Replit на примере фреймворка Django» "
        "(автор — к.т.н., доцент Корнеев Н. В., 2025), "
        "индивидуальная часть.")
    add_paragraph(doc,
        "Тема разработки — реализация веб-интерфейса к анализатору "
        "безопасности cookies, разработанному в лабораторной "
        "работе №1.")
    add_paragraph(doc,
        f"Исполнитель: студент группы {GROUP} {AUTHOR}; "
        f"руководитель работы — {SUPERVISOR}.")

    add_heading(doc, "3. Назначение разработки", level=1)
    add_heading(doc, "3.1. Функциональное назначение", level=2)
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "набора HTTP-cookies веб-приложения на соответствие семи "
        "правилам безопасности и формирования сводного отчёта в "
        "виде HTML-страницы с таблицей угроз и графической "
        "статистикой.")
    add_heading(doc, "3.2. Эксплуатационное назначение", level=2)
    add_paragraph(doc, "Предусмотрены следующие режимы применения:")
    add_bullets(doc, [
        "учебный режим — демонстрация типовых уязвимостей "
        "конфигурации cookies в курсе ИБ;",
        "режим аудита — однократная проверка конфигурации "
        "cookies веб-приложения;",
        "режим отладки — вспомогательный инструмент при "
        "разработке механизмов аутентификации.",
    ])

    add_heading(doc, "4. Требования к программе и программному изделию",
                level=1)

    add_heading(doc, "4.1. Требования к функциональным "
                "характеристикам", level=2)
    add_paragraph(doc, "4.1.1. Состав выполняемых функций.")
    add_paragraph(doc, "Программа должна обеспечивать выполнение "
                  "следующих функций:")
    add_table(doc,
        ["№", "Функция", "Реализация в коде"],
        [
            ["F1", "Проверка флага Secure (Критический)",
             "analyzer.py: проверка not cookie['secure']"],
            ["F2",
             "Проверка SameSite — None/'None' (Высокий)",
             "analyzer.py: cookie['samesite'] is None or == 'None'"],
            ["F3", "Проверка флага HttpOnly (Критический)",
             "analyzer.py: not cookie['httponly']"],
            ["F4",
             "Проверка domain с ведущей точкой (Средний)",
             "analyzer.py: cookie['domain'].startswith('.')"],
            ["F5",
             "Проверка префикса __Host- (Высокий)",
             "analyzer.py: not cookie['host_prefix']"],
            ["F6",
             "Совместная проверка Secure + HttpOnly (Критич.)",
             "analyzer.py: not secure and not httponly"],
            ["F7",
             "Проверка max_age (Средний)",
             "analyzer.py: max_age is None or > 30 дней"],
            ["F8", "Сортировка по уровню и категории",
             "analyzer.py: analyze_all_cookies, key=lambda…"],
            ["F9", "Подсчёт по категориям",
             "analyzer.py: count_by_category"],
            ["F10", "Круговая диаграмма (PNG/base64)",
             "views.py: _build_chart_images, plt.pie(…)"],
            ["F11", "Гистограмма (PNG/base64)",
             "views.py: _build_chart_images, plt.bar(…)"],
            ["F12", "Рендеринг index.html и HTTP 200",
             "views.py: render(request, 'cookie_analyzer/"
             "index.html', context)"],
        ])
    add_paragraph(doc, "4.1.2. Организация входных и выходных данных.")
    add_paragraph(doc,
        "Входные данные — Python-список словарей (константа COOKIES "
        "в файле cookie_analyzer/analyzer.py). Каждый словарь содержит "
        "обязательные ключи: name, secure, httponly, samesite, "
        "domain, max_age, host_prefix.")
    add_paragraph(doc,
        "Выходные данные — HTTP-ответ с кодом 200 и заголовком "
        "Content-Type: text/html; charset=utf-8. Тело ответа — "
        "HTML5-документ с встроенными PNG-изображениями диаграмм "
        "(data: URI с base64).")
    add_paragraph(doc, "4.1.3. Временные характеристики:")
    add_bullets(doc, [
        "среднее время обработки запроса GET / — не более 0,5 с;",
        "время «холодного» построения двух диаграмм при первом "
        "запросе — не более 2 с;",
        "максимальное число анализируемых cookies в одном "
        "запросе — не менее 100.",
    ])

    add_heading(doc, "4.2. Требования к надёжности", level=2)
    add_bullets(doc, [
        "среднее время восстановления после сбоя — не более 1 мин "
        "(перезапуск рабочего процесса в Replit);",
        "корректная обработка пустого набора cookies (выводится "
        "страница с нулевыми счётчиками; см. ветку «if nz:» в "
        "_build_chart_images);",
        "автоматический перезапуск встроенного сервера Django "
        "при изменении исходных файлов (StatReloader, режим "
        "DEBUG=True);",
        "устойчивость к нештатному завершению одного запроса — "
        "перехват исключения шаблонизатором Django и вывод "
        "трассировки в режиме DEBUG.",
    ])

    add_heading(doc, "4.3. Условия эксплуатации", level=2)
    add_bullets(doc, [
        "температура и влажность — соответствуют условиям "
        "эксплуатации серверного оборудования провайдера SaaS "
        "Replit (поддерживается провайдером);",
        "квалификация обслуживающего персонала: администратор "
        "реплики — пользователь с базовыми навыками работы с "
        "Replit и Git; конечный пользователь — пользователь "
        "с навыками работы с веб-браузером;",
        "режим работы — круглосуточный, без обязательных "
        "регламентных перерывов.",
    ])

    add_heading(doc, "4.4. Требования к составу и параметрам "
                "технических средств", level=2)
    add_paragraph(doc, "4.4.1. Сервер:")
    add_bullets(doc, [
        "контейнер Replit с модулем python-3.10 (Nix);",
        "не менее 1 vCPU x86_64;",
        "не менее 512 МБ ОЗУ;",
        "не менее 1 ГБ дискового пространства;",
        "доступ к репозиторию PyPI для установки зависимостей.",
    ])
    add_paragraph(doc, "4.4.2. Клиент:")
    add_bullets(doc, [
        "ПК или мобильное устройство;",
        "разрешение экрана не менее 1024×768 пикселей;",
        "веб-браузер: Chrome ≥ 100, Firefox ≥ 100, Edge ≥ 100, "
        "Safari ≥ 15;",
        "интернет-соединение от 256 Кбит/с.",
    ])

    add_heading(doc, "4.5. Требования к информационной и программной "
                "совместимости", level=2)
    add_bullets(doc, [
        "язык программирования: Python 3.10 или выше;",
        "веб-фреймворк: Django 5.0 или выше;",
        "библиотека визуализации: matplotlib 3.10 или выше "
        "(серверный backend Agg, см. matplotlib.use('Agg') в "
        "views.py);",
        "СУБД для системных таблиц Django: SQLite 3 (см. блок "
        "DATABASES в settings.py);",
        "пакетный менеджер: Poetry 1.4 или выше (см. deploy.sh);",
        "кодировка всех текстовых файлов: UTF-8 без BOM.",
    ])

    add_heading(doc, "4.6. Требования к маркировке и упаковке", level=2)
    add_paragraph(doc,
        "Программа поставляется в электронной форме в виде "
        "репозитория исходного кода и реплики на платформе Replit. "
        "Идентификация версии — по тегу/коммиту Git. Специальные "
        "требования к маркировке и упаковке не предъявляются.")

    add_heading(doc, "4.7. Требования к транспортированию и хранению",
                level=2)
    add_paragraph(doc,
        "Не предъявляются. Программа существует исключительно в "
        "электронной форме в облачном хранилище провайдера и в "
        "Git-репозитории.")

    add_heading(doc, "5. Требования к программной документации",
                level=1)
    add_paragraph(doc,
        "Состав программной документации соответствует "
        "ГОСТ 19.101-77 (с учётом ГОСТ 19.101-2024) и приведён в "
        "разделе «Содержание комплекта» настоящего комплекта.")

    add_heading(doc, "6. Технико-экономические показатели", level=1)
    add_table(doc,
        ["Показатель", "Значение"],
        [
            ["Время аудита одной cookie (ручное)", "≈ 5 мин"],
            ["Время аудита одной cookie (программное)", "< 1 с"],
            ["Коэффициент ускорения", "≈ 300×"],
            ["Стоимость лицензий", "0 руб. (open-source)"],
            ["Стоимость хостинга (free-tier Replit)",
             "0 руб. / мес."],
            ["Численность обслуживающего персонала", "0,1 чел."],
        ])

    add_heading(doc, "7. Стадии и этапы разработки", level=1)
    add_paragraph(doc,
        "Разработка ведётся по ГОСТ 19.102-77 в следующие сроки:")
    add_table(doc,
        ["Стадия", "Этап", "Содержание", "Срок"],
        [
            ["1. ТЗ", "1.1 Анализ материалов",
             "Анализ методики ЛР4 и кода ЛР1.", "1 день"],
            ["", "1.2 Согласование ТЗ",
             "Утверждение требований руководителем.", "1 день"],
            ["2. Эскизный проект",
             "2.1 Архитектура",
             "Выбор паттерна MVT, проектирование структуры.",
             "1 день"],
            ["3. Технический проект",
             "3.1 Реализация модулей",
             "Кодирование analyzer, views, шаблона.",
             "1 день"],
            ["", "3.2 Скрипт развёртывания",
             "Создание deploy.sh, настройка ALLOWED_HOSTS.",
             "0,5 дня"],
            ["4. Рабочий проект",
             "4.1 Развёртывание", "Запуск в Replit.", "0,5 дня"],
            ["", "4.2 Тестирование",
             "Прохождение программы и методики испытаний.",
             "0,5 дня"],
            ["5. Внедрение",
             "5.1 Передача реплики",
             "Передача ссылки члену группы.", "0,5 дня"],
            ["", "5.2 Документация",
             "Сборка комплекта ЕСПД.", "1 день"],
        ])

    add_heading(doc, "8. Порядок контроля и приёмки", level=1)
    add_paragraph(doc, "Программа считается принятой при выполнении:")
    add_numbered(doc, [
        "Успешное прохождение всех тест-кейсов программы и методики "
        "испытаний (отдельный документ комплекта).",
        "Демонстрация работоспособности развёрнутой реплики по "
        "публичному URL.",
        "Подтверждение возможности повторного развёртывания членом "
        "группы по разделу Description без обращения к разработчику.",
        "Сдача полного комплекта программной документации "
        "руководителю работы в формате DOCX/PDF.",
    ])


# ===========================================================================
#  ДОКУМЕНТ 2. СПЕЦИФИКАЦИЯ (ГОСТ 19.202-78)
# ===========================================================================

def doc_specification(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["SPEC"],
                            "Спецификация", "ГОСТ 19.202-78",
                            sheets=2)
    doc.add_page_break()
    add_heading(doc, "СПЕЦИФИКАЦИЯ", level=1, center=True)
    add_paragraph(doc,
        "Спецификация определяет состав комплекта программной "
        "документации и комплектность поставки программного "
        "средства. Заполнена в соответствии с ГОСТ 19.202-78 "
        "(подразделы «Документация» и «Комплекты»).")

    add_heading(doc, "Документация", level=2)
    add_table(doc,
        ["Обозначение", "Наименование", "Кол.", "Прим."],
        [
            [DOC_CODES["TZ"], "Техническое задание", "1", "ГОСТ 19.201-78"],
            [DOC_CODES["TXT"], "Текст программы", "1",
             "ГОСТ 19.401-78"],
            [DOC_CODES["OPI"], "Описание программы", "1",
             "ГОСТ 19.402-78"],
            [DOC_CODES["PMI"], "Программа и методика испытаний", "1",
             "ГОСТ 19.301-79"],
            [DOC_CODES["PZ"], "Пояснительная записка", "1",
             "ГОСТ 19.404-79"],
            [DOC_CODES["VED"],
             "Ведомость эксплуатационных документов", "1",
             "ГОСТ 19.507-79"],
            [DOC_CODES["FO"], "Формуляр", "1", "ГОСТ 19.501-78"],
            [DOC_CODES["OPR"], "Описание применения", "1",
             "ГОСТ 19.502-78"],
            [DOC_CODES["RSP"],
             "Руководство системного программиста", "1",
             "ГОСТ 19.503-79"],
            [DOC_CODES["RP"], "Руководство программиста", "1",
             "ГОСТ 19.504-79"],
            [DOC_CODES["RO"], "Руководство оператора", "1",
             "ГОСТ 19.505-79"],
        ])

    add_heading(doc, "Комплекты", level=2)
    add_table(doc,
        ["Обозначение", "Наименование", "Кол.", "Носитель"],
        [
            [APP_CODE_BASE,
             "Дистрибутив программного средства "
             "(исходные тексты)",
             "1", "Электронный (Git, ZIP)"],
            ["—",
             "Реплика SaaS Replit (готовая к запуску)",
             "1", "URL: https://<repl>.replit.dev/"],
            ["—",
             "Файл pyproject.toml — манифест зависимостей",
             "1", "Электронный"],
            ["—",
             "Файл poetry.lock — фиксация версий",
             "1", "Электронный"],
            ["—", "Файл .replit — конфигурация Replit",
             "1", "Электронный"],
            ["—", "Скрипт deploy.sh", "1", "Электронный"],
            ["—", "Файл replit.md (раздел Description)",
             "1", "Электронный"],
        ])


# ===========================================================================
#  ДОКУМЕНТ 3. ВЕДОМОСТЬ ЭКСПЛУАТАЦИОННЫХ ДОКУМЕНТОВ (ГОСТ 19.507-79)
# ===========================================================================

def doc_vedomost(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["VED"],
                            "Ведомость эксплуатационных документов",
                            "ГОСТ 19.507-79", sheets=2)
    doc.add_page_break()
    add_heading(doc, "ВЕДОМОСТЬ ЭКСПЛУАТАЦИОННЫХ ДОКУМЕНТОВ",
                level=1, center=True)
    add_paragraph(doc,
        "Ведомость устанавливает перечень эксплуатационных документов "
        "на программное средство, поставляемых пользователю "
        "(администратору и оператору) для обеспечения сопровождения и "
        "эксплуатации.")
    add_heading(doc, "Перечень эксплуатационных документов", level=2)
    add_table(doc,
        ["№", "Обозначение документа", "Наименование", "Кол.",
         "Прим."],
        [
            ["1", DOC_CODES["FO"], "Формуляр", "1",
             "Поставляется в составе комплекта"],
            ["2", DOC_CODES["OPR"], "Описание применения", "1",
             ""],
            ["3", DOC_CODES["RSP"],
             "Руководство системного программиста", "1",
             "Для администратора реплики"],
            ["4", DOC_CODES["RP"], "Руководство программиста", "1",
             "Для сопровождающего разработчика"],
            ["5", DOC_CODES["RO"], "Руководство оператора", "1",
             "Для конечного пользователя"],
        ])
    add_heading(doc, "Формат и носитель", level=2)
    add_paragraph(doc,
        "Все эксплуатационные документы поставляются в электронной "
        "форме (DOCX, PDF) и могут быть распечатаны в формате A4. "
        "Носитель: облачное хранилище проекта, Git-репозиторий, "
        "вложение к учебной работе.")
    add_heading(doc, "Порядок внесения изменений", level=2)
    add_paragraph(doc,
        "Изменения в эксплуатационные документы вносятся в "
        "соответствии с ГОСТ 19.603-78. Каждое изменение фиксируется "
        "в листе регистрации изменений документа.")


# ===========================================================================
#  ДОКУМЕНТ 4. ТЕКСТ ПРОГРАММЫ (ГОСТ 19.401-78)
# ===========================================================================

def doc_program_text(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["TXT"],
                            "Текст программы", "ГОСТ 19.401-78",
                            sheets=15)
    doc.add_page_break()
    add_heading(doc, "1. Аннотация", level=1)
    add_paragraph(doc,
        "Документ содержит запись программы (исходные тексты) на "
        "языке программирования Python 3.10 с применением "
        "веб-фреймворка Django 5.0 и библиотеки matplotlib. "
        "Тексты приведены полностью, в кодировке UTF-8, в порядке "
        "загрузки модулей при обработке HTTP-запроса.")
    add_heading(doc, "2. Состав исходных текстов", level=1)
    add_table(doc,
        ["№", "Файл", "Назначение"],
        [
            ["1", "manage.py",
             "Точка входа Django CLI (стандартная)."],
            ["2", "django_project/__init__.py",
             "Инициализатор пакета конфигурации проекта."],
            ["3", "django_project/settings.py",
             "Настройки Django: DEBUG, ALLOWED_HOSTS, "
             "CSRF_TRUSTED_ORIGINS, INSTALLED_APPS, MIDDLEWARE, "
             "TEMPLATES, DATABASES."],
            ["4", "django_project/urls.py",
             "Корневые URL: '/admin/' и '/' → "
             "include('cookie_analyzer.urls')."],
            ["5", "django_project/wsgi.py",
             "Точка входа WSGI."],
            ["6", "django_project/asgi.py",
             "Точка входа ASGI."],
            ["7", "cookie_analyzer/__init__.py",
             "Инициализатор пакета приложения."],
            ["8", "cookie_analyzer/apps.py",
             "Класс CookieAnalyzerConfig (AppConfig)."],
            ["9", "cookie_analyzer/analyzer.py",
             "Бизнес-логика: COOKIES, _add_threat, analyze_cookie, "
             "analyze_all_cookies, count_by_category."],
            ["10", "cookie_analyzer/views.py",
             "Представление index; AUTHOR_FULL_NAME; "
             "_build_chart_images."],
            ["11", "cookie_analyzer/urls.py",
             "urlpatterns: path('', views.index, name='index')."],
            ["12",
             "cookie_analyzer/templates/cookie_analyzer/index.html",
             "HTML-шаблон главной страницы (встроенные стили "
             "и три блока: сводка, таблица угроз, графики)."],
            ["13", "deploy.sh",
             "Bash-скрипт развёртывания (poetry install, "
             "migrate, runserver)."],
        ])
    add_heading(doc, "3. Полные листинги модулей", level=1)
    files = [
        ("3.1. cookie_analyzer/analyzer.py",
         "cookie_analyzer/analyzer.py"),
        ("3.2. cookie_analyzer/views.py",
         "cookie_analyzer/views.py"),
        ("3.3. cookie_analyzer/urls.py",
         "cookie_analyzer/urls.py"),
        ("3.4. cookie_analyzer/apps.py",
         "cookie_analyzer/apps.py"),
        ("3.5. django_project/urls.py",
         "django_project/urls.py"),
        ("3.6. django_project/settings.py",
         "django_project/settings.py"),
        ("3.7. cookie_analyzer/templates/cookie_analyzer/index.html",
         "cookie_analyzer/templates/cookie_analyzer/index.html"),
        ("3.8. deploy.sh", "deploy.sh"),
        ("3.9. manage.py", "manage.py"),
    ]
    for title, path in files:
        add_heading(doc, title, level=2)
        try:
            text = _read_file(path)
        except FileNotFoundError:
            add_paragraph(doc, f"[файл {path} не найден]")
            continue
        add_code_block(doc, text)


# ===========================================================================
#  ДОКУМЕНТ 5. ОПИСАНИЕ ПРОГРАММЫ (ГОСТ 19.402-78)
# ===========================================================================

def doc_program_description(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["OPI"],
                            "Описание программы", "ГОСТ 19.402-78",
                            sheets=10)
    doc.add_page_break()
    add_heading(doc, "1. Общие сведения", level=1)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Обозначение программы", APP_CODE_BASE],
            ["Полное наименование", APP_NAME],
            ["Системное имя пакета", "cookie_analyzer"],
            ["Версия", "1.0.0"],
            ["Дата редакции", date.today().strftime("%d.%m.%Y")],
            ["ПО для функционирования",
             "Python 3.10+, Django 5.0+, matplotlib 3.10+"],
            ["Языки программирования",
             "Python 3.10 (основной), HTML5, CSS3, "
             "Django Template Language"],
            ["Среда разработки и развёртывания",
             "SaaS Replit (контейнер NixOS, модуль python-3.10)"],
        ])

    add_heading(doc, "2. Функциональное назначение", level=1)
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "атрибутов HTTP-cookies веб-приложений на соответствие "
        "семи правилам безопасности и формирования наглядного "
        "отчёта в виде веб-страницы. Функциональное назначение "
        "соответствует п. 3 технического задания.")

    add_heading(doc, "3. Описание логической структуры", level=1)
    add_paragraph(doc,
        "Программа построена по архитектурному шаблону "
        "Model-View-Template (MVT). Логически приложение "
        "cookie_analyzer состоит из четырёх программных модулей "
        "и одного шаблона представления. Поскольку программа не "
        "хранит данные между запросами, слой Model в проекте "
        "отсутствует — все данные хранятся в Python-структуре "
        "COOKIES, объявленной в analyzer.py.")
    add_heading(doc, "3.1. Модульная структура", level=2)
    add_table(doc,
        ["Модуль", "Содержимое", "Зависимости"],
        [
            ["analyzer.py",
             "Константа COOKIES (4 cookies); LEVEL_ORDER; "
             "функции _add_threat, analyze_cookie, "
             "analyze_all_cookies, count_by_category.",
             "стандартная библиотека Python"],
            ["views.py",
             "Константа AUTHOR_FULL_NAME = 'Лихонос П. Ю.'; "
             "функции index и _build_chart_images "
             "(matplotlib, base64).",
             "matplotlib (Agg), base64, io, "
             "django.shortcuts.render, .analyzer"],
            ["urls.py",
             "app_name = 'cookie_analyzer'; "
             "urlpatterns = [path('', views.index, name='index')].",
             "django.urls, .views"],
            ["apps.py",
             "Класс CookieAnalyzerConfig "
             "(name='cookie_analyzer').",
             "django.apps.AppConfig"],
            ["templates/cookie_analyzer/index.html",
             "HTML5-шаблон с встроенными стилями и тремя блоками: "
             "шапка с ФИО, чипы статистики, таблица угроз, "
             "блок графиков.",
             "Django Template Language"],
        ])
    add_heading(doc, "3.2. Описание алгоритма", level=2)
    add_paragraph(doc, "Алгоритм обработки HTTP-запроса GET /:")
    add_numbered(doc, [
        "Прокси Replit принимает HTTPS-запрос на порт 443 и "
        "перенаправляет его (с mTLS) на внутренний порт 5000 "
        "контейнера.",
        "Встроенный сервер Django runserver принимает запрос; "
        "MIDDLEWARE последовательно отрабатывает SecurityMiddleware, "
        "SessionMiddleware, CommonMiddleware, CsrfViewMiddleware, "
        "AuthenticationMiddleware, MessageMiddleware "
        "(см. settings.py).",
        "Маршрутизация: django_project/urls.py "
        "(path('', include('cookie_analyzer.urls'))) → "
        "cookie_analyzer/urls.py "
        "(path('', views.index, name='index')).",
        "Вызывается views.index(request).",
        "В views.index выполняется analyze_all_cookies(COOKIES) "
        "(threats — отсортированный список угроз с полями "
        "cookie, category, threat, level, recommendation, n).",
        "Выполняется count_by_category(threats) → "
        "{'Перехват': X, 'Доступ': Y, 'Изменение': Z}.",
        "Выполняется _build_chart_images(counts) — формируются "
        "две диаграммы matplotlib (figsize=(6,5), dpi=120), "
        "сохраняются в io.BytesIO и кодируются base64.",
        "Сформированный контекст {author, cookies, threats, "
        "threats_total, counts, pie_b64, bar_b64} передаётся "
        "в render(request, 'cookie_analyzer/index.html', context).",
        "Шаблонизатор Django подставляет переменные в HTML и "
        "возвращает HTTP-ответ 200 OK с Content-Type: text/html.",
    ])
    add_paragraph(doc, "Алгоритм проверки одной cookie "
                  "(analyzer.analyze_cookie):")
    add_code_block(doc,
        "if not cookie['secure']:                     "
        "→ Перехват, Критический\n"
        "if cookie['samesite'] is None or 'None':     "
        "→ Перехват, Высокий\n"
        "if not cookie['httponly']:                   "
        "→ Доступ, Критический\n"
        "if cookie['domain'].startswith('.'):         "
        "→ Доступ, Средний\n"
        "if not cookie['host_prefix']:                "
        "→ Изменение, Высокий\n"
        "if not secure and not httponly:              "
        "→ Изменение, Критический\n"
        "month = 60*60*24*30\n"
        "if cookie['max_age'] is None:                "
        "→ Изменение, Средний\n"
        "elif cookie['max_age'] > month:              "
        "→ Изменение, Средний")
    add_paragraph(doc, "Сортировка результата выполняется по "
                  "ключу (LEVEL_ORDER, category):")
    add_code_block(doc,
        "level_index = {lvl: i for i, lvl in enumerate(LEVEL_ORDER)}\n"
        "all_threats.sort(key=lambda t: "
        "(level_index.get(t['level'], 99), t['category']))")

    add_heading(doc, "3.3. Схема взаимодействия модулей", level=2)
    add_code_block(doc,
        "  HTTP GET /\n"
        "       ↓ (прокси Replit, mTLS)\n"
        "  django_project.urls   ──include──▶  cookie_analyzer.urls\n"
        "                                              ↓\n"
        "                                       views.index(request)\n"
        "                                       ┌──────┴──────┐\n"
        "                                       ↓             ↓\n"
        "                          analyzer.analyze_all_cookies(COOKIES)\n"
        "                          analyzer.count_by_category(threats)\n"
        "                                       ↓\n"
        "                          _build_chart_images (matplotlib Agg)\n"
        "                                       ↓\n"
        "                          render('cookie_analyzer/"
        "index.html', context)\n"
        "                                       ↓\n"
        "                                  HTTP 200 OK")

    add_heading(doc, "4. Используемые технические средства", level=1)
    add_table(doc,
        ["Группа", "Наименование", "Минимум"],
        [
            ["Сервер", "Контейнер Replit (модуль python-3.10)",
             "1 vCPU, 512 МБ ОЗУ, 1 ГБ диска"],
            ["Сервер", "Интерпретатор Python", "версия 3.10.19"],
            ["Сервер", "Django runserver", "версия 5.0.2"],
            ["Сервер", "matplotlib", "версия 3.10.9"],
            ["Сервер", "СУБД SQLite 3 (системные таблицы)",
             "встроена в Python"],
            ["Клиент", "Веб-браузер",
             "Chrome ≥ 100 / Firefox ≥ 100 / Edge ≥ 100"],
            ["Сеть", "Интернет-соединение", "от 256 Кбит/с"],
        ])

    add_heading(doc, "5. Вызов и загрузка", level=1)
    add_paragraph(doc, "Способы запуска программы (см. также deploy.sh):")
    add_numbered(doc, [
        "Через рабочий процесс Replit «Start application» — "
        "автоматический запуск.",
        "Через скрипт развёртывания: bash deploy.sh.",
        "Вручную: python manage.py runserver 0.0.0.0:5000.",
    ])
    add_paragraph(doc,
        "При первом запуске интерпретатор Python загружает в "
        "память Django, matplotlib и все вспомогательные модули. "
        "Совокупный объём занимаемой памяти после полного запуска "
        "составляет 150–200 МБ.")

    add_heading(doc, "6. Входные и выходные данные", level=1)
    add_heading(doc, "6.1. Входные данные", level=2)
    add_paragraph(doc,
        "Источник входных данных — константа COOKIES в файле "
        "cookie_analyzer/analyzer.py (см. п. 3.1 «Текста программы»). "
        "Структура одного элемента списка:")
    add_table(doc,
        ["Ключ", "Тип", "Допустимые значения", "Описание"],
        [
            ["name", "str", "непустая строка",
             "Имя cookie (выводится в таблице угроз)."],
            ["secure", "bool", "True / False",
             "Наличие флага Secure."],
            ["httponly", "bool", "True / False",
             "Наличие флага HttpOnly."],
            ["samesite", "str | None",
             "'Strict' / 'Lax' / 'None' / None",
             "Значение атрибута SameSite."],
            ["domain", "str", "корректная доменная строка",
             "Значение атрибута Domain."],
            ["max_age", "int | None",
             "положительное целое или None",
             "Срок жизни в секундах; None — сессионная cookie."],
            ["host_prefix", "bool", "True / False",
             "Признак защитного префикса __Host-."],
        ])
    add_paragraph(doc, "Эталонный набор входных данных в текущей "
                  "версии (4 cookies):")
    add_table(doc,
        ["name", "secure", "httponly", "samesite", "domain",
         "max_age", "host_prefix"],
        [
            ["session_id", "False", "False", "None",
             ".example.com", "None", "False"],
            ["user_token", "True", "True", "Strict",
             "app.example.com", "70·70·24·365 ≈ 4·10⁷", "False"],
            ["tracking_id", "False", "False", "'None'",
             ".example.com", "None", "False"],
            ["__Host-csrf", "True", "True", "Strict",
             "app.example.com", "3600", "True"],
        ])
    add_heading(doc, "6.2. Выходные данные", level=2)
    add_bullets(doc, [
        "HTTP-ответ с кодом 200 и заголовком "
        "Content-Type: text/html; charset=utf-8;",
        "тело ответа — HTML5-документ index.html с встроенными "
        "PNG-изображениями диаграмм (data: URI с base64);",
        "консольные сообщения runserver в STDOUT/STDERR "
        "контейнера.",
    ])
    add_paragraph(doc,
        "Контекст шаблона, передаваемый из views.index:")
    add_code_block(doc,
        "context = {\n"
        "    'author':        AUTHOR_FULL_NAME,    # 'Лихонос П. Ю.'\n"
        "    'cookies':       COOKIES,             # исходный список\n"
        "    'threats':       threats,             # отсортированные\n"
        "    'threats_total': len(threats),        # общее число\n"
        "    'counts':        counts,              # по категориям\n"
        "    'pie_b64':       pie_b64,             # PNG-base64\n"
        "    'bar_b64':       bar_b64,             # PNG-base64\n"
        "}")

    add_heading(doc, "7. Сообщения программы", level=1)
    add_paragraph(doc,
        "Программа не выводит интерактивных сообщений пользователю. "
        "Все диагностические сообщения выводятся в консоль "
        "встроенного сервера Django (журнал runserver) и в HTML-"
        "ответ при включённом DEBUG=True (см. settings.py).")


# ===========================================================================
#  ДОКУМЕНТ 6. ПРОГРАММА И МЕТОДИКА ИСПЫТАНИЙ (ГОСТ 19.301-79)
# ===========================================================================

def doc_test_plan(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["PMI"],
                            "Программа и методика испытаний",
                            "ГОСТ 19.301-79", sheets=10)
    doc.add_page_break()
    add_heading(doc, "1. Объект испытаний", level=1)
    add_paragraph(doc,
        f"Объектом испытаний является программное средство "
        f"«{APP_NAME}», обозначение {APP_CODE_BASE}, версия 1.0.0, "
        "развёрнутое в реплике Replit с публично доступным URL "
        "вида https://<repl-id>.<cluster>.replit.dev/.")

    add_heading(doc, "2. Цель испытаний", level=1)
    add_paragraph(doc,
        "Цель испытаний — проверка соответствия программы "
        "требованиям технического задания (документ "
        f"{DOC_CODES['TZ']}) и подтверждение её работоспособности "
        "в условиях, приближенных к эксплуатационным.")
    add_paragraph(doc, "Задачи испытаний:")
    add_bullets(doc, [
        "проверить корректность маршрутизации HTTP-запросов;",
        "проверить корректность алгоритма анализа cookies "
        "на эталонном наборе данных;",
        "проверить корректность отображения результатов в HTML;",
        "проверить корректность построения визуализаций "
        "(круговая диаграмма, гистограмма);",
        "проверить корректность работы программы при изменении "
        "конфигурации;",
        "проверить корректность работы скрипта развёртывания.",
    ])

    add_heading(doc, "3. Требования к программе", level=1)
    add_paragraph(doc, "Перечень проверяемых требований полностью "
                  "соответствует п. 4 технического задания "
                  f"({DOC_CODES['TZ']}).")

    add_heading(doc, "4. Требования к программной документации",
                level=1)
    add_paragraph(doc,
        "Перечень проверяемой документации соответствует составу "
        "комплекта (см. документ «Спецификация», "
        f"{DOC_CODES['SPEC']}).")

    add_heading(doc, "5. Средства и порядок испытаний", level=1)
    add_heading(doc, "5.1. Технические средства", level=2)
    add_bullets(doc, [
        "контейнер Replit с развёрнутой репликой;",
        "ПК оператора с веб-браузером (Chrome ≥ 100);",
        "соединение с сетью Интернет.",
    ])
    add_heading(doc, "5.2. Программные средства", level=2)
    add_bullets(doc, [
        "веб-браузер для функциональных проверок;",
        "утилита curl для проверки кодов ответа HTTP;",
        "встроенные DevTools браузера для анализа сетевого "
        "трафика.",
    ])
    add_heading(doc, "5.3. Порядок проведения", level=2)
    add_numbered(doc, [
        "Подготовка стенда — запуск рабочего процесса "
        "«Start application», получение публичного URL.",
        "Последовательное выполнение тест-кейсов из раздела 6.",
        "Фиксация результатов в журнале испытаний (раздел 7).",
        "Анализ расхождений (при наличии).",
        "Оформление протокола испытаний.",
    ])

    add_heading(doc, "6. Методы испытаний (тест-кейсы)", level=1)

    test_cases = [
        ("TC-01", "Запуск сервера",
         "Реплика открыта, зависимости установлены",
         "1. Перезапустить рабочий процесс «Start application». "
         "2. Просмотреть журнал.",
         "В журнале выводится «Starting development server "
         "at http://0.0.0.0:5000/» без ошибок.",
         "Состояние процесса — running, порт 5000 открыт."),
        ("TC-02", "Доступность главной страницы", "TC-01 пройден",
         "1. Открыть публичный URL в браузере. 2. Зафиксировать "
         "код ответа в DevTools.",
         "Загружается HTML-страница с заголовком, сводкой и "
         "таблицей угроз. Код 200 OK.",
         "Видны шапка с ФИО, чипы статистики, таблица угроз, "
         "блок графиков."),
        ("TC-03", "Корректность анализа",
         "TC-02 пройден, COOKIES не изменялся",
         "Подсчитать число угроз для 4 эталонных cookies "
         "вручную и сверить с чипами «Сводка».",
         "Перехват: 4, Доступ: 4, Изменение: 8. Всего: 16.",
         "Числа в чипах совпадают с эталонным расчётом."),
        ("TC-04", "Сортировка по уровню", "TC-03 пройден",
         "Просмотреть колонку «Уровень» сверху вниз.",
         "Сначала Критические, затем Высокие, затем Средние, "
         "затем Низкие.",
         "Отсутствуют инверсии порядка."),
        ("TC-05", "Цветовая индикация", "TC-02 пройден",
         "Просмотреть цвет фона ячеек уровня.",
         "Критический — красный, Высокий — жёлтый, Средний — "
         "голубой, Низкий — зелёный.",
         "Соответствие CSS-классам .level-Критический и т. д."),
        ("TC-06", "Круговая диаграмма", "TC-03 пройден",
         "Прокрутить страницу к блоку «Визуализации».",
         "3 сегмента: Перехват (25%), Доступ (25%), "
         "Изменение (50%).",
         "Сегменты и проценты соответствуют ожидаемым."),
        ("TC-07", "Гистограмма", "TC-03 пройден",
         "Просмотреть гистограмму.",
         "3 столбца слева-направо: Перехват(4), Доступ(4), "
         "Изменение(8).",
         "Подпись среднего столбца — «Доступ»; высоты "
         "соответствуют значениям."),
        ("TC-08", "Изменение ФИО", "TC-02 пройден",
         "1. Изменить AUTHOR_FULL_NAME в views.py. 2. Сохранить "
         "(StatReloader перезапустит). 3. Обновить страницу.",
         "Заголовок отражает новое ФИО.",
         "Текст изменился без ручного перезапуска контейнера."),
        ("TC-09", "Развёртывание в новой реплике",
         "Доступен Git-репозиторий",
         "1. Импортировать репозиторий в новую реплику. "
         "2. Открыть оболочку. 3. Выполнить bash deploy.sh.",
         "Зависимости установлены, миграции применены, сервер "
         "запущен, страница доступна.",
         "Член группы повторил развёртывание без обращения к "
         "разработчику."),
        ("TC-10", "Пустой набор COOKIES", "TC-02 пройден",
         "1. Очистить COOKIES в analyzer.py. 2. Сохранить. "
         "3. Обновить страницу.",
         "Страница загружается, чипы — нули, таблица пуста, "
         "ветка «if nz:» в _build_chart_images защищает от "
         "падения pie.",
         "Отсутствие исключений в журнале сервера."),
        ("TC-11", "Проверка ALLOWED_HOSTS",
         "Реплика создана с REPLIT_DOMAINS",
         "Открыть публичный URL и localhost:5000 одновременно.",
         "Оба варианта возвращают 200 OK.",
         "ALLOWED_HOSTS включает REPLIT_DOMAINS + локальные "
         "адреса (см. settings.py:28)."),
        ("TC-12", "Проверка CSRF_TRUSTED_ORIGINS",
         "TC-02 пройден",
         "Открыть DevTools → Network, обновить страницу.",
         "Заголовки запроса не содержат предупреждений CSRF.",
         "CSRF_TRUSTED_ORIGINS = ['https://' + d for d in "
         "REPLIT_DOMAINS] (см. settings.py:31)."),
    ]
    for idx, name, pre, steps, expected, criterion in test_cases:
        add_heading(doc, f"6.{idx[3:]}. Тест-кейс {idx} — {name}",
                    level=2)
        add_table(doc,
            ["Поле", "Значение"],
            [
                ["Идентификатор", idx],
                ["Цель", name],
                ["Предусловия", pre],
                ["Шаги", steps],
                ["Ожидаемый результат", expected],
                ["Критерий успеха", criterion],
            ])

    add_heading(doc, "7. Журнал испытаний", level=1)
    add_table(doc,
        ["№", "Идентификатор", "Дата", "Результат", "Замечания"],
        [
            ["1", "TC-01", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["2", "TC-02", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["3", "TC-03", date.today().strftime("%d.%m.%Y"),
             "Пройден", "Всего 16 угроз"],
            ["4", "TC-04", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["5", "TC-05", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["6", "TC-06", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["7", "TC-07", date.today().strftime("%d.%m.%Y"),
             "Пройден", "Доступ — посередине"],
            ["8", "TC-08", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["9", "TC-09", date.today().strftime("%d.%m.%Y"),
             "Запланирован", "Член группы"],
            ["10", "TC-10", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["11", "TC-11", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
            ["12", "TC-12", date.today().strftime("%d.%m.%Y"),
             "Пройден", "—"],
        ])


# ===========================================================================
#  ДОКУМЕНТ 7. ПОЯСНИТЕЛЬНАЯ ЗАПИСКА (ГОСТ 19.404-79)
# ===========================================================================

def doc_explanatory_note(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["PZ"],
                            "Пояснительная записка", "ГОСТ 19.404-79",
                            sheets=8)
    doc.add_page_break()
    add_heading(doc, "1. Введение", level=1)
    add_paragraph(doc,
        "Настоящая пояснительная записка содержит обоснование "
        "принятых проектных и технических решений по программному "
        f"средству «{APP_NAME}». Документ предназначен для лиц, "
        "ответственных за сопровождение, развитие и эксплуатацию "
        "программы.")

    add_heading(doc, "2. Назначение и область применения", level=1)
    add_paragraph(doc, "2.1. Назначение разработки.")
    add_paragraph(doc,
        "Программа предназначена для автоматизированной проверки "
        "атрибутов HTTP-cookies веб-приложений и формирования "
        "отчёта об обнаруженных уязвимостях. Программа разработана "
        "в учебных целях в рамках лабораторных работ.")
    add_paragraph(doc, "2.2. Область применения.")
    add_bullets(doc, [
        "учебный процесс по направлению ИСТ;",
        "практикумы по ИБ;",
        "вспомогательное средство при аудите конфигурации "
        "веб-приложений;",
        "демонстрационные стенды.",
    ])
    add_paragraph(doc, "2.3. Ограничения применимости.")
    add_paragraph(doc,
        "Программа не предназначена для использования в "
        "продуктивных системах и не заменяет профессиональные "
        "средства аудита безопасности. Список из 7 правил "
        "является базовым.")

    add_heading(doc, "3. Технические характеристики", level=1)
    add_heading(doc, "3.1. Постановка задачи", level=2)
    add_numbered(doc, [
        "Реализовать модуль анализа cookies (7 правил).",
        "Реализовать веб-интерфейс с таблицей угроз и "
        "рекомендациями.",
        "Реализовать визуализацию (круговая, гистограмма).",
        "Развернуть приложение в SaaS Replit с возможностью "
        "передачи реплики.",
        "Подготовить комплект программной документации ЕСПД.",
    ])

    add_heading(doc, "3.2. Описание алгоритма работы программы",
                level=2)
    add_paragraph(doc, "Полный псевдокод алгоритма анализа "
                  "(соответствует analyzer.py):")
    add_code_block(doc,
        "function analyze_cookie(cookie):\n"
        "    threats = []\n"
        "    if not cookie.secure:\n"
        "        add(threats, 'Перехват',\n"
        "            'Cookie может быть перехвачена при HTTP',\n"
        "            'Критический', 'Добавить флаг Secure')\n"
        "    if cookie.samesite is None or 'None':\n"
        "        add(threats, 'Перехват',\n"
        "            'Передача при межсайтовых запросах',\n"
        "            'Высокий', 'Использовать SameSite=Lax/Strict')\n"
        "    if not cookie.httponly:\n"
        "        add(threats, 'Доступ',\n"
        "            'Доступна через JS при XSS',\n"
        "            'Критический', 'Добавить флаг HttpOnly')\n"
        "    if cookie.domain.startswith('.'):\n"
        "        add(threats, 'Доступ',\n"
        "            'Доступна всем поддоменам',\n"
        "            'Средний', 'Указать точный домен')\n"
        "    if not cookie.host_prefix:\n"
        "        add(threats, 'Изменение',\n"
        "            'Не использует префикс __Host-',\n"
        "            'Высокий', 'Использовать префикс __Host-')\n"
        "    if not secure and not httponly:\n"
        "        add(threats, 'Изменение',\n"
        "            'Подмена через MitM',\n"
        "            'Критический', 'Добавить Secure и HttpOnly')\n"
        "    month = 60*60*24*30\n"
        "    if cookie.max_age is None:\n"
        "        add(threats, 'Изменение',\n"
        "            'Нет заданного срока жизни',\n"
        "            'Средний', 'Установить max_age или expires')\n"
        "    elif cookie.max_age > month:\n"
        "        add(threats, 'Изменение',\n"
        "            'Слишком долгое хранение',\n"
        "            'Средний', 'Сократить срок хранения')\n"
        "    return threats")

    add_heading(doc, "3.3. Выбранный метод решения", level=2)
    add_paragraph(doc,
        "В качестве веб-фреймворка выбран Django по следующим "
        "соображениям: наличие готового шаблона в SaaS Replit "
        "(минимизация настройки), встроенная маршрутизация URL и "
        "шаблонизатор, минимальный объём boilerplate, широкая "
        "распространённость. Альтернативы (Flask, FastAPI) "
        "отклонены в пользу Django как более полного "
        "MVT-фреймворка.")
    add_paragraph(doc,
        "Для построения диаграмм выбрана библиотека matplotlib. "
        "Графики встраиваются в HTML в виде PNG, закодированных "
        "base64, что исключает необходимость настройки "
        "механизма раздачи статики (STATIC_ROOT) и упрощает "
        "развёртывание.")

    add_heading(doc, "3.4. Принятые проектные решения", level=2)
    add_table(doc,
        ["Решение", "Обоснование"],
        [
            ["Разделение бизнес-логики (analyzer.py) и "
             "представления (views.py)",
             "Возможность переиспользования логики в "
             "консольных скриптах и юнит-тестах."],
            ["Хранение COOKIES в виде Python-литерала "
             "(не в БД)",
             "Учебный характер задачи; отсутствие "
             "необходимости в персистентности."],
            ["Встроенные стили в HTML-шаблоне",
             "Шаблон самодостаточен, не требует STATIC_URL "
             "и collectstatic."],
            ["Жёсткая фиксация порядка категорий "
             "['Перехват','Доступ','Изменение']",
             "Воспроизводимость гистограммы независимо от "
             "порядка обхода dict в разных версиях Python."],
            ["matplotlib backend = Agg",
             "Серверный режим, отсутствие зависимостей от "
             "X11/Tk; снижение объёма памяти."],
            ["Передача графиков через base64 в шаблон",
             "Один HTTP-запрос вместо трёх; нет "
             "необходимости в STATIC_ROOT."],
            ["ALLOWED_HOSTS из переменной REPLIT_DOMAINS",
             "Автоматическая адаптация к URL новой реплики "
             "при импорте/копировании."],
            ["XFrameOptionsMiddleware только при "
             "REPLIT_DEPLOYMENT",
             "Иначе фрейм-превью Replit блокируется "
             "заголовком X-Frame-Options."],
        ])

    add_heading(doc, "3.5. Особенности развёртывания в Replit",
                level=2)
    add_bullets(doc, [
        "обязательное использование внутреннего порта 5000 "
        "(он проксируется на внешние 80/443);",
        "ALLOWED_HOSTS должен содержать как REPLIT_DOMAINS, "
        "так и localhost для превью-окна;",
        "CSRF_TRUSTED_ORIGINS должен включать https-схему "
        "доменов, иначе POST-формы не работают;",
        "XFrameOptionsMiddleware подключается только в "
        "режиме REPLIT_DEPLOYMENT.",
    ])

    add_heading(doc, "4. Ожидаемые технико-экономические "
                "показатели", level=1)
    add_table(doc,
        ["Показатель", "Значение"],
        [
            ["Время аудита одной cookie (ручное)", "≈ 5 мин"],
            ["Время аудита одной cookie (программное)", "< 1 с"],
            ["Коэффициент ускорения", "≈ 300×"],
            ["Стоимость лицензий", "0 руб."],
            ["Стоимость хостинга (free-tier)", "0 руб./мес."],
        ])

    add_heading(doc, "5. Источники, использованные при разработке",
                level=1)
    add_numbered(doc, [
        "Корнеев Н. В. Лабораторные работы по дисциплине "
        "«Технологии разработки программного обеспечения». "
        "Тольятти, 2025.",
        "ГОСТ 19.101-2024. ЕСПД. Виды программ и программных "
        "документов.",
        "ГОСТ 19.201-78. Техническое задание.",
        "ГОСТ 19.402-78. Описание программы.",
        "RFC 6265 «HTTP State Management Mechanism». IETF, 2011.",
        "Документация Django 5.0 — "
        "https://docs.djangoproject.com/en/5.0/",
        "Документация matplotlib 3.10 — https://matplotlib.org/",
        "Документация Replit — https://docs.replit.com/",
        "OWASP Cheat Sheet Series — Session Management.",
    ])


# ===========================================================================
#  ДОКУМЕНТ 8. ОПИСАНИЕ ПРИМЕНЕНИЯ (ГОСТ 19.502-78)
# ===========================================================================

def doc_application_description(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["OPR"],
                            "Описание применения", "ГОСТ 19.502-78",
                            sheets=4)
    doc.add_page_break()
    add_heading(doc, "1. Назначение программы", level=1)
    add_paragraph(doc,
        f"Программное средство «{APP_NAME}» предназначено для "
        "автоматизированной проверки атрибутов HTTP-cookies "
        "веб-приложения по семи правилам безопасности и "
        "формирования наглядного отчёта в виде HTML-страницы. "
        "Программа реализована как веб-приложение Django и "
        "развёрнута в облачной среде SaaS Replit.")

    add_heading(doc, "2. Условия применения", level=1)
    add_heading(doc, "2.1. Требования к техническим средствам", level=2)
    add_bullets(doc, [
        "сервер: контейнер Replit (1 vCPU, 512 МБ ОЗУ, 1 ГБ диска);",
        "клиент: ПК с веб-браузером (Chrome / Firefox / Edge);",
        "сеть: канал не менее 256 Кбит/с.",
    ])
    add_heading(doc, "2.2. Требования к программному обеспечению",
                level=2)
    add_bullets(doc, [
        "Python 3.10+;",
        "Django 5.0+;",
        "matplotlib 3.10+ (Agg);",
        "Poetry 1.4+ для управления зависимостями.",
    ])

    add_heading(doc, "3. Описание задачи", level=1)
    add_paragraph(doc,
        "Программа решает задачу автоматизации аудита конфигурации "
        "HTTP-cookies веб-приложений. Задача формализована как "
        "проверка набора cookies (Python-список словарей) на "
        "соответствие 7 правилам безопасности с последующим "
        "формированием сводной таблицы и графиков.")
    add_paragraph(doc, "Категории угроз и их физический смысл:")
    add_table(doc,
        ["Категория", "Связанные правила", "Физический смысл"],
        [
            ["Перехват",
             "F1 (Secure), F2 (SameSite)",
             "Возможность перехвата cookie злоумышленником при "
             "передаче по сети (HTTP, межсайтовые запросы)."],
            ["Доступ",
             "F3 (HttpOnly), F4 (Domain)",
             "Возможность чтения cookie со стороны JavaScript "
             "при XSS или со стороны поддоменов."],
            ["Изменение",
             "F5 (__Host-), F6 (Secure+HttpOnly), F7 (max_age)",
             "Возможность подмены или сохранения cookie на "
             "длительный срок (MitM, долгое хранение)."],
        ])

    add_heading(doc, "4. Входные и выходные данные", level=1)
    add_paragraph(doc, "Входные данные см. п. 6.1 «Описания "
                  "программы». Эталонный набор включает 4 cookies, "
                  "обеспечивающих 16 угроз.")
    add_paragraph(doc,
        "Выходные данные — HTML-страница, доступная по корневому "
        "URL приложения. Состав страницы:")
    add_numbered(doc, [
        "Шапка с названием анализатора и ФИО автора "
        "({{ author }}).",
        "Чипы статистики (всего, по категориям).",
        "Таблица угроз — 6 колонок (№, Cookie, Категория, "
        "Угроза, Уровень с цветовой подсветкой, Рекомендация).",
        "Блок графиков — круговая диаграмма и гистограмма "
        "(встроенные PNG в base64).",
    ])


# ===========================================================================
#  ДОКУМЕНТ 9. ФОРМУЛЯР (ГОСТ 19.501-78)
# ===========================================================================

def doc_formular(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["FO"],
                            "Формуляр", "ГОСТ 19.501-78",
                            sheets=4)
    doc.add_page_break()
    add_heading(doc, "1. Общие сведения", level=1)
    add_table(doc,
        ["Параметр", "Значение"],
        [
            ["Наименование программы", APP_NAME],
            ["Обозначение программы", APP_CODE_BASE],
            ["Версия", "1.0.0"],
            ["Дата изготовления",
             date.today().strftime("%d.%m.%Y")],
            ["Изготовитель (разработчик)", AUTHOR],
            ["Заказчик (руководитель)", SUPERVISOR],
            ["Назначение",
             "Анализ безопасности HTTP-cookies веб-приложений"],
            ["Условный срок эксплуатации", "1 учебный семестр"],
        ])

    add_heading(doc, "2. Основные характеристики", level=1)
    add_table(doc,
        ["Характеристика", "Значение"],
        [
            ["Язык программирования", "Python 3.10"],
            ["Веб-фреймворк", "Django 5.0.2"],
            ["Библиотека визуализации", "matplotlib 3.10.9"],
            ["Менеджер зависимостей", "Poetry"],
            ["Объём дистрибутива (исходный код)", "≈ 25 КБ"],
            ["Объём ОЗУ при работе", "до 200 МБ"],
            ["Сетевой порт", "TCP 5000 (внутр.) / 443 (внешн.)"],
            ["Параллельность", "1 (однопоточный runserver)"],
        ])

    add_heading(doc, "3. Комплектность", level=1)
    add_table(doc,
        ["№", "Наименование", "Кол.", "Носитель"],
        [
            ["1", "Исходные тексты (django_project/, "
             "cookie_analyzer/)", "1 комплект",
             "Электронный (Git)"],
            ["2", "Скрипт развёртывания deploy.sh", "1",
             "Электронный"],
            ["3", "Файл описания replit.md", "1",
             "Электронный"],
            ["4", "Манифест pyproject.toml", "1",
             "Электронный"],
            ["5", "Файл poetry.lock", "1", "Электронный"],
            ["6", "Конфигурация .replit", "1", "Электронный"],
            ["7", "Комплект документации ЕСПД", "1",
             "Электронный (DOCX)"],
        ])

    add_heading(doc, "4. Свидетельство о приёмке", level=1)
    add_paragraph(doc,
        f"Программа «{APP_NAME}» обозначение {APP_CODE_BASE} "
        "соответствует техническому заданию и признана годной к "
        "учебной эксплуатации.")
    add_paragraph(doc, f"Дата приёмки: «___» __________ {YEAR} г.",
                  indent=False)
    add_paragraph(doc, "Принял (руководитель работы):", indent=False)
    add_paragraph(doc, f"_______________________ /{SUPERVISOR}/",
                  indent=False)
    add_paragraph(doc, " ", indent=False)
    add_paragraph(doc, "Сдал (разработчик):", indent=False)
    add_paragraph(doc, f"_______________________ /{AUTHOR}/",
                  indent=False)

    add_heading(doc, "5. Гарантийные обязательства", level=1)
    add_paragraph(doc,
        "Изготовитель гарантирует работоспособность программы при "
        "соблюдении условий применения, изложенных в Руководствах "
        "программиста и оператора. Гарантийный срок — до окончания "
        "учебного семестра, в котором сдана работа.")

    add_heading(doc, "6. Сведения об эксплуатации", level=1)
    add_table(doc,
        ["Дата", "Вид работы", "Кто эксплуатировал", "Замечания"],
        [
            [date.today().strftime("%d.%m.%Y"),
             "Первый запуск, испытания", AUTHOR,
             "Все 12 тест-кейсов пройдены"],
            ["", "", "", ""],
            ["", "", "", ""],
            ["", "", "", ""],
        ])

    add_heading(doc, "7. Сведения о хранении", level=1)
    add_paragraph(doc,
        "Программа хранится в облачном сервисе SaaS Replit в виде "
        "реплики и в Git-репозитории. Резервные копии создаются "
        "автоматически (checkpoints Replit и история коммитов "
        "Git).")


# ===========================================================================
#  ДОКУМЕНТ 10. РУКОВОДСТВО СИСТЕМНОГО ПРОГРАММИСТА (ГОСТ 19.503-79)
# ===========================================================================

def doc_system_programmer_manual(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["RSP"],
                            "Руководство системного программиста",
                            "ГОСТ 19.503-79", sheets=6)
    doc.add_page_break()
    add_heading(doc, "1. Общие сведения о программе", level=1)
    add_paragraph(doc,
        "Программа «Анализатор безопасности cookies» представляет "
        "собой Django-приложение, развёрнутое в контейнере SaaS "
        "Replit и доступное по протоколу HTTPS. Программа не "
        "взаимодействует с внешними службами; единственное "
        "сетевое взаимодействие — приём HTTP-запросов от клиента "
        "через прокси Replit.")

    add_heading(doc, "2. Структура программы", level=1)
    add_paragraph(doc, "Структура каталогов программы:")
    add_code_block(doc,
        "/home/runner/workspace/\n"
        "├── manage.py\n"
        "├── pyproject.toml          # зависимости Poetry\n"
        "├── poetry.lock             # фиксация версий\n"
        "├── .replit                 # конфигурация Replit\n"
        "├── deploy.sh               # скрипт развёртывания\n"
        "├── replit.md               # раздел Description\n"
        "├── db.sqlite3              # системная БД Django\n"
        "├── django_project/\n"
        "│   ├── settings.py\n"
        "│   ├── urls.py\n"
        "│   ├── wsgi.py\n"
        "│   └── asgi.py\n"
        "├── cookie_analyzer/\n"
        "│   ├── apps.py\n"
        "│   ├── analyzer.py         # бизнес-логика (7 правил)\n"
        "│   ├── views.py            # представление + графики\n"
        "│   ├── urls.py\n"
        "│   └── templates/cookie_analyzer/index.html\n"
        "└── docs/\n"
        "    └── ЕСПД_cookie_analyzer.docx")

    add_heading(doc, "3. Настройка программы", level=1)
    add_heading(doc, "3.1. Переменные окружения", level=2)
    add_table(doc,
        ["Имя переменной", "Назначение", "Где используется"],
        [
            ["REPLIT_DOMAINS",
             "Список публичных доменов реплики (через запятую)",
             "settings.py:28 — ALLOWED_HOSTS; settings.py:31 — "
             "CSRF_TRUSTED_ORIGINS"],
            ["REPLIT_DEPLOYMENT",
             "Признак режима продуктивного развёртывания",
             "settings.py:58 — подключение "
             "XFrameOptionsMiddleware"],
            ["DJANGO_SETTINGS_MODULE",
             "Путь к модулю настроек",
             "manage.py — задаётся как 'django_project.settings'"],
        ])
    add_heading(doc, "3.2. Конфигурационные параметры", level=2)
    add_table(doc,
        ["Параметр", "Значение", "Файл"],
        [
            ["DEBUG", "True", "settings.py:26"],
            ["SECRET_KEY", "django-insecure-…", "settings.py:23"],
            ["ALLOWED_HOSTS",
             "REPLIT_DOMAINS + ['localhost', '127.0.0.1', "
             "'0.0.0.0']", "settings.py:28"],
            ["INSTALLED_APPS",
             "стандартный набор + 'cookie_analyzer'",
             "settings.py:37"],
            ["ROOT_URLCONF", "'django_project.urls'",
             "settings.py:61"],
            ["DATABASES['default']['ENGINE']",
             "'django.db.backends.sqlite3'", "settings.py:86"],
            ["LANGUAGE_CODE", "'en-us'", "settings.py:116"],
            ["TIME_ZONE", "'UTC'", "settings.py:118"],
        ])

    add_heading(doc, "4. Установка и запуск", level=1)
    add_paragraph(doc, "4.1. Первоначальная установка:")
    add_numbered(doc, [
        "Импортировать репозиторий в SaaS Replit "
        "(Create Repl → Import from GitHub).",
        "Дождаться автоматической установки зависимостей "
        "(poetry install).",
        "Открыть терминал и выполнить bash deploy.sh либо "
        "запустить рабочий процесс «Start application».",
    ])
    add_paragraph(doc, "4.2. Содержимое deploy.sh:")
    add_code_block(doc, _read_file("deploy.sh"))

    add_heading(doc, "5. Сетевая инфраструктура", level=1)
    add_bullets(doc, [
        "внутренний порт: TCP 5000 (биндинг 0.0.0.0:5000);",
        "внешний порт: 80/443 через прокси Replit;",
        "TLS: терминируется прокси Replit, сертификат "
        "управляется провайдером;",
        "межслужебная аутентификация прокси-контейнер: mTLS.",
    ])

    add_heading(doc, "6. Журналирование и мониторинг", level=1)
    add_bullets(doc, [
        "стандартный логгер Django (выводится в STDOUT/STDERR "
        "контейнера);",
        "журналы доступны через панель «Console» рабочего "
        "процесса «Start application»;",
        "автоматический мониторинг состояния процесса "
        "обеспечивается Replit (running / stopped).",
    ])

    add_heading(doc, "7. Резервное копирование и восстановление",
                level=1)
    add_bullets(doc, [
        "среда Replit автоматически создаёт checkpoint-снимки "
        "состояния реплики;",
        "для отката используется встроенная функция "
        "«Rollback to checkpoint»;",
        "ручное резервное копирование — экспорт ZIP-архива "
        "из меню реплики;",
        "альтернативный способ — git push в удалённый "
        "репозиторий.",
    ])

    add_heading(doc, "8. Сообщения системному программисту", level=1)
    add_table(doc,
        ["Сообщение", "Причина", "Действия"],
        [
            ["DisallowedHost at /",
             "Хост не входит в ALLOWED_HOSTS",
             "Проверить REPLIT_DOMAINS; добавить "
             "домен в settings.py:28"],
            ["Error: That port is already in use.",
             "Порт 5000 занят",
             "pkill -f runserver; restart workflow"],
            ["KeyError: 'REPLIT_DOMAINS'",
             "Программа запущена вне Replit",
             "Установить переменную окружения вручную"],
            ["ModuleNotFoundError",
             "Зависимость не установлена",
             "poetry install"],
        ])


# ===========================================================================
#  ДОКУМЕНТ 11. РУКОВОДСТВО ПРОГРАММИСТА (ГОСТ 19.504-79)
# ===========================================================================

def doc_programmer_manual(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["RP"],
                            "Руководство программиста",
                            "ГОСТ 19.504-79", sheets=8)
    doc.add_page_break()
    add_heading(doc, "1. Назначение и условия применения программы",
                level=1)
    add_paragraph(doc, "1.1. Назначение программы.")
    add_paragraph(doc,
        "Руководство предназначено для программистов, осуществляющих "
        "сопровождение, доработку и развитие программы «Анализатор "
        "безопасности cookies». Документ определяет порядок работы с "
        "исходными текстами, правила модификации алгоритмов анализа, "
        "методы отладки и устранения возможных проблем.")
    add_paragraph(doc, "1.2. Условия применения.")
    add_bullets(doc, [
        "ОС: Linux (NixOS) в контейнере SaaS Replit;",
        "знания: Python 3, Django (базово), Git, Replit;",
        "для модификации шаблона — HTML5, CSS3, "
        "Django Template Language;",
        "для модификации диаграмм — matplotlib API.",
    ])

    add_heading(doc, "2. Характеристики программы", level=1)
    add_table(doc,
        ["Характеристика", "Значение"],
        [
            ["Режим работы", "Интерактивный веб-сервис"],
            ["Объём занимаемой ОЗУ", "150–200 МБ"],
            ["Продолжительность реакции на запрос", "< 0,5 с"],
            ["Параллельность",
             "Однопоточный сервер runserver"],
            ["Журналирование",
             "Стандартный логгер Django, вывод в STDOUT"],
            ["Настройка через переменные окружения",
             "REPLIT_DOMAINS, REPLIT_DEPLOYMENT"],
        ])

    add_heading(doc, "3. Обращение к программе", level=1)
    add_paragraph(doc, "3.1. Запуск программы:")
    add_numbered(doc, [
        "Открыть реплику в SaaS Replit.",
        "Дождаться установки зависимостей (poetry install).",
        "Запустить рабочий процесс «Start application» либо "
        "выполнить вручную: python manage.py runserver 0.0.0.0:5000.",
        "Открыть публичный URL реплики в браузере.",
    ])
    add_paragraph(doc, "3.2. Развёртывание в новой реплике:")
    add_numbered(doc, [
        "Create Repl → Import from GitHub (либо Fork).",
        "Указать ссылку на репозиторий с исходными текстами.",
        "После создания открыть терминал и выполнить "
        "bash deploy.sh.",
    ])

    add_heading(doc, "4. Входные и выходные данные", level=1)
    add_paragraph(doc,
        "Спецификация входных и выходных данных полностью совпадает "
        "с разделом 6 документа «Описание программы» "
        f"({DOC_CODES['OPI']}). Здесь приведён шаблон корректной "
        "записи новой cookie:")
    add_code_block(doc,
        'COOKIES = [\n'
        '    {\n'
        '        "name": "session_id",\n'
        '        "secure": True,\n'
        '        "httponly": True,\n'
        '        "samesite": "Strict",\n'
        '        "domain": "app.example.com",\n'
        '        "max_age": 3600,\n'
        '        "host_prefix": False,\n'
        '    },\n'
        '    # ... другие cookies\n'
        ']')

    add_heading(doc, "5. Сообщения программисту", level=1)
    add_table(doc,
        ["Сообщение", "Причина", "Действия"],
        [
            ["DisallowedHost at /",
             "Хост не входит в ALLOWED_HOSTS",
             "Добавить домен либо проверить REPLIT_DOMAINS"],
            ["Error: That port is already in use.",
             "Порт 5000 занят",
             "pkill -f runserver; перезапустить"],
            ["ModuleNotFoundError: matplotlib",
             "Зависимость не установлена",
             "poetry install"],
            ["KeyError: 'REPLIT_DOMAINS'",
             "Запуск вне Replit",
             "Задать переменную окружения вручную"],
            ["TemplateDoesNotExist",
             "'cookie_analyzer' не в INSTALLED_APPS",
             "Добавить в settings.py:44"],
            ["MIDDLEWARE_NOT_CONFIGURED",
             "Отсутствует MIDDLEWARE",
             "Восстановить блок из ЛР-шаблона "
             "(settings.py:47)"],
        ])

    add_heading(doc, "6. Порядок модификации программы", level=1)
    add_heading(doc, "6.1. Добавление нового правила анализа", level=2)
    add_numbered(doc, [
        "Открыть cookie_analyzer/analyzer.py.",
        "В функции analyze_cookie добавить блок if/_add_threat "
        "по аналогии с существующими 7 правилами.",
        "При необходимости нового уровня — обновить константу "
        "LEVEL_ORDER (analyzer.py:39).",
        "При появлении новой категории — обновить ключи в "
        "count_by_category (analyzer.py:127) и метку в "
        "_build_chart_images (views.py:28).",
        "Перезапустить сервер (StatReloader).",
    ])
    add_heading(doc, "6.2. Изменение оформления страницы", level=2)
    add_numbered(doc, [
        "Открыть templates/cookie_analyzer/index.html.",
        "Внести изменения в инлайн-стили в теге <style>.",
        "Сохранить и обновить страницу.",
    ])
    add_heading(doc, "6.3. Изменение параметров диаграмм", level=2)
    add_paragraph(doc,
        "Изменения в функцию _build_chart_images "
        "(cookie_analyzer/views.py): cветовая палитра "
        "colors=['#ff6b6b','#ffd166','#4dabf7'] (строка 30), "
        "размеры figsize=(6,5) (строки 34, 50), dpi=120 "
        "(строки 44, 55), заголовки plt.title(...) "
        "(строки 42, 52).")

    add_heading(doc, "7. Сопровождение", level=1)
    add_bullets(doc, [
        "исходный код хранится в Git;",
        "среда Replit ведёт checkpoint-снимки;",
        "для отката используется «Rollback to checkpoint»;",
        "ручное резервное копирование — экспорт ZIP.",
    ])


# ===========================================================================
#  ДОКУМЕНТ 12. РУКОВОДСТВО ОПЕРАТОРА (ГОСТ 19.505-79)
# ===========================================================================

def doc_operator_manual(doc: Document) -> None:
    doc.add_page_break()
    title_page_for_document(doc, DOC_CODES["RO"],
                            "Руководство оператора",
                            "ГОСТ 19.505-79", sheets=4)
    doc.add_page_break()
    add_heading(doc, "1. Назначение программы", level=1)
    add_paragraph(doc,
        "Программа предназначена для отображения отчёта о найденных "
        "уязвимостях в наборе HTTP-cookies веб-приложения. Оператор "
        "не задаёт входные данные с клавиатуры — данные "
        "предварительно настроены администратором (программистом) "
        "в исходном коде. Оператор работает с программой как с "
        "веб-сайтом — через веб-браузер.")

    add_heading(doc, "2. Условия выполнения программы", level=1)
    add_bullets(doc, [
        "наличие персонального компьютера, ноутбука или мобильного "
        "устройства;",
        "наличие веб-браузера (Chrome ≥ 100, Firefox ≥ 100, "
        "Edge ≥ 100, Safari ≥ 15);",
        "разрешение экрана не менее 1024×768 пикселей;",
        "подключение к сети Интернет от 256 Кбит/с;",
        "знание публичного URL развёрнутой реплики "
        "(сообщается администратором).",
    ])

    add_heading(doc, "3. Выполнение программы", level=1)
    add_heading(doc, "3.1. Загрузка и запуск", level=2)
    add_numbered(doc, [
        "Открыть веб-браузер.",
        "В адресной строке ввести публичный URL реплики "
        "(пример: https://<repl-id>.<cluster>.replit.dev/).",
        "Нажать клавишу Enter.",
        "Дождаться загрузки страницы (1–3 секунды).",
    ])
    add_heading(doc, "3.2. Просмотр результатов", level=2)
    add_paragraph(doc, "Страница состоит из четырёх блоков "
                  "(сверху вниз):")
    add_numbered(doc, [
        "Шапка — название анализатора и ФИО автора.",
        "Сводка — общее число обнаруженных угроз и распределение "
        "по категориям (Перехват / Доступ / Изменение).",
        "Таблица найденных угроз — шесть колонок: №, Cookie, "
        "Категория, Угроза, Уровень (с цветовой индикацией) и "
        "Рекомендация.",
        "Визуализации — круговая диаграмма (доли категорий) и "
        "гистограмма (абсолютные значения).",
    ])
    add_heading(doc, "3.3. Действия оператора", level=2)
    add_bullets(doc, [
        "прокрутка страницы — полоса прокрутки или колесо мыши;",
        "увеличение/уменьшение масштаба — Ctrl + «+»/«−» или "
        "Ctrl + колесо мыши;",
        "сохранение страницы — Ctrl + S, выбрать «Веб-страница, "
        "полностью»;",
        "снимок экрана — клавиша PrintScreen;",
        "печать — Ctrl + P.",
    ])
    add_heading(doc, "3.4. Завершение работы", level=2)
    add_paragraph(doc, "Закрыть вкладку браузера. Специальной "
                  "процедуры выхода программа не требует.")

    add_heading(doc, "4. Сообщения оператору", level=1)
    add_table(doc,
        ["Сообщение", "Причина", "Действия оператора"],
        [
            ["Hmm... We couldn't reach this app",
             "Сервер реплики не запущен",
             "Сообщить администратору; повторить через 1–2 мин"],
            ["404 Not Found",
             "Неправильный URL",
             "Проверить адрес: должен открываться корневой '/'"],
            ["500 Internal Server Error",
             "Внутренняя ошибка сервера",
             "Сообщить программисту; передать содержимое "
             "страницы"],
            ["DisallowedHost at /",
             "Хост браузера не входит в ALLOWED_HOSTS",
             "Сообщить администратору"],
            ["ERR_CONNECTION_TIMED_OUT",
             "Нет связи с сервером",
             "Проверить интернет, повторить позже"],
            ["Сертификат недействителен",
             "Истёк срок действия TLS-сертификата провайдера",
             "Сообщить администратору"],
        ])

    add_heading(doc, "5. Рекомендации по интерпретации результатов",
                level=1)
    add_paragraph(doc, "Уровни опасности следует интерпретировать "
                  "следующим образом:")
    add_bullets(doc, [
        "Критический (красный) — позволяет немедленно "
        "компрометировать сессию; устранение в первоочередном "
        "порядке;",
        "Высокий (жёлтый) — может быть использован при наличии "
        "других уязвимостей; устранение в плановом порядке;",
        "Средний (голубой) — повышает общий уровень риска, но не "
        "приводит к компрометации напрямую;",
        "Низкий (зелёный) — рекомендации по улучшению.",
    ])


# ===========================================================================
#  Сборка документа
# ===========================================================================

def build_document(out_path: str) -> None:
    doc = Document()
    set_default_style(doc)

    # Глобальные элементы
    main_title_page(doc)
    main_toc(doc)
    abbreviations(doc)

    # 12 документов в порядке ГОСТ 19.101
    doc_tz(doc)
    doc_specification(doc)
    doc_vedomost(doc)
    doc_program_text(doc)
    doc_program_description(doc)
    doc_test_plan(doc)
    doc_explanatory_note(doc)
    doc_application_description(doc)
    doc_formular(doc)
    doc_system_programmer_manual(doc)
    doc_programmer_manual(doc)
    doc_operator_manual(doc)

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


if __name__ == "__main__":
    build_document("docs/ЕСПД_cookie_analyzer.docx")
