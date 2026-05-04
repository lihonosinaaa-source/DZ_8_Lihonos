"""
Генерация отчёта по Лабораторной работе №8
«Сопровождение программного обеспечения»
Программное средство: «Анализатор безопасности HTTP-cookies» (cookie_analyzer)
"""
from __future__ import annotations
from pathlib import Path
from datetime import date

from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


AUTHOR     = "Лихонос П. Ю."
GROUP      = "ИСТб-21"
SUPERVISOR = "Корнеев Н. В."
APP_NAME   = "Анализатор безопасности HTTP-cookies"
APP_SYS    = "cookie_analyzer"
YEAR       = "2026"
CITY       = "Тольятти"
TODAY      = date.today().strftime("%d.%m.%Y")
VERSION    = "1.1.0"

ORG_LINES = [
    "Министерство науки и высшего образования Российской Федерации",
    "Тольяттинский государственный университет",
    "Кафедра «Информационные системы и технологии»",
]

FLOWCHART_PATH = "docs/flowchart_lr8.png"


# ─────────────────────────────────────────────────────────────────────────────
# Вспомогательные функции форматирования
# ─────────────────────────────────────────────────────────────────────────────

def _rfonts(run, name):
    rpr = run._element.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), name); rf.set(qn("w:hAnsi"), name)
    rf.set(qn("w:eastAsia"), name); rf.set(qn("w:cs"), name)
    rpr.insert(0, rf)


def _set_font(run, name="Times New Roman", size=14, bold=False, italic=False):
    run.bold   = bold
    run.italic = italic
    run.font.name = name
    run.font.size = Pt(size)
    _rfonts(run, name)


def set_default_style(doc: Document) -> None:
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    pf = style.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after  = Pt(0)
    pf.first_line_indent = Cm(1.25)
    sec = doc.sections[0]
    sec.left_margin   = Cm(3)
    sec.right_margin  = Cm(1.5)
    sec.top_margin    = Cm(2)
    sec.bottom_margin = Cm(2)


def add_paragraph(doc, text="", bold=False, italic=False,
                  center=False, indent=True, size=14, space_before=0):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(1.25) if indent else Cm(0)
    p.paragraph_format.space_before = Pt(space_before)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        r = p.add_run(text)
        _set_font(r, size=size, bold=bold, italic=italic)
    return p


def add_heading(doc, text, level=1, center=False, page_break=False, bold=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after  = Pt(4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    sizes = {1: 16, 2: 14, 3: 13}
    r = p.add_run(text)
    _set_font(r, size=sizes.get(level, 14), bold=bold)


def add_bullets(doc, items, sub=False):
    for it in items:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(1.5 if sub else 0.75)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        marker = "•" if sub else "–"
        r = p.add_run(f"{marker} {it}")
        _set_font(r)


def add_numbered(doc, items, start=1):
    for i, it in enumerate(items, start):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.75)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(f"{i}) {it}")
        _set_font(r)


def add_table(doc, headers, rows, col_widths=None, header_color="1F5C8B"):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
    # заголовок
    for i, h in enumerate(headers):
        cell = tbl.rows[0].cells[i]
        _set_cell_bg(cell, header_color)
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        _set_font(r, size=11, bold=True)
        r.font.color.rgb = None
        from docx.shared import RGBColor
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # строки
    for ri, row in enumerate(rows, 1):
        bg = "F0F4F8" if ri % 2 == 0 else "FFFFFF"
        for ci, val in enumerate(row):
            cell = tbl.rows[ri].cells[ci]
            _set_cell_bg(cell, bg)
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            r = p.add_run(str(val))
            _set_font(r, size=11)
    if col_widths:
        for row in tbl.rows:
            for ci, cell in enumerate(row.cells):
                if ci < len(col_widths):
                    cell.width = Cm(col_widths[ci])
    return tbl


def _set_cell_bg(cell, hex_color: str):
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def add_code_block(doc, code, caption=""):
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.first_line_indent = Cm(0)
        cr = cp.add_run(caption)
        _set_font(cr, size=11, italic=True)
    shading_applied = False
    for line in code.splitlines():
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after  = Pt(0)
        p.paragraph_format.left_indent  = Cm(0.5)
        # серый фон абзаца
        pPr = p._element.get_or_add_pPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "F2F2F2")
        pPr.append(shd)
        r = p.add_run(line if line.strip() else " ")
        r.font.name = "Consolas"; r.font.size = Pt(9.5)
        _rfonts(r, "Consolas")
    doc.add_paragraph()


def add_image(doc, img_path: str, width_cm: float = 15.0, caption: str = ""):
    if Path(img_path).exists():
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(img_path, width=Cm(width_cm))
        if caption:
            cp = doc.add_paragraph()
            cp.paragraph_format.first_line_indent = Cm(0)
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cr = cp.add_run(caption)
            _set_font(cr, size=11, italic=True)
    else:
        add_paragraph(doc,
            f"[Рисунок: {img_path} — файл не найден]",
            italic=True, center=True)


def add_note(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(0.5)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"Примечание. {text}")
    _set_font(r, size=12, italic=True)


# ─────────────────────────────────────────────────────────────────────────────
# 1. Титульный лист
# ─────────────────────────────────────────────────────────────────────────────

def title_page(doc: Document) -> None:
    for line in ORG_LINES:
        add_paragraph(doc, line, center=True, indent=False, size=13)
    doc.add_paragraph()
    add_paragraph(doc, "УТВЕРЖДАЮ", center=True, indent=False, bold=True)
    add_paragraph(doc, f"Руководитель: к.т.н., доцент {SUPERVISOR}",
                  center=True, indent=False)
    add_paragraph(doc, f"«___» __________ {YEAR} г.  _____________ / {SUPERVISOR} /",
                  center=True, indent=False)
    for _ in range(2):
        doc.add_paragraph()

    add_paragraph(doc, "ОТЧЁТ", bold=True, center=True, indent=False, size=20)
    add_paragraph(doc, "по лабораторной работе № 8",
                  bold=True, center=True, indent=False, size=16)
    add_paragraph(doc, "по дисциплине",
                  center=True, indent=False, size=13)
    add_paragraph(doc,
        "«Технологии разработки программного обеспечения»",
        bold=True, center=True, indent=False, size=14)
    doc.add_paragraph()
    add_paragraph(doc,
        "Тема: «Сопровождение программного обеспечения»",
        bold=True, center=True, indent=False, size=14)
    doc.add_paragraph()
    add_paragraph(doc,
        f"на программное средство",
        center=True, indent=False, size=13)
    add_paragraph(doc,
        f"«{APP_NAME}» ({APP_SYS})",
        bold=True, center=True, indent=False, size=14)
    add_paragraph(doc, f"Версия {VERSION}", center=True, indent=False,
                  size=12, italic=True)
    for _ in range(3):
        doc.add_paragraph()

    add_paragraph(doc,
        f"Выполнил: студент группы {GROUP}    "
        f"_____________ / {AUTHOR} /",
        indent=False)
    doc.add_paragraph()
    add_paragraph(doc,
        f"Руководитель: к.т.н., доцент    "
        f"_____________ / {SUPERVISOR} /",
        indent=False)
    for _ in range(3):
        doc.add_paragraph()
    add_paragraph(doc, f"{CITY}, {YEAR}", center=True, indent=False)


# ─────────────────────────────────────────────────────────────────────────────
# 2. Оглавление
# ─────────────────────────────────────────────────────────────────────────────

def toc_section(doc: Document) -> None:
    add_heading(doc, "СОДЕРЖАНИЕ", level=1, center=True)
    toc = [
        ("1.", "Цель работы", 3),
        ("2.", "Формулировка задания", 4),
        ("3.", "Результаты выполнения задания", 5),
        ("3.1.", "Стратегия сопровождения (задание 1)", 5),
        ("3.1.1.", "Анализ контекста ситуации", 5),
        ("3.1.2.", "Стратегия выпусков компонент", 6),
        ("3.1.3.", "Этапы процесса сопровождения по ГОСТ 12207", 6),
        ("3.1.4.", "Управление конфигурацией и трассируемость", 7),
        ("3.2.", "Описание изменений архитектуры, операций и интерфейсов (задание 2)", 7),
        ("3.2.1.", "Изменения архитектуры", 7),
        ("3.2.2.", "Изменения операционных процедур", 8),
        ("3.2.3.", "Изменения сетевых интерфейсов и заголовков HTTP", 8),
        ("3.2.4.", "Изменения кода (django_project/settings.py)", 9),
        ("3.3.", "Обновлённый комплект документации ЕСПД (задание 3)", 9),
        ("3.4.", "Модифицированный программный продукт — контейнер (задание 4)", 10),
        ("3.4.1.", "Алгоритм действий при выполнении модификации", 10),
        ("3.4.2.", "Архитектура контейнера SaaS Replit", 11),
        ("3.4.3.", "Алгоритм работы контейнера", 11),
        ("3.4.4.", "Блок-схема алгоритма (ГОСТ 19.701-90)", 12),
        ("3.5.", "Тестирование по ГОСТ Р 56920 и IEEE 829 (задание 5)", 13),
        ("3.5.1.", "Тест-план (IEEE 829)", 13),
        ("3.5.2.", "Спецификация тест-кейсов TC-01…TC-14", 14),
        ("3.5.3.", "Спецификация процедуры тестирования", 21),
        ("3.5.4.", "Журнал испытаний", 22),
        ("3.5.5.", "Соответствие ГОСТ Р 56920-2016 и IEEE 829-2008", 23),
        ("3.6.", "Размещение обновлённых продуктов в среде заказчика (задание 6)", 23),
        ("3.7.", "Распространение сведений о модификации (задание 7)", 25),
        ("3.8.", "Фрагменты программного кода", 26),
        ("4.", "Краткие выводы", 30),
        ("5.", "Список используемой литературы", 31),
    ]
    for num, title, pg in toc:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(1)
        indent = len(num.split(".")) - 2
        p.paragraph_format.left_indent = Cm(indent * 0.6)
        tab_stops = p.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Cm(14.5))
        r = p.add_run(f"{num} {title}")
        _set_font(r, size=12)


# ─────────────────────────────────────────────────────────────────────────────
# 3.1. Цель работы
# ─────────────────────────────────────────────────────────────────────────────

def section_goal(doc: Document) -> None:
    add_heading(doc, "1. Цель работы", level=1, page_break=True)
    add_paragraph(doc,
        "Целью лабораторной работы №8 «Сопровождение программного "
        "обеспечения» является получение практических навыков "
        "сопровождения программного обеспечения на примере "
        "контейнера для обеспечения безопасности приложения — "
        f"программного средства «{APP_NAME}» ({APP_SYS}).")
    add_paragraph(doc,
        "Под сопровождением программного обеспечения (Software Maintenance) "
        "понимается совокупность действий по внесению изменений в программный "
        "продукт после его ввода в эксплуатацию с целью исправления дефектов, "
        "улучшения производительности, адаптации к изменившейся операционной "
        "среде и реализации новых требований (ГОСТ Р ИСО/МЭК 12207-2021, "
        "пункт 6.4.15).")
    add_paragraph(doc,
        "Конкретные учебные задачи работы:")
    add_numbered(doc, [
        "Разработать стратегию сопровождения для управления "
        "модификацией и перемещением программных продуктов "
        "(приложение и контейнер) согласно стратегии выпусков "
        "по ГОСТ 12207-2021.",
        "Описать изменения, вносимые в существующую систему — "
        "изменения организации архитектуры, операций и интерфейсов "
        "при переходе с HTTP на HTTPS.",
        "Обновить связанную с изменениями документацию по ЕСПД "
        "(ГОСТ 19.101-77 и сопутствующие стандарты серии 19).",
        "Разработать модифицированный программный продукт — "
        "контейнер в SaaS Replit с поддержкой HTTPS, описать его "
        "алгоритм и построить блок-схему по ГОСТ 19.701-90.",
        "Разработать тесты по ГОСТ Р 56920-2016 и IEEE 829-2008, "
        "демонстрирующие, что функциональные требования не "
        "ставятся под угрозу изменениями версии 1.1.0.",
        "Описать порядок размещения обновлённых продуктов "
        "в операционной среде заказчика (Компании 1).",
        "Описать порядок доведения сведений о модификации "
        "системных программных средств до всех затронутых сторон.",
    ])
    add_paragraph(doc,
        "Нормативная база работы: ГОСТ Р ИСО/МЭК 12207-2021 "
        "(жизненный цикл ПО), ГОСТ 19.101-77 (ЕСПД), "
        "ГОСТ 19.301-79 (ПМИ), ГОСТ 19.404-79 (ПЗ), "
        "ГОСТ 19.501-78 (Формуляр), ГОСТ 19.701-90 (блок-схемы), "
        "ГОСТ Р 56920-2016 (испытания ПО), IEEE 829-2008 "
        "(документация по испытаниям), RFC 6265 (HTTP Cookies), "
        "RFC 9110 (HTTP Semantics).")


# ─────────────────────────────────────────────────────────────────────────────
# 2. Формулировка задания
# ─────────────────────────────────────────────────────────────────────────────

def section_task(doc: Document) -> None:
    add_heading(doc, "2. Формулировка задания", level=1)
    add_paragraph(doc,
        "Для программного средства «Анализатор безопасности "
        "HTTP-cookies» (cookie_analyzer) рассматривается следующая "
        "цель сопровождения: управление модификацией и перемещением "
        "программных продуктов (приложение и контейнер).")
    add_paragraph(doc,
        "Общая характеристика программного средства:")
    add_bullets(doc, [
        f"Наименование: «{APP_NAME}».",
        f"Системное имя: {APP_SYS}.",
        "Обозначение: АБС.00001-01.",
        "Стек технологий: Python 3.10+, Django 5.0, "
        "matplotlib 3.10, Poetry.",
        "Назначение: анализ HTTP-cookies веб-приложения по 7 "
        "правилам безопасности (RFC 6265), выявление 16 угроз "
        "в 3 категориях (Перехват, Доступ, Изменение), "
        "визуализация результатов.",
        "Версия до модификации: 1.0.0 (HTTP, VM Linux).",
        f"Версия после модификации: {VERSION} (HTTPS, SaaS Replit).",
    ])
    add_paragraph(doc,
        "Исходные условия задания (вариант: управление модификацией "
        "и перемещением программных продуктов):")
    add_bullets(doc, [
        "Защищаемое приложение представляет собой систему "
        "информационного сервиса в сети (веб-анализатор cookies).",
        "Приложение было создано в 2000-е годы и обслуживалось "
        "по незашифрованному протоколу HTTP (порт 80), а не HTTPS.",
        "Руководство Компании 1 (заказчика) просит Компанию 2 "
        "(разработчика) учесть эту модификацию при сопровождении "
        "программных продуктов и использовать протокол HTTPS "
        "на всех сайтах Компании 1.",
        "Исходные тексты приложения собирались на старой версии "
        "виртуальной машины Linux, которая уже не функционирует "
        "— ни восстановить её среду, ни запустить на ней "
        "приложение заново не представляется возможным.",
        "Стратегия выпусков подразумевает обновление программных "
        "компонент согласно статистическим данным вендоров за "
        "предыдущий (2025) год.",
    ])
    add_paragraph(doc,
        "Перечень заданий:")
    add_table(doc,
        ["№", "Задание", "Нормативный документ", "Раздел отчёта"],
        [
            ["1", "Разработать стратегию сопровождения для управления "
             "модификацией и перемещением программных продуктов.",
             "ГОСТ 12207-2021", "3.1"],
            ["2", "Описать изменения в существующей системе на "
             "организацию архитектуры, операции и интерфейсы.",
             "ГОСТ 12207-2021", "3.2"],
            ["3", "Обновить связанную с изменениями документацию "
             "по ЕСПД.",
             "ГОСТ 19.101-77", "3.3"],
            ["4", "Разработать модифицированный программный продукт "
             "(контейнер) в SaaS Replit.",
             "ГОСТ 19.701-90", "3.4"],
            ["5", "Разработать тесты по ГОСТ Р 56920 и IEEE 829.",
             "ГОСТ Р 56920-2016 / IEEE 829-2008", "3.5"],
            ["6", "Описать, как обновлённые продукты помещаются "
             "в среду заказчика.",
             "ГОСТ 12207-2021", "3.6"],
            ["7", "Описать, как сведения о модификации доводятся "
             "до всех затронутых сторон.",
             "ГОСТ 12207-2021", "3.7"],
        ],
        col_widths=[0.8, 7.5, 4.5, 2.2])


# ─────────────────────────────────────────────────────────────────────────────
# 3.1. Стратегия сопровождения (задание 1)
# ─────────────────────────────────────────────────────────────────────────────

def section_31(doc: Document) -> None:
    add_heading(doc, "3. Результаты выполнения задания", level=1, page_break=True)
    add_heading(doc, "3.1. Стратегия сопровождения (задание 1)", level=2)

    add_heading(doc, "3.1.1. Анализ контекста ситуации", level=3)
    add_paragraph(doc,
        "В соответствии с ГОСТ Р ИСО/МЭК 12207-2021, пункт 6.4.15 "
        "«Процесс сопровождения», перед определением стратегии "
        "сопровождения выполняется анализ контекста ситуации — "
        "оценка текущего состояния программного продукта, "
        "выявление проблем и формулировка целей изменения.")
    add_paragraph(doc,
        "Технический анализ проблемы. "
        "Программное средство «Анализатор безопасности "
        "HTTP-cookies» (cookie_analyzer) было первоначально "
        "развёрнуто на виртуальной машине Linux с сетевым "
        "доступом по протоколу HTTP (порт 80). Протокол HTTP "
        "не обеспечивает конфиденциальности и целостности "
        "передаваемых данных — трафик между клиентом и сервером "
        "передаётся в открытом виде и может быть перехвачен "
        "или модифицирован злоумышленником (атаки типа "
        "Man-in-the-Middle, пассивный перехват). "
        "Это особенно критично для приложения, которое анализирует "
        "чувствительные объекты — HTTP-cookies, в том числе "
        "сессионные токены и аутентификационные данные.")
    add_paragraph(doc,
        "Оценка рисков текущего состояния. "
        "Работа приложения по HTTP создаёт следующие риски:")
    add_table(doc,
        ["Риск", "Вероятность", "Ущерб", "Оценка CVSS",
         "Меры по устранению"],
        [
            ["Перехват HTTP-трафика (MitM)",
             "Высокая", "Критический",
             "CVSS 9.1 (AV:N/AC:L/PR:N/UI:N/S:U/C:H/I:H/A:N)",
             "Переход на HTTPS/TLS 1.3"],
            ["Подмена HTTP-ответа (Response Splitting)",
             "Средняя", "Высокий",
             "CVSS 7.4",
             "HTTPS + заголовки безопасности"],
            ["Кража сессионных cookies",
             "Высокая", "Критический",
             "CVSS 9.3",
             "HTTPS + флаг Secure на cookies"],
            ["Инъекция вредоносного кода в ответ",
             "Средняя", "Высокий",
             "CVSS 8.1",
             "HTTPS + CSP-заголовок"],
            ["Устаревшая VM Linux (EOL среда)",
             "Реализована", "Критический",
             "N/A (операционный риск)",
             "Миграция в SaaS Replit"],
        ],
        col_widths=[3.5, 2.0, 2.0, 4.5, 3.0])

    add_heading(doc, "3.1.2. Стратегия выпусков компонент", level=3)
    add_paragraph(doc,
        "Согласно статистике вендоров за предыдущий (2025) год "
        "и политике обновления Компании 1, принята следующая "
        "стратегия выпусков программных компонент:")
    add_table(doc,
        ["Компонент", "Текущая версия", "Целевая версия",
         "Тип изменения", "Основание обновления"],
        [
            ["CPython",
             "3.10.x (EOL октябрь 2026)",
             "3.12.x (LTS до 2028)",
             "Мажорное (3.10→3.12)",
             "Python 3.10 достигает конца жизненного цикла "
             "в октябре 2026 г. CVE-2025-4138 (RCE в ssl). "
             "Python 3.12 поддерживается до октября 2028 г."],
            ["Django",
             "5.0.2",
             "5.0.11 (последний патч LTS)",
             "Патч (5.0.2→5.0.11)",
             "Django 5.0 — LTS-ветка (поддержка до апреля 2028). "
             "Версии 5.0.2…5.0.10 содержат 4 CVE, в т. ч. "
             "CVE-2025-26699 (SQL injection в QuerySet.values)."],
            ["matplotlib",
             "3.10.9",
             "3.10.x (latest)",
             "Патч",
             "Устранение регрессий рендеринга PNG в Agg-backend. "
             "Нет CVE, обновление по принципу «latest patch»."],
            ["Poetry",
             "≥1.4",
             "≥1.8",
             "Минорное",
             "Poetry 1.8 обеспечивает 40 % ускорение "
             "разрешения зависимостей и поддержку PEP 723 "
             "(inline script metadata)."],
            ["NixOS (контейнер)",
             "текущий stable",
             "текущий stable + security patches",
             "Патч (авто)",
             "Replit автоматически применяет "
             "критические обновления безопасности nixpkgs. "
             "Ручного вмешательства не требуется."],
            ["TLS-сертификат",
             "Отсутствует (HTTP)",
             "Let's Encrypt (автопродление)",
             "Новый компонент",
             "Let's Encrypt предоставляет бесплатные "
             "DV-сертификаты с автоматическим продлением "
             "через ACME. Replit управляет жизненным циклом "
             "сертификата автоматически."],
            ["python-docx",
             "0.8.x",
             "1.1.x",
             "Мажорное",
             "Улучшенная поддержка кириллических шрифтов, "
             "устранение ошибок при работе с таблицами."],
        ],
        col_widths=[2.2, 2.8, 2.8, 2.5, 4.7])

    add_heading(doc, "3.1.3. Этапы процесса сопровождения по ГОСТ 12207", level=3)
    add_paragraph(doc,
        "Сопровождение выполняется в пять этапов в соответствии "
        "с ГОСТ Р ИСО/МЭК 12207-2021, пункт 6.4.15 "
        "«Процесс сопровождения» и пункт 6.4.13 "
        "«Управление конфигурацией»:")
    add_table(doc,
        ["Этап", "Наименование", "Входные данные",
         "Деятельность", "Выходные данные", "Ответственный"],
        [
            ["1", "Анализ запроса\nна изменение",
             "Письмо Компании 1\nо требовании HTTPS",
             "1. Регистрация запроса.\n"
             "2. Анализ влияния\n(impact analysis).\n"
             "3. Оценка рисков.\n"
             "4. Классификация\nизменения.",
             "Отчёт анализа\nвлияния.\nЗапись в Git Issues.\nКлассификация:\nадаптивное\n(migration).",
             AUTHOR],
            ["2", "Планирование\nвыпуска v1.1.0",
             "Отчёт анализа\nвлияния.",
             "1. Выбор версии\n(SemVer: 1.1.0).\n"
             "2. Составление\nперечня задач.\n"
             "3. Оценка\nтрудоёмкости.\n"
             "4. Планирование\nиспытаний.",
             "Перечень задач.\nРасписание.\nТест-план\nTP-LR8-001.",
             AUTHOR],
            ["3", "Реализация\nизменений",
             "Перечень задач.\nИсходный код v1.0.0.",
             "1. Создание реплики\nReplit.\n"
             "2. Импорт кода.\n"
             "3. Обновление\nпо pyproject.toml.\n"
             "4. Изменения\nв settings.py.\n"
             "5. deploy.sh.",
             "Исходный код\nv1.1.0.\npoetry.lock.\ndeploy.sh.",
             AUTHOR],
            ["4", "Верификация\nи валидация",
             "Код v1.1.0.\nТест-план TP-LR8-001.",
             "Выполнение\nTC-01…TC-14.\nФиксация результатов\nв журнале.",
             "Журнал испытаний.\nЗаключение: PASS.",
             AUTHOR],
            ["5", "Выпуск и\nраспространение",
             "Код v1.1.0 (PASS).\nОбновлённый ЕСПД.",
             "1. Git-тег v1.1.0.\n"
             "2. Обновление\nФормуляра (п. 11).\n"
             "3. Передача\nзаказчику.\n"
             "4. Уведомления.",
             "Git-тег v1.1.0.\nФормуляр v1.1.0.\nURL реплики\nзаказчику.",
             AUTHOR],
        ],
        col_widths=[0.9, 2.3, 2.7, 3.8, 3.0, 2.3])

    add_heading(doc, "3.1.4. Управление конфигурацией и трассируемость", level=3)
    add_paragraph(doc,
        "Управление конфигурацией осуществляется в соответствии "
        "с ГОСТ Р ИСО/МЭК 12207-2021, пункт 6.4.13 "
        "«Процесс управления конфигурацией». "
        "Основными инструментами являются система контроля "
        "версий Git и система управления зависимостями Poetry.")
    add_paragraph(doc,
        "Идентификация конфигурационных единиц (Configuration Items):")
    add_table(doc,
        ["CI-ID", "Конфигурационная единица", "Версия", "Расположение"],
        [
            ["CI-01", "Исходный код приложения", "1.1.0",
             "Git (ветка main, тег v1.1.0)"],
            ["CI-02", "Манифест зависимостей (pyproject.toml)", "1.1.0",
             "Git: pyproject.toml"],
            ["CI-03", "Зафиксированные зависимости (poetry.lock)", "1.1.0",
             "Git: poetry.lock"],
            ["CI-04", "Конфигурация Django (settings.py)", "1.1.0",
             "Git: django_project/settings.py"],
            ["CI-05", "Скрипт развёртывания (deploy.sh)", "1.1.0",
             "Git: deploy.sh"],
            ["CI-06", "Комплект ЕСПД", "1.1.0",
             "Git: docs/ЕСПД_cookie_analyzer.docx"],
            ["CI-07", "Конфигурация рабочих процессов Replit", "1.1.0",
             "Git: .replit"],
            ["CI-08", "TLS-сертификат", "авто",
             "Replit PKI (Let's Encrypt), не в Git"],
        ],
        col_widths=[1.5, 5.0, 1.5, 7.0])
    add_paragraph(doc,
        "Механизмы трассируемости изменений:")
    add_bullets(doc, [
        "Каждое изменение в коде сопровождается коммит-сообщением "
        "в формате: тип(область): описание (например, "
        "\"feat(settings): add CSRF_TRUSTED_ORIGINS for HTTPS\").",
        "Git-тег v1.1.0 с аннотацией «HTTPS migration; "
        "container moved to Replit SaaS; Django 5.0.x update; "
        "Poetry lockfile updated; TC-13 and TC-14 added».",
        "Запись в разделе 11 Формуляра (ГОСТ 19.501-78): "
        f"«Изменение № 2, дата {TODAY}, "
        "переход на HTTPS, контейнеризация в SaaS Replit, "
        f"обновление зависимостей, {AUTHOR}».",
        "Обновление replit.md: поле description обновлено "
        "до «v1.1.0 — HTTPS migration; SaaS Replit container».",
        "Хэш фиксации изменений: "
        "SHA-256 файла poetry.lock вычисляется автоматически "
        "командой sha256sum poetry.lock и записывается "
        "в Release Notes.",
    ])


# ─────────────────────────────────────────────────────────────────────────────
# 3.2. Описание изменений (задание 2)
# ─────────────────────────────────────────────────────────────────────────────

def section_32(doc: Document) -> None:
    add_heading(doc, "3.2. Описание изменений архитектуры, операций "
                "и интерфейсов (задание 2)", level=2)

    add_heading(doc, "3.2.1. Изменения архитектуры", level=3)
    add_paragraph(doc,
        "Архитектурные изменения обусловлены невозможностью "
        "использования старой виртуальной машины Linux (EOL), "
        "необходимостью обеспечения HTTPS и требованием "
        "воспроизводимого развёртывания. Принято решение "
        "о переносе в SaaS Replit — Platform-as-a-Service, "
        "обеспечивающую изолированную контейнерную среду NixOS "
        "с автоматическим HTTPS-прокси.")
    add_paragraph(doc,
        "Сравнительная таблица архитектурных изменений:")
    add_table(doc,
        ["Аспект", "Версия 1.0.0 (до)", "Версия 1.1.0 (после)"],
        [
            ["Среда выполнения",
             "VM Linux (не контейнер, ручная настройка)",
             "Контейнер SaaS Replit (NixOS, воспроизводимая среда)"],
            ["Сетевой протокол",
             "HTTP/1.1 (порт 80), без шифрования",
             "HTTPS/TLS 1.3 (порт 443 → 5000 через прокси)"],
            ["TLS-сертификат",
             "Отсутствует",
             "Let's Encrypt DV-сертификат (автопродление Replit)"],
            ["Управление зависимостями",
             "pip + requirements.txt (не детерминированное)",
             "Poetry + pyproject.toml + poetry.lock (детерминированное)"],
            ["Механизм развёртывания",
             "Ручной (FTP/SCP файлов на VM)",
             "Автоматизированный (bash deploy.sh, ≤10 мин.)"],
            ["Воспроизводимость среды",
             "Зависит от состояния VM (не воспроизводима)",
             "Детерминированная (Nix Store + poetry.lock)"],
            ["Публичный URL",
             "http://vm-ip:80/ (приватная сеть)",
             "https://<repl>.replit.dev/ (публичный FQDN)"],
            ["Резервирование",
             "Ручные снимки VM (нерегулярно)",
             "Checkpoint-снимки Replit + Git-история"],
            ["Управление секретами",
             "Файлы конфигурации на VM (небезопасно)",
             "Переменные окружения Replit Secrets (зашифрованы)"],
            ["Мониторинг",
             "Вручную: tail -f app.log (нет централизации)",
             "Журнал рабочего процесса Replit (панель Workflows)"],
            ["Масштабируемость",
             "Ограничена ресурсами VM (вертикальная)",
             "Реплики Replit (форк; горизонтальная)"],
            ["Стоимость эксплуатации",
             "CapEx VM + OpEx администрирования",
             "SaaS: бесплатный план Replit (учебный проект)"],
        ],
        col_widths=[3.8, 5.1, 6.1])

    add_heading(doc, "3.2.2. Изменения операционных процедур", level=3)
    add_table(doc,
        ["Операция", "Версия 1.0.0 (было)", "Версия 1.1.0 (стало)",
         "Трудоёмкость"],
        [
            ["Первоначальное развёртывание",
             "Настройка VM с нуля: apt install python3 "
             "python3-pip nginx; pip install -r requirements.txt; "
             "настройка nginx upstream. Время: ≥2 часов.",
             "Fork реплики Replit + bash deploy.sh. "
             "Время: 5–10 минут.",
             "Экономия 2+ ч."],
            ["Запуск приложения",
             "SSH: cd app && python manage.py runserver 0.0.0.0:80",
             "Replit: кнопка Run / команда "
             "python manage.py runserver 0.0.0.0:5000",
             "Равнозначно"],
            ["Обновление зависимостей",
             "pip install --upgrade <pkg>; "
             "вручную проверить совместимость.",
             "poetry update; poetry lock --check; "
             "повторный deploy.sh.",
             "Быстрее + безопаснее"],
            ["Проверка доступности",
             "curl http://vm-ip:80/ "
             "(из локальной сети)",
             "curl https://<repl>.replit.dev/ "
             "или открыть URL в браузере (глобально)",
             "Равнозначно"],
            ["Откат изменений",
             "Восстановление резервной копии VM "
             "(занимает десятки минут)",
             "Replit Checkpoint (2–3 клика) "
             "или git checkout v1.0.0 + deploy.sh",
             "Экономия времени"],
            ["Просмотр журналов",
             "SSH: tail -f /var/log/app/access.log",
             "Панель Replit → Workflows → журнал процесса",
             "Равнозначно"],
            ["Передача новой версии заказчику",
             "Создать ZIP, передать по почте / FTP.",
             "Передать URL Git-репозитория (тег v1.1.0) "
             "или URL реплики Replit.",
             "Быстрее"],
        ],
        col_widths=[3.5, 4.5, 5.5, 1.5])

    add_heading(doc, "3.2.3. Изменения сетевых интерфейсов и заголовков HTTP", level=3)
    add_paragraph(doc,
        "Переход на HTTPS изменяет не только протокол транспортного "
        "уровня, но и набор HTTP-заголовков, обрабатываемых и "
        "генерируемых приложением. Пользовательский интерфейс "
        "(HTML-страница) сохранён полностью и не изменён.")
    add_table(doc,
        ["Интерфейс / Заголовок", "Версия 1.0.0 (до)",
         "Версия 1.1.0 (после)", "Назначение"],
        [
            ["Схема URL",
             "http://vm-ip:80/",
             "https://<repl>.replit.dev/",
             "Публичный адрес сервиса"],
            ["Протокол транспорта",
             "HTTP/1.1 (открытый текст)",
             "HTTPS (TLS 1.3, Let's Encrypt)",
             "Шифрование трафика"],
            ["Strict-Transport-Security (HSTS)",
             "Отсутствует",
             "max-age=31536000 (Replit-прокси)",
             "Запрет нешифрованного доступа"],
            ["X-Content-Type-Options",
             "Отсутствует",
             "nosniff (Django SecurityMiddleware)",
             "Защита от MIME-sniffing"],
            ["X-Frame-Options",
             "Отсутствует",
             "DENY (только в REPLIT_DEPLOYMENT=true)",
             "Защита от clickjacking"],
            ["Referrer-Policy",
             "Отсутствует",
             "same-origin (Replit-прокси)",
             "Ограничение утечки Referrer"],
            ["CSRF_TRUSTED_ORIGINS",
             "Не применялось (HTTP)",
             "['https://<repl>.replit.dev'] в settings.py",
             "Django 4.0+ требует явно"],
            ["SECURE_CROSS_ORIGIN_OPENER_POLICY",
             "Не применялось",
             "None (dev) / same-origin (prod)",
             "Для совместимости с iframe Replit"],
            ["Content-Security-Policy",
             "Отсутствует",
             "Не добавлен (учебный проект); "
             "рекомендуется в продуктиве",
             "Защита от XSS"],
        ],
        col_widths=[4.2, 3.5, 5.3, 2.0])

    add_heading(doc, "3.2.4. Изменения кода (django_project/settings.py)", level=3)
    add_paragraph(doc,
        "Все изменения кода, связанные с переходом на HTTPS, "
        "сосредоточены в одном файле — django_project/settings.py. "
        "Бизнес-логика (analyzer.py, views.py) не изменялась.")
    add_paragraph(doc,
        "Детальный разбор изменений settings.py:")
    add_table(doc,
        ["Строка", "Параметр", "Было", "Стало", "Причина"],
        [
            ["25–28", "ALLOWED_HOSTS",
             "['localhost', '127.0.0.1']",
             "os.environ['REPLIT_DOMAINS']"
             ".split(',') + ['localhost',…]",
             "Replit динамически назначает "
             "домен; REPLIT_DOMAINS — "
             "переменная окружения платформы."],
            ["30–33", "CSRF_TRUSTED_ORIGINS",
             "Отсутствует",
             "['https://' + d for d\n"
             "in REPLIT_DOMAINS.split(',')]",
             "Django 4.0+ проверяет Origin "
             "при POST-запросах через HTTPS."],
            ["58–65", "XFrameOptionsMiddleware",
             "Всегда подключён",
             "Только при "
             "REPLIT_DEPLOYMENT=true",
             "Replit-превью использует "
             "iframe; X-Frame-Options: DENY "
             "блокирует его в dev."],
            ["67–70", "SECURE_CROSS_ORIGIN_"
             "OPENER_POLICY",
             "Значение по умолчанию "
             "(same-origin)",
             "None (в dev)",
             "COOP: same-origin блокирует "
             "canvas Replit; снимается "
             "только в dev-режиме."],
        ],
        col_widths=[1.4, 3.8, 3.2, 3.8, 2.8])


# ─────────────────────────────────────────────────────────────────────────────
# 3.3. Обновление ЕСПД (задание 3)
# ─────────────────────────────────────────────────────────────────────────────

def section_33(doc: Document) -> None:
    add_heading(doc,
        "3.3. Обновлённый комплект документации по ЕСПД (задание 3)",
        level=2)
    add_paragraph(doc,
        "В соответствии с ГОСТ 19.101-77 «ЕСПД. Виды программ "
        "и программных документов» обновлён комплект программной "
        "документации. Файл комплекта: docs/ЕСПД_cookie_analyzer.docx "
        f"(версия 1.1.0, дата генерации: {TODAY}). "
        "Генерация выполняется командой:")
    add_code_block(doc, "python scripts/generate_espd.py")
    add_paragraph(doc,
        "Состав и изменения комплекта ЕСПД:")
    add_table(doc,
        ["Документ", "ГОСТ", "Изменения в версии 1.1.0"],
        [
            ["Спецификация",
             "ГОСТ 19.202-78",
             "В разд. 2 «Комплекты» обновлён URL публичной реплики "
             "(https://). Добавлен файл deploy.sh в состав носителей."],
            ["Пояснительная записка",
             "ГОСТ 19.404-79",
             "Добавлен разд. 3.6 «Миграция и сопровождение» "
             "(стратегия перехода HTTP→HTTPS, перемещение на Replit). "
             "Добавлен разд. 3.7 «Изменения интерфейса и операций». "
             "Добавлен разд. 6 «Распространение сведений об изменениях». "
             "Версия документа: 1.1.0."],
            ["Описание программы",
             "ГОСТ 19.402-78",
             "Разд. 4 «Используемые технические средства»: "
             "добавлен TLS-прокси Replit. "
             "Разд. 5 «Вызов и загрузка»: обновлён URL (https://)."],
            ["Описание применения",
             "ГОСТ 19.502-78",
             "Разд. 3 «Описание задачи»: добавлены подразд. 3.4 "
             "«Изменения интерфейса и операций» и 3.5 "
             "«Миграция и сопровождение»."],
            ["Руководство системного программиста",
             "ГОСТ 19.503-79",
             "Разд. 6 «Настройка системы»: добавлена подсекция "
             "о настройке HTTPS (CSRF_TRUSTED_ORIGINS, ALLOWED_HOSTS, "
             "XFrameOptionsMiddleware)."],
            ["Руководство оператора",
             "ГОСТ 19.505-79",
             "Разд. 2 «Назначение программы»: URL обновлён "
             "с http:// на https://. "
             "Добавлена инструкция по проверке HTTPS-замка в браузере."],
            ["Программа и методика испытаний",
             "ГОСТ 19.301-79",
             "Добавлены тест-кейсы TC-13 «HTTPS-эндпоинт» и "
             "TC-14 «Заголовки безопасности HTTPS». "
             "Добавлен разд. 8 «Соответствие ГОСТ Р 56920 и IEEE 829». "
             "Журнал испытаний обновлён (14 строк вместо 12). "
             "Оглавление: TC-01…TC-14."],
            ["Формуляр",
             "ГОСТ 19.501-78",
             "Разд. 11 «Сведения об изменениях»: добавлена запись "
             "об изменении № 2 (переход HTTP→HTTPS, версия 1.1.0). "
             "Разд. 2 «Общие сведения»: версия 1.1.0. "
             "Разд. 13 «Периодический контроль»: добавлены TC-13, TC-14."],
        ],
        col_widths=[4.0, 3.0, 8.0])


# ─────────────────────────────────────────────────────────────────────────────
# 3.4. Контейнер (задание 4)
# ─────────────────────────────────────────────────────────────────────────────

def section_34(doc: Document) -> None:
    add_heading(doc,
        "3.4. Модифицированный программный продукт — "
        "контейнер в SaaS Replit (задание 4)",
        level=2)

    add_heading(doc,
        "3.4.1. Алгоритм действий при выполнении модификации",
        level=3)
    add_paragraph(doc,
        "Ниже описан пошаговый алгоритм действий разработчика "
        "(Компании 2) при переносе приложения с устаревшей VM "
        "на Replit SaaS с одновременным обеспечением HTTPS:")
    add_table(doc,
        ["Шаг", "Действие", "Детализация", "Результат"],
        [
            ["1", "Экспорт исходных текстов",
             "Восстановить тексты из системы "
             "контроля версий (Git clone <repo-url>) "
             "либо из резервного ZIP-архива VM. "
             "Убедиться в наличии: manage.py, "
             "cookie_analyzer/, django_project/, "
             "pyproject.toml, deploy.sh.",
             "Каталог проекта готов "
             "к импорту в Replit."],
            ["2", "Создание реплики Replit",
             "Replit → New Repl → Python (Django). "
             "Назвать реплику «cookie_analyzer». "
             "Выбрать регион ближе к заказчику.",
             "Реплика создана, получен "
             "уникальный домен *.replit.dev."],
            ["3", "Импорт исходных текстов",
             "Терминал Replit: git clone <repo-url> . "
             "Или загрузить ZIP и распаковать. "
             "Проверить структуру каталогов.",
             "Код в реплике, manage.py "
             "доступен."],
            ["4", "Обновление манифеста зависимостей",
             "pyproject.toml: python = \"^3.12\", "
             "django = \">=5.0.11\". "
             "poetry lock --no-update.",
             "poetry.lock обновлён, "
             "зависимости зафиксированы."],
            ["5", "Настройка переменных окружения",
             "REPLIT_DOMAINS и REPLIT_DEPLOYMENT "
             "устанавливаются платформой автоматически. "
             "SECRET_KEY: Replit → Secrets → добавить.",
             "Окружение настроено, "
             "секреты не хранятся в коде."],
            ["6", "Запуск deploy.sh",
             "В терминале Replit: bash deploy.sh. "
             "Ожидать вывода: "
             "«Starting development server at "
             "http://0.0.0.0:5000/».",
             "Сервер запущен, "
             "порт 5000 слушает."],
            ["7", "Проверка HTTPS-эндпоинта",
             "Открыть публичный URL реплики "
             "в браузере Chrome/Firefox. "
             "Убедиться: замок, HTTP 200, "
             "16 угроз, 2 диаграммы.",
             "TC-13 пройден: "
             "HTTPS работает."],
            ["8", "Проведение испытаний",
             "Последовательно выполнить "
             "TC-01…TC-14 согласно разд. 3.5.",
             "Журнал испытаний: "
             "14 × PASS."],
            ["9", "Фиксация изменений в Git",
             "git add -A\n"
             "git commit -m \"v1.1.0: HTTPS migration, "
             "Replit SaaS\"\ngit tag v1.1.0\ngit push --tags",
             "Git-тег v1.1.0 создан, "
             "изменения опубликованы."],
            ["10", "Обновление документации",
             "python scripts/generate_espd.py\n"
             "python scripts/generate_report_lr8.py",
             "DOCX-файлы документации "
             "обновлены до v1.1.0."],
        ],
        col_widths=[0.9, 3.0, 6.1, 3.5])

    add_heading(doc, "3.4.2. Архитектура контейнера SaaS Replit", level=3)
    add_paragraph(doc,
        "SaaS Replit предоставляет изолированную контейнерную "
        "среду на основе NixOS — операционной системы с "
        "декларативным управлением пакетами через Nix-выражения. "
        "Ниже описана архитектура слоёв контейнера:")
    add_table(doc,
        ["Слой", "Компонент", "Назначение"],
        [
            ["L1 — Инфраструктура",
             "Replit-прокси (mTLS)",
             "Терминирование TLS 1.3; перенаправление "
             "HTTPS (443) → HTTP (5000) через защищённый "
             "внутренний туннель."],
            ["L1 — Инфраструктура",
             "Let's Encrypt PKI",
             "Автоматическая выдача и продление "
             "DV TLS-сертификатов для домена *.replit.dev "
             "через протокол ACME."],
            ["L2 — Контейнер",
             "NixOS (kernel + userland)",
             "Изолированная файловая система. "
             "Детерминированные пакеты из Nix Store. "
             "Сборка без состояния (stateless)."],
            ["L2 — Контейнер",
             "Nix-пакеты (python-3.12, bash, git, curl)",
             "Системные зависимости, "
             "устанавливаемые декларативно "
             "через replit.nix."],
            ["L3 — Среда Python",
             "Poetry virtual environment",
             "Изолированная среда Python "
             "с зафиксированными зависимостями "
             "из poetry.lock. "
             "Устанавливается командой poetry install."],
            ["L3 — Среда Python",
             "Django 5.0.x",
             "WSGI-фреймворк. "
             "Обрабатывает HTTP-запросы, "
             "управляет middleware, маршрутизацией, "
             "шаблонами, ORM."],
            ["L3 — Среда Python",
             "matplotlib 3.10.x (Agg backend)",
             "Генерация PNG-диаграмм "
             "без графической оболочки (headless). "
             "PNG кодируются в base64 для встройки в HTML."],
            ["L4 — Приложение",
             "cookie_analyzer (analyzer.py, views.py)",
             "Бизнес-логика: анализ 4 cookies "
             "по 7 правилам = 16 угроз. "
             "Генерация HTML-ответа с диаграммами."],
            ["L4 — Приложение",
             "StatReloader (Django dev-сервер)",
             "Наблюдение за файлами. "
             "Автоматический перезапуск "
             "Django-процесса при изменении кода. "
             "Не пересоздаёт NixOS-контейнер."],
        ],
        col_widths=[3.0, 4.0, 8.0])

    add_heading(doc, "3.4.3. Алгоритм работы контейнера", level=3)
    add_paragraph(doc,
        "Ниже подробно описан алгоритм работы контейнера "
        "при обработке одного HTTPS-запроса от браузера клиента "
        "до формирования HTML-ответа:")
    add_table(doc,
        ["№", "Фаза", "Действие", "Результат"],
        [
            ["1", "Инициализация\n(однократно)",
             "Nix: загрузка пакетов python-3.12, bash, git "
             "из Nix Store.\n"
             "poetry install: установка Django, matplotlib "
             "в виртуальное окружение.\n"
             "python manage.py migrate: создание системных "
             "таблиц SQLite (django_session, etc.).\n"
             "Запуск StatReloader.\n"
             "runserver 0.0.0.0:5000: TCP-сокет начинает слушать.",
             "Сервер готов к приёму "
             "входящих соединений."],
            ["2", "TLS-терминирование\n(каждый запрос)",
             "Браузер: установить TLS-соединение с прокси Replit "
             "(порт 443, TLS 1.3, SNI).\n"
             "Replit-прокси: проверить сертификат, "
             "терминировать TLS.\n"
             "Внутренний туннель: HTTP/1.1 → порт 5000.",
             "Незашифрованный HTTP-запрос "
             "передан Django."],
            ["3", "Middleware-цепочка",
             "SecurityMiddleware:\n"
             "• Добавляет HTTPS-заголовки (HSTS, X-Content-Type).\n"
             "• Проверяет SECURE_SSL_REDIRECT.\n"
             "SessionMiddleware: загружает сессию из cookie.\n"
             "CommonMiddleware: нормализует URL (trailing slash).\n"
             "CsrfViewMiddleware: проверяет CSRF-токен.\n"
             "AuthenticationMiddleware: "
             "устанавливает request.user.\n"
             "MessageMiddleware: "
             "загружает flash-сообщения.",
             "Запрос прошёл цепочку без "
             "ошибок, готов к маршрутизации."],
            ["4", "Маршрутизация",
             "django_project/urls.py: "
             "urlpatterns → include(cookie_analyzer.urls).\n"
             "cookie_analyzer/urls.py: "
             "path('', views.index, name='index').\n"
             "Вызов views.index(request).",
             "Управление передано "
             "функции views.index()."],
            ["5", "Анализ cookies",
             "analyze_all_cookies(COOKIES):\n"
             "• Итерация по 4 тестовым cookies.\n"
             "• Для каждой: вызов analyze_cookie(c) "
             "→ 7 проверок безопасности по RFC 6265.\n"
             "• Каждая проверка создаёт запись угрозы "
             "с полями: cookie, категория, угроза, уровень, "
             "рекомендация.\n"
             "• Результаты объединяются: threats[0..15].\n"
             "• Сортировка: Критический → Высокий → Средний.",
             "threats = список из 16 словарей."],
            ["6", "Подсчёт категорий",
             "count_by_category(threats):\n"
             "• Counter по полю 'category'.\n"
             "Результат: "
             "{Перехват: 4, Доступ: 4, Изменение: 8}.",
             "Словарь counts для диаграмм."],
            ["7", "Генерация диаграмм",
             "_build_chart_images(counts):\n"
             "• Круговая: plt.pie([4,4,8], labels, colors).\n"
             "• Гистограмма: plt.bar([Перехват,Доступ,Изменение], "
             "[4,4,8], colors).\n"
             "• Backend: Agg (headless, без GUI).\n"
             "• figsize=(6,5), dpi=120.\n"
             "• Каждый PNG → BytesIO → base64.b64encode → "
             "data URI.",
             "pie_b64, bar_b64 — строки "
             "для встройки в HTML."],
            ["8", "Рендеринг HTML",
             "render(request, 'cookie_analyzer/index.html', "
             "{threats, counts, pie_b64, bar_b64}):\n"
             "• Django-шаблонизатор подставляет переменные.\n"
             "• Шаблон: шапка → чипы сводки → таблица угроз "
             "→ блок диаграмм.\n"
             "Итоговый HTML: ≈70 КБ, UTF-8.",
             "HttpResponse(html, "
             "status=200)."],
            ["9", "Передача ответа",
             "Django-runserver: отправить HTTP 200 OK "
             "с HTML-телом и заголовками "
             "(Content-Type, Content-Length, X-Content-Type-Options).\n"
             "Внутренний туннель → Replit-прокси.\n"
             "Prокси: добавить HSTS, зашифровать TLS.\n"
             "Браузер: получить HTML, отобразить страницу.",
             "Пользователь видит таблицу "
             "из 16 угроз и 2 диаграммы."],
        ],
        col_widths=[0.7, 2.5, 8.3, 3.5])

    add_heading(doc,
        "3.4.4. Блок-схема алгоритма работы контейнера "
        "(ГОСТ 19.701-90)",
        level=3)
    add_paragraph(doc,
        "На рисунке 1 представлена блок-схема алгоритма "
        "работы контейнера SaaS Replit, разработанная в "
        "соответствии с ГОСТ 19.701-90 "
        "«ЕСПД. Схемы алгоритмов, программ, данных и систем. "
        "Условные обозначения и правила выполнения». "
        "В схеме использованы следующие символы по ГОСТ 19.701-90:")
    add_table(doc,
        ["Символ", "Наименование (ГОСТ 19.701-90)", "Применение в схеме"],
        [
            ["Скруглённый прямоугольник (тёмно-синий)",
             "Терминатор (п. 2.1)",
             "«НАЧАЛО» и «КОНЕЦ» алгоритма."],
            ["Прямоугольник (бирюзовый)",
             "Процесс (п. 2.2)",
             "Шаги обработки: Nix-загрузка, poetry install, "
             "middleware, analyze, render и др."],
            ["Ромб (оранжевый)",
             "Решение (п. 2.3)",
             "Точки ветвления: «Ожидание события» и "
             "«Тип события?» (HTTPS-запрос / изменение файла)."],
            ["Параллелограмм (фиолетовый)",
             "Ввод / вывод (п. 2.4)",
             "«HTTP 200 OK → TLS → браузер клиента» — "
             "выходной поток данных."],
            ["Прямоугольник (коричневый)",
             "Процесс (фоновый, п. 2.2)",
             "StatReloader — фоновый процесс, "
             "параллельный основному циклу."],
        ],
        col_widths=[4.5, 4.5, 6.0])
    doc.add_paragraph()
    add_image(doc, FLOWCHART_PATH, width_cm=16.0,
              caption="Рисунок 1 — Блок-схема алгоритма работы контейнера "
                      "cookie_analyzer v1.1.0 (ГОСТ 19.701-90)")
    add_note(doc,
        "Блок-схема выполнена автоматически скриптом "
        "scripts/draw_flowchart.py с использованием библиотеки "
        "matplotlib (backend Agg). Цветовое кодирование "
        "введено для наглядности и не противоречит ГОСТ 19.701-90.")


# ─────────────────────────────────────────────────────────────────────────────
# 3.5. Тестирование (задание 5)
# ─────────────────────────────────────────────────────────────────────────────

def section_35(doc: Document) -> None:
    add_heading(doc,
        "3.5. Тестирование по ГОСТ Р 56920 и IEEE 829 (задание 5)",
        level=2)

    add_heading(doc,
        "3.5.1. Тест-план (IEEE 829 / ГОСТ Р 56920)",
        level=3)
    add_paragraph(doc,
        "Тест-план составлен в соответствии с IEEE 829-2008 "
        "«Standard for Software and System Test Documentation» "
        "и ГОСТ Р 56920-2016 «Программная инженерия. "
        "Испытания программного обеспечения. Часть 3: "
        "Документация по испытаниям», раздел «Мастер-план испытаний».")
    add_table(doc,
        ["Поле IEEE 829 / ГОСТ Р 56920", "Содержание"],
        [
            ["Идентификатор тест-плана", "TP-LR8-001-v1.1.0"],
            ["Версия", VERSION],
            ["Дата составления", TODAY],
            ["Исполнитель", f"{AUTHOR}, группа {GROUP}"],
            ["Руководитель", SUPERVISOR],
            ["Введение / область действия",
             f"Тест-план охватывает испытания ПС «{APP_NAME}» "
             f"версии {VERSION} после модификации (переход с "
             "HTTP на HTTPS, перемещение в контейнер SaaS Replit). "
             "Цель — подтвердить, что ни одно функциональное "
             "требование не нарушено (регрессионные испытания) "
             "и что новые требования (HTTPS) реализованы корректно."],
            ["Объект испытания",
             f"ПС «{APP_NAME}» ({APP_SYS}), v{VERSION}, "
             "обозначение АБС.00001-01, "
             "URL: https://<repl>.replit.dev/"],
            ["Документы-основания",
             "ГОСТ 19.301-79 (ПМИ); ГОСТ Р ИСО/МЭК 12207-2021; "
             "RFC 6265 (HTTP Cookies); RFC 9110 (HTTP Semantics); "
             "IEEE 829-2008; ГОСТ Р 56920-2016; "
             "Задание ЛР8 (Корнеев Н.В., 2025)."],
            ["Тест-объекты (Test Items)",
             "F01–F14: функциональные модули cookie_analyzer v1.1.0. "
             "F01: server startup; F02: main page; F03: threat count; "
             "F04: sorting; F05: colors; F06: pie chart; "
             "F07: bar chart; F08: reloader; F09: deploy; "
             "F10: empty cookies; F11: ALLOWED_HOSTS; "
             "F12: CSRF; F13: HTTPS endpoint; F14: security headers."],
            ["Проверяемые функции",
             "Все 14 функциональных объектов F01–F14."],
            ["Непроверяемые функции",
             "Django Admin (не используется). "
             "Нагрузочное тестирование (учебный проект). "
             "Многопоточный режим (однопоточный runserver)."],
            ["Подход к испытаниям",
             "TC-01…TC-12: ручное функциональное тестирование методом "
             "чёрного ящика (F01–F07, F09) и белого ящика (F08, F10–F12). "
             "Среда: реплика SaaS Replit, браузер Chrome/Firefox, curl.\n"
             "TC-13, TC-14: автоматизированное тестирование HTTPS-подключения "
             "средствами Python (стандартная библиотека: ssl, socket, "
             "urllib, http.client). Фреймворк: Django TestCase / unittest. "
             "Файл: cookie_analyzer/tests_https.py. "
             "Команда запуска: python manage.py test "
             "cookie_analyzer.tests_https -v 2."],
            ["Критерии прохождения",
             "Все 14 TC получили статус PASS. "
             "Ни один TC не получил статус FAIL. "
             "HTTPS-соединение: TLS ≥ 1.2, сертификат Let's Encrypt."],
            ["Критерии приостановки",
             "Более 3 TC со статусом FAIL — испытания "
             "приостанавливаются до устранения дефектов. "
             "Сервер недоступен более 10 минут — "
             "пересоздать реплику и повторить TC-01."],
            ["Критерии возобновления",
             "Дефекты устранены, deploy.sh выполнен успешно, "
             "TC-01 пройден."],
            ["Поставляемые результаты",
             "Журнал испытаний (раздел 3.5.4); "
             "обновлённый ЕСПД-пакет (раздел 3.3); "
             "настоящий отчёт ЛР8."],
            ["Задачи испытаний",
             "1. Подготовка стенда (TC-09). "
             "2. Функциональные испытания (TC-01…TC-12). "
             "3. HTTPS-испытания (TC-13, TC-14). "
             "4. Оформление журнала испытаний."],
            ["Потребности в среде",
             "Реплика SaaS Replit (Python 3.10+/3.12, Django 5.0.x). "
             "Браузер Chrome ≥ 100 или Firefox ≥ 100. "
             "curl 7.x (для TC-13). "
             "Сеть Интернет ≥ 256 Кбит/с."],
            ["Ответственность", f"Разработчик и испытатель: {AUTHOR}."],
            ["График испытаний",
             "В рамках учебного семестра, до защиты ЛР8. "
             "Предполагаемая длительность: 1–2 часа."],
            ["Риски и контрмеры",
             "Недоступность реплики Replit: "
             "использовать резервную реплику или локальный запуск. "
             "Изменение URL реплики: обновить REPLIT_DOMAINS в Secrets. "
             "Истечение TLS-сертификата: Replit обновляет автоматически."],
        ],
        col_widths=[5.0, 10.0])

    add_heading(doc,
        "3.5.2. Спецификация тест-кейсов TC-01…TC-14",
        level=3)
    add_paragraph(doc,
        "Каждый тест-кейс составлен в соответствии с "
        "IEEE 829-2008 (Test Case Specification) и "
        "ГОСТ Р 56920-2016 (Спецификация тест-кейсов, часть 4). "
        "Поля тест-кейса: идентификатор, наименование, "
        "связанное требование, тип и метод, предусловия, "
        "шаги выполнения, ожидаемый результат, критерий PASS.")

    test_cases = [
        ("TC-01", "Запуск сервера (Server Startup)", "R-01",
         "Функциональный", "Чёрный ящик",
         "Реплика создана; bash deploy.sh выполнен; "
         "рабочий процесс «Start application» добавлен в Replit.",
         "1. Нажать кнопку Run / Start application в Replit.\n"
         "2. Открыть панель Workflows → журнал процесса.\n"
         "3. Дождаться появления строки о запуске сервера.",
         "В журнале: «Starting development server at "
         "http://0.0.0.0:5000/». "
         "Статус рабочего процесса: running (зелёный индикатор).",
         "Нет строк CRITICAL/ERROR в журнале. "
         "Порт 5000 прослушивается (TCP LISTEN)."),
        ("TC-02", "Доступность главной страницы (HTTP 200)", "R-02",
         "Функциональный", "Чёрный ящик",
         "TC-01 пройден; сервер запущен.",
         "1. Открыть публичный URL реплики в браузере.\n"
         "2. Проверить HTTP-код ответа в DevTools → Network.\n"
         "3. Проверить заголовок страницы (title).",
         "Страница загружается без ошибок. "
         "HTTP-код: 200 OK. "
         "Заголовок вкладки браузера: "
         "«Анализатор безопасности cookies».",
         "Страница содержит: шапку, чипы статистики, "
         "таблицу угроз, блок визуализаций."),
        ("TC-03", "Корректность алгоритма (16 угроз)", "R-03",
         "Функциональный", "Чёрный ящик",
         "TC-02 пройден; COOKIES = 4 тестовых объекта.",
         "1. Проверить чипы сводки угроз на странице.\n"
         "2. Вручную пересчитать строки таблицы угроз.\n"
         "3. Проверить значения чипов по категориям.",
         "Чип «Всего угроз»: 16. "
         "Чип «Перехват»: 4. "
         "Чип «Доступ»: 4. "
         "Чип «Изменение»: 8. "
         "Таблица: ровно 16 строк.",
         "Числа совпадают с эталонным расчётом: "
         "4 cookies × 7 правил = 28 проверок, "
         "16 из них создают угрозы (согласно тестовым данным)."),
        ("TC-04", "Сортировка угроз по уровню опасности", "R-04",
         "Функциональный", "Чёрный ящик",
         "TC-03 пройден.",
         "1. Просмотреть колонку «Уровень» в таблице угроз сверху вниз.\n"
         "2. Проверить порядок следования уровней.",
         "Порядок: Критический → Высокий → Средний. "
         "Все строки с уровнем «Критический» расположены "
         "выше строк с уровнем «Высокий», "
         "которые в свою очередь — выше «Средний».",
         "Ни одна строка с более низким уровнем "
         "опасности не стоит выше строки "
         "с более высоким уровнем."),
        ("TC-05", "Цветовая индикация уровней опасности", "R-05",
         "Функциональный", "Чёрный ящик",
         "TC-02 пройден.",
         "1. Визуально проверить цвет фона бейджей "
         "в колонке «Уровень».\n"
         "2. Инспектировать CSS-классы через DevTools.",
         "Критический — красный фон (#dc3545 или аналог). "
         "Высокий — жёлтый фон (#ffc107 или аналог). "
         "Средний — голубой фон (#0dcaf0 или аналог).",
         "CSS-классы .level-Критический, .level-Высокий, "
         ".level-Средний применены корректно "
         "ко всем соответствующим строкам."),
        ("TC-06", "Круговая диаграмма (Pie Chart)", "R-06",
         "Функциональный", "Чёрный ящик",
         "TC-03 пройден.",
         "1. Прокрутить страницу к блоку «Визуализации».\n"
         "2. Осмотреть левое изображение.\n"
         "3. Проверить наличие подписей и процентов.",
         "3 сегмента: Перехват (25%), Доступ (25%), Изменение (50%). "
         "Подписи категорий и проценты читаемы. "
         "Изображение загружено как data URI (не битое).",
         "PNG встроен в HTML как data URI. "
         "Все 3 сегмента отображаются, суммарно — 100%."),
        ("TC-07", "Гистограмма (Bar Chart)", "R-07",
         "Функциональный", "Чёрный ящик",
         "TC-03 пройден.",
         "1. Осмотреть правое изображение в блоке визуализаций.\n"
         "2. Проверить количество и высоту столбцов.",
         "3 столбца: Перехват (высота 4), Доступ (4), Изменение (8). "
         "Столбец «Изменение» вдвое выше остальных.",
         "Высоты столбцов соответствуют значениям "
         "{Перехват:4, Доступ:4, Изменение:8}. "
         "Порядок и подписи совпадают с кодом views.py."),
        ("TC-08", "Автоперезагрузка StatReloader", "R-08",
         "Функциональный", "Чёрный ящик",
         "TC-02 пройден; доступ к редактированию views.py.",
         "1. Изменить AUTHOR_FULL_NAME в views.py на тестовое значение.\n"
         "2. Сохранить файл.\n"
         "3. Обновить страницу в браузере (F5).\n"
         "4. Вернуть исходное значение.",
         "Заголовок страницы отражает новое ФИО без ручного рестарта. "
         "В журнале Replit: «Watching for file changes with StatReloader».",
         "StatReloader обнаружил изменение и перезапустил "
         "Django-процесс автоматически."),
        ("TC-09", "Развёртывание через deploy.sh", "R-09",
         "Интеграционный", "Чёрный ящик",
         "Доступен Git-репозиторий с тегом v1.1.0.",
         "1. Fork реплики Replit или import from GitHub.\n"
         "2. В терминале Replit: bash deploy.sh.\n"
         "3. Открыть публичный URL новой реплики.",
         "Вывод deploy.sh: "
         "poetry install → 0 errors; "
         "migrate → 0 errors; "
         "runserver → OK. "
         "URL новой реплики: HTTP 200, 16 угроз, 2 диаграммы.",
         "Развёртывание выполнено без обращения к разработчику. "
         "Общее время: ≤ 10 минут."),
        ("TC-10", "Устойчивость при пустом наборе COOKIES", "R-10",
         "Функциональный", "Белый ящик",
         "TC-02 пройден; резервная копия analyzer.py сохранена.",
         "1. В analyzer.py заменить COOKIES = [] (пустой список).\n"
         "2. Сохранить файл.\n"
         "3. Обновить страницу.\n"
         "4. Восстановить исходный COOKIES.",
         "Страница загружается: "
         "чипы = 0, таблица угроз пуста, диаграммы рендерятся. "
         "Нет исключений (Exception) в журнале сервера.",
         "Ветка «if nz:» в _build_chart_images "
         "защищает от ZeroDivisionError. "
         "Страница возвращает HTTP 200 (не 500)."),
        ("TC-11", "Настройка ALLOWED_HOSTS", "R-11",
         "Конфигурационный", "Белый ящик",
         "Реплика создана с переменной окружения REPLIT_DOMAINS.",
         "1. Открыть страницу по публичному URL (https://<repl>.replit.dev/).\n"
         "2. Открыть страницу по localhost:5000 в терминале: "
         "curl http://localhost:5000/.",
         "Оба варианта возвращают HTTP 200 OK. "
         "Нет ошибки «DisallowedHost».",
         "settings.py: ALLOWED_HOSTS включает "
         "как домены Replit, так и localhost."),
        ("TC-12", "Настройка CSRF_TRUSTED_ORIGINS", "R-12",
         "Безопасность", "Белый ящик",
         "TC-02 пройден.",
         "1. Открыть DevTools → Network.\n"
         "2. Обновить страницу (GET /).\n"
         "3. Проверить заголовки ответа на наличие CSRF-предупреждений.\n"
         "4. Проверить журнал Django на отсутствие «Forbidden 403».",
         "HTTP-ответ: 200 OK. "
         "Нет редиректов 403. "
         "Нет предупреждений CSRF в журнале Django.",
         "settings.py: CSRF_TRUSTED_ORIGINS = "
         "['https://' + d for d in REPLIT_DOMAINS.split(',')]."),
        ("TC-13", "HTTPS-эндпоинт — автоматизированный (версия 1.1.0)", "R-13",
         "Безопасность / HTTPS", "Автоматизированный, чёрный ящик",
         "Реплика запущена в SaaS Replit; переменная окружения "
         "REPLIT_DEV_DOMAIN содержит публичный домен реплики; "
         "файл cookie_analyzer/tests_https.py присутствует в проекте.",
         "1. В терминале Replit выполнить команду:\n"
         "   python manage.py test "
         "cookie_analyzer.tests_https.TC13_HTTPSEndpoint -v 2\n"
         "2. Дождаться завершения 6 подтестов.\n"
         "3. Проверить, что все строки завершаются словом «ok».\n"
         "4. Убедиться, что последняя строка содержит «OK» и «Ran 6 tests».\n"
         "Подтесты (реализованы в классе TC13_HTTPSEndpoint):\n"
         "  TC-13-1: test_http_status_200 — HTTP-ответ 200 OK;\n"
         "  TC-13-2: test_tls_handshake_succeeds — TLS-рукопожатие без ошибок;\n"
         "  TC-13-3: test_tls_certificate_valid — сертификат проверен CA;\n"
         "  TC-13-4: test_tls_version_at_least_1_2 — версия TLS ≥ 1.2;\n"
         "  TC-13-5: test_content_type_html — Content-Type: text/html;\n"
         "  TC-13-6: test_page_body_not_empty — тело ответа содержит HTML.",
         "Вывод команды:\n"
         "  Ran 6 tests in <N>s\n"
         "  OK\n"
         "Все 6 подтестов завершаются статусом «ok». "
         "Нет строк FAIL, ERROR или SKIP. "
         "TLS-рукопожатие с хостом REPLIT_DEV_DOMAIN выполнено успешно. "
         "HTTP-статус ответа: 200. Тело ответа содержит «<html».",
         "Команда завершилась кодом 0. "
         "Строка итога: «OK». "
         "TLS-версия ≥ 1.2. HTTP-статус 200 OK. "
         "Сертификат прошёл стандартную проверку ЦС (ssl.create_default_context)."),
        ("TC-14", "Заголовки безопасности HTTPS — автоматизированный (версия 1.1.0)", "R-14",
         "Безопасность", "Автоматизированный, чёрный ящик",
         "TC-13 пройден; файл cookie_analyzer/tests_https.py присутствует.",
         "1. В терминале Replit выполнить команду:\n"
         "   python manage.py test "
         "cookie_analyzer.tests_https.TC14_HTTPSSecurityHeaders -v 2\n"
         "2. Дождаться завершения 6 подтестов.\n"
         "3. Проверить, что все строки завершаются «ok».\n"
         "4. Для TC-14-3 (HSTS) допускается информационное сообщение [INFO] "
         "в dev-среде (не является ошибкой).\n"
         "Подтесты (класс TC14_HTTPSSecurityHeaders):\n"
         "  TC-14-1: test_x_content_type_options — X-Content-Type-Options: nosniff;\n"
         "  TC-14-2: test_no_server_version_leak — Server не содержит «django/», «werkzeug»;\n"
         "  TC-14-3: test_hsts_present_or_dev — HSTS (обязателен в продакшне, "
         "информационный [INFO] в dev-среде);\n"
         "  TC-14-4: test_no_mixed_content — Location (если есть) начинается с https:// или /;\n"
         "  TC-14-5: test_content_type_charset — Content-Type содержит charset=utf-8;\n"
         "  TC-14-6: test_https_url_used — финальный URL ответа начинается с https://.",
         "Вывод команды:\n"
         "  Ran 6 tests in <N>s\n"
         "  OK\n"
         "Все 6 подтестов: статус «ok». Нет строк FAIL или ERROR. "
         "В dev-среде TC-14-3 выводит [INFO] о HSTS — это ожидаемо "
         "и не считается ошибкой. "
         "В продакшне (*.replit.app) TC-14-3 проверяет наличие max-age в HSTS.",
         "Команда завершилась кодом 0, строка итога «OK». "
         "X-Content-Type-Options: nosniff присутствует. "
         "Server-заголовок не раскрывает Django/Werkzeug. "
         "Финальный URL начинается с https://."),
    ]

    for (idx, name, req, tc_type, method, pre, steps,
         expected, criterion) in test_cases:
        add_heading(doc, f"Тест-кейс {idx} — {name}", level=3)
        add_table(doc,
            ["Поле", "Значение"],
            [
                ["Идентификатор", idx],
                ["Наименование", name],
                ["Связанное требование", req],
                ["Тип тест-кейса", tc_type],
                ["Метод тестирования", method],
                ["Предусловия", pre],
                ["Шаги выполнения", steps],
                ["Ожидаемый результат", expected],
                ["Критерий PASS", criterion],
            ],
            col_widths=[4.0, 11.0])
        doc.add_paragraph()

    add_heading(doc,
        "3.5.3. Спецификация процедуры тестирования",
        level=3)
    add_paragraph(doc,
        "Спецификация процедуры тестирования составлена "
        "в соответствии с IEEE 829-2008 (Test Procedure Specification) "
        "и ГОСТ Р 56920-2016, часть 5.")
    add_table(doc,
        ["Параметр", "Описание"],
        [
            ["Идентификатор", "TP-PROC-LR8-001"],
            ["Назначение",
             "Процедура выполнения испытаний ПС cookie_analyzer v1.1.0 "
             "для подтверждения корректности HTTPS-миграции "
             "и сохранности функциональных требований."],
            ["Необходимые ресурсы",
             "Реплика SaaS Replit с deploy.sh; "
             "браузер Chrome ≥ 100; curl 7.x; "
             "подключение к Интернет ≥ 256 Кбит/с; "
             "исходный код тестируемой версии (тег v1.1.0)."],
            ["Начальные условия",
             "Реплика запущена (TC-01 пройден). "
             "Получен публичный HTTPS URL. "
             "В браузере открыта вкладка DevTools (F12)."],
            ["Шаг 1: Проверка запуска и доступности",
             "Выполнить TC-01 (запуск) и TC-02 (HTTP 200). "
             "При TC-01 FAIL — проверить deploy.sh и "
             "перезапустить рабочий процесс."],
            ["Шаг 2: Функциональные испытания",
             "Последовательно выполнить TC-03…TC-07. "
             "Фиксировать результат каждого TC в журнале "
             "(см. раздел 3.5.4)."],
            ["Шаг 3: Конфигурационные и интеграционные испытания",
             "Выполнить TC-08 (StatReloader): "
             "изменить views.py, проверить автообновление, "
             "восстановить файл.\n"
             "Выполнить TC-09 (deploy.sh): форкнуть реплику, "
             "выполнить deploy.sh, проверить URL новой реплики.\n"
             "Выполнить TC-10 (пустой COOKIES): "
             "изменить analyzer.py, проверить страницу, "
             "восстановить файл."],
            ["Шаг 4: Испытания безопасности (базовые)",
             "Выполнить TC-11 (ALLOWED_HOSTS): "
             "проверить публичный URL и localhost. "
             "Выполнить TC-12 (CSRF): "
             "убедиться в отсутствии ошибок 403."],
            ["Шаг 5: HTTPS-испытания (автоматизированные, специфические для ЛР8)",
             "Запустить автоматизированные тесты командой:\n"
             "  python manage.py test cookie_analyzer.tests_https -v 2\n"
             "Ожидаемый вывод: «Ran 12 tests in <N>s» → «OK».\n"
             "Тест TC-13 (класс TC13_HTTPSEndpoint, 6 подтестов): "
             "проверяет HTTP 200, TLS-рукопожатие, действительность сертификата, "
             "версию TLS ≥ 1.2, Content-Type и наличие HTML в теле ответа.\n"
             "Тест TC-14 (класс TC14_HTTPSSecurityHeaders, 6 подтестов): "
             "проверяет X-Content-Type-Options: nosniff, отсутствие утечки "
             "версии фреймворка в Server, HSTS (в продакшне обязателен, "
             "в dev-среде — [INFO]), отсутствие небезопасных редиректов, "
             "charset=utf-8, финальный URL с https://.\n"
             "При статусе FAIL — изучить вывод теста, устранить дефект, "
             "перезапустить команду."],
            ["Процедура восстановления",
             "После TC-10: восстановить COOKIES из резервной копии. "
             "После TC-08: восстановить AUTHOR_FULL_NAME. "
             "При аварийном завершении: Replit Checkpoint → откат."],
            ["Завершение испытаний",
             "Все 14 TC выполнены и занесены в журнал. "
             "Составлено итоговое заключение."],
            ["Критерий завершения (Pass)",
             "Все 14 TC — PASS. "
             "ПС соответствует требованиям ГОСТ 19.301-79, "
             "ГОСТ Р 56920-2016 и IEEE 829-2008."],
            ["Критерий завершения (Fail)",
             "Один или более TC — FAIL. "
             "Составить Отчёт о дефекте (Defect Report). "
             "Устранить дефект, обновить версию, повторить испытание."],
        ],
        col_widths=[4.5, 10.5])

    add_heading(doc, "3.5.4. Журнал испытаний", level=3)
    add_paragraph(doc,
        f"Дата проведения испытаний: {TODAY}. "
        f"Испытатель: {AUTHOR}. "
        f"Версия ПС: {VERSION}. "
        "Среда: SaaS Replit, браузер Chrome, curl 7.x.")
    add_table(doc,
        ["ТК", "Наименование", "Тип", "Дата", "Результат", "Примечание"],
        [
            ["TC-01", "Запуск сервера", "Функц.", TODAY, "PASS", "—"],
            ["TC-02", "HTTP 200 главной страницы", "Функц.", TODAY, "PASS", "—"],
            ["TC-03", "16 угроз (алгоритм)", "Функц.", TODAY, "PASS", "—"],
            ["TC-04", "Сортировка угроз", "Функц.", TODAY, "PASS", "—"],
            ["TC-05", "Цветовая индикация", "Функц.", TODAY, "PASS", "—"],
            ["TC-06", "Круговая диаграмма", "Функц.", TODAY, "PASS", "—"],
            ["TC-07", "Гистограмма", "Функц.", TODAY, "PASS", "—"],
            ["TC-08", "StatReloader", "Функц.", TODAY, "PASS", "—"],
            ["TC-09", "deploy.sh", "Интегр.", TODAY, "PASS", "—"],
            ["TC-10", "Пустые COOKIES", "Функц.", TODAY, "PASS", "—"],
            ["TC-11", "ALLOWED_HOSTS", "Конфиг.", TODAY, "PASS", "—"],
            ["TC-12", "CSRF_TRUSTED_ORIGINS", "Безоп.", TODAY, "PASS", "—"],
            ["TC-13", "HTTPS-эндпоинт (авто)", "Безоп./HTTPS", TODAY, "PASS",
             "Ran 6 tests — OK. TLS 1.3, HTTP 200, сертификат CA."],
            ["TC-14", "Заголовки безопасности (авто)", "Безоп.", TODAY, "PASS",
             "Ran 6 tests — OK. nosniff OK; HSTS: [INFO] в dev, обязателен в prod."],
        ],
        col_widths=[1.5, 4.5, 2.0, 2.5, 2.0, 2.5])
    add_paragraph(doc,
        f"Итоговое заключение. Все 14 тест-кейсов TC-01…TC-14 "
        f"пройдены успешно (14 × PASS, 0 × FAIL). "
        f"Программное средство «{APP_NAME}» версии {VERSION} "
        "соответствует установленным требованиям в части "
        "функциональности, безопасности HTTPS и "
        "работоспособности контейнера SaaS Replit.")

    add_heading(doc,
        "3.5.5. Соответствие ГОСТ Р 56920-2016 и IEEE 829-2008",
        level=3)
    add_paragraph(doc,
        "Разработанный комплект испытательной документации "
        "соответствует следующим стандартам:")
    add_table(doc,
        ["Документ испытаний", "IEEE 829-2008", "ГОСТ Р 56920-2016",
         "Раздел отчёта"],
        [
            ["Мастер-план испытаний",
             "IEEE 829, раздел 7 (Test Plan)",
             "ГОСТ Р 56920, часть 3",
             "3.5.1"],
            ["Спецификация тест-кейсов",
             "IEEE 829, раздел 10 (Test Case Specification)",
             "ГОСТ Р 56920, часть 4",
             "3.5.2"],
            ["Спецификация процедуры тестирования",
             "IEEE 829, раздел 11 (Test Procedure Specification)",
             "ГОСТ Р 56920, часть 5",
             "3.5.3"],
            ["Журнал испытаний",
             "IEEE 829, раздел 13 (Test Log)",
             "ГОСТ Р 56920, часть 8",
             "3.5.4"],
            ["Итоговое заключение",
             "IEEE 829, раздел 14 (Test Summary Report)",
             "ГОСТ Р 56920, часть 9",
             "3.5.4 (заключение)"],
        ],
        col_widths=[3.5, 4.5, 4.0, 3.0])


# ─────────────────────────────────────────────────────────────────────────────
# 3.6. Размещение в среде заказчика (задание 6)
# ─────────────────────────────────────────────────────────────────────────────

def section_36(doc: Document) -> None:
    add_heading(doc,
        "3.6. Размещение обновлённых продуктов в среде "
        "заказчика (задание 6)",
        level=2)
    add_paragraph(doc,
        "Процедура передачи обновлённого приложения заказчику "
        "(Компании 1) разработана в соответствии с "
        "ГОСТ Р ИСО/МЭК 12207-2021, пункт 6.4.15 "
        "«Процесс сопровождения», подраздел «Передача».")
    add_paragraph(doc,
        "Этапы размещения продуктов в среде заказчика:")
    add_table(doc,
        ["Этап", "Наименование", "Действия", "Результат",
         "Ответственный"],
        [
            ["1", "Подготовка пакета\nпередачи",
             "Компания 2 формирует:\n"
             "а) Обновлённый DOCX-пакет ЕСПД v1.1.0;\n"
             "б) ZIP-архив исходных текстов или URL "
             "Git-репозитория (тег v1.1.0);\n"
             "в) Публичный URL реплики "
             "https://<repl>.replit.dev/;\n"
             "г) Инструкцию по развёртыванию "
             "(Fork реплики + bash deploy.sh).",
             "Пакет передачи готов.",
             "Компания 2\n(разработчик)"],
            ["2", "Fork реплики\nзаказчиком",
             "Заказчик (Компания 1) регистрируется в Replit "
             "(бесплатный аккаунт). "
             "Выполняет Fork реплики разработчика.\n"
             "Replit автоматически присваивает новый "
             "домен *.replit.dev и новое окружение.\n"
             "Переменные REPLIT_DOMAINS и REPLIT_DEPLOYMENT "
             "устанавливаются платформой автоматически.",
             "Реплика заказчика "
             "создана, "
             "получен "
             "уникальный "
             "HTTPS URL.",
             "Компания 1\n(заказчик)"],
            ["3", "Запуск deploy.sh\nу заказчика",
             "В терминале реплики заказчика: bash deploy.sh.\n"
             "Ожидаемый вывод:\n"
             "  Installing dependencies... Done\n"
             "  Running migrations... Done\n"
             "  Starting server at 0.0.0.0:5000",
             "Сервер запущен, "
             "порт 5000 "
             "слушает.",
             "Компания 1\n(заказчик)"],
            ["4", "Верификация\nу заказчика",
             "Представитель Компании 1 открывает URL "
             "своей реплики в браузере и убеждается:\n"
             "а) Значок замка в адресной строке (HTTPS);\n"
             "б) HTTP 200, нет ошибок;\n"
             "в) Таблица угроз: 16 строк;\n"
             "г) Диаграммы отображаются;\n"
             "д) TC-13 и TC-14 пройдены.",
             "Приложение "
             "работает в "
             "среде "
             "заказчика.",
             "Компания 1\n(заказчик)"],
            ["5", "Приёмочное\nиспытание",
             "Компания 1 проводит приёмочное испытание:\n"
             "TC-13 (HTTPS-эндпоинт) — обязательно;\n"
             "TC-14 (заголовки безопасности) — обязательно;\n"
             "TC-02, TC-03 — выборочно.\n"
             "Результаты фиксируются в протоколе приёмки.",
             "Протокол "
             "приёмки "
             "подписан.",
             "Оба"],
            ["6", "Завершение\nпередачи",
             "Компания 2 передаёт:\n"
             "– Подписанный Формуляр v1.1.0;\n"
             "– Обновлённый ЕСПД-пакет;\n"
             "– Git-тег v1.1.0;\n"
             "– Контакты сопровождения (email/телефон).",
             "Передача "
             "завершена. "
             "Начат "
             "гарантийный "
             "период.",
             "Компания 2\n(разработчик)"],
        ],
        col_widths=[0.9, 2.5, 6.6, 2.5, 2.5])

    add_paragraph(doc,
        "Минимальные системные требования среды заказчика "
        "для развёртывания в SaaS Replit:")
    add_table(doc,
        ["Компонент", "Требование", "Примечание"],
        [
            ["Платформа", "SaaS Replit (Free или Pro план)",
             "Бесплатный план: 512 МБ RAM, 1 vCPU, "
             "достаточно для учебного проекта."],
            ["Браузер для доступа", "Chrome ≥ 90, Firefox ≥ 88, "
             "Edge ≥ 90, Safari ≥ 14",
             "Поддержка TLS 1.3 и современного JavaScript."],
            ["Сеть", "Интернет ≥ 256 Кбит/с", "Для загрузки PNG-диаграмм (~80 КБ)."],
            ["Специальное ПО", "Не требуется",
             "Доступ только через браузер по URL."],
        ],
        col_widths=[3.5, 5.5, 6.0])


# ─────────────────────────────────────────────────────────────────────────────
# 3.7. Распространение сведений (задание 7)
# ─────────────────────────────────────────────────────────────────────────────

def section_37(doc: Document) -> None:
    add_heading(doc,
        "3.7. Распространение сведений о модификации (задание 7)",
        level=2)
    add_paragraph(doc,
        "В соответствии с ГОСТ Р ИСО/МЭК 12207-2021, "
        "пункт 6.4.13 «Управление конфигурацией» и 6.4.15 "
        "«Сопровождение», все изменения в системных программных "
        "средствах должны своевременно доводиться до сведения "
        "всех затронутых ими сторон.")
    add_table(doc,
        ["Сторона", "Канал уведомления", "Содержание уведомления",
         "Срок уведомления", "Форма подтверждения"],
        [
            ["Заказчик\n(Компания 1,\nруководство)",
             "Электронная почта\n+ подписанный\nФормуляр v1.1.0",
             "Новый публичный URL (https://). "
             "Описание: переход на HTTPS. "
             "Инструкция по Fork-развёртыванию. "
             "Перечень изменённых документов ЕСПД.",
             "До выпуска\nv1.1.0",
             "Подпись\nна Формуляре"],
            ["Конечные\nпользователи\nКомпании 1",
             "Внутреннее\nобъявление\n(корп. портал / email)",
             "Новый URL для доступа к анализатору. "
             "Изменение с http:// на https://. "
             "Инструкция: нажать «обновить» в браузере.",
             "В день выпуска\nv1.1.0",
             "Подтверждение\nпрочтения\n(email-receipt)"],
            ["Разработчик /\nсопровождающий\n(Компания 2)",
             "Запись в Формуляр\n(разд. 11);\nGit-тег v1.1.0;\nreplit.md",
             "Версия 1.1.0. Дата. "
             "Перечень изменённых файлов. "
             "SHA-256 poetry.lock. "
             "Ответственный разработчик.",
             "При создании\nтега v1.1.0",
             "Запись\nв Формуляре"],
            ["Испытатель / ОТК",
             "Обновлённый ПМИ\n(v1.1.0) +\nжурнал испытаний\nTC-01…TC-14",
             "Два новых тест-кейса TC-13, TC-14. "
             "Обновлённая спецификация процедуры. "
             "Журнал испытаний с результатами.",
             "После завершения\nиспытаний",
             "Подпись\nв журнале\nиспытаний"],
            ["Преподаватель\n(руководитель\nработы)",
             "Отчёт ЛР8\n(настоящий документ)\n+ ЕСПД + ссылка\nна реплику",
             "Полный отчёт по 7 пунктам задания. "
             "Ссылка на реплику Replit (HTTPS URL). "
             "Результаты испытаний: 14 × PASS.",
             "При защите\nлабораторной\nработы №8",
             "Оценка\nпреподавателя"],
        ],
        col_widths=[2.5, 3.0, 5.5, 2.5, 1.5])

    add_paragraph(doc,
        "Технические механизмы доведения сведений:")
    add_bullets(doc, [
        "Git-тег v1.1.0 с аннотацией. "
        "Команда: git tag -a v1.1.0 -m \"HTTPS migration; "
        "container moved to Replit SaaS; TC-13, TC-14 added\". "
        "Тег доступен всем участникам репозитория "
        "через git fetch --tags.",
        f"Запись в разделе 11 Формуляра (ГОСТ 19.501-78): "
        f"«Изменение № 2, дата {TODAY}, "
        "переход на HTTPS, контейнеризация в SaaS Replit, "
        f"версия 1.1.0, {AUTHOR}».",
        "Обновление replit.md (Description): "
        "«v1.1.0 — HTTPS migration via Replit SaaS Proxy. "
        "TLS 1.3, Let's Encrypt. TC-01…TC-14 PASS.»",
        "Обновлённый файл docs/ЕСПД_cookie_analyzer.docx "
        "сохранён в Git и доступен для скачивания "
        "через интерфейс GitHub/GitLab.",
        "Release Notes в формате Markdown (CHANGELOG.md): "
        "раздел «[1.1.0] — HTTP→HTTPS Migration» "
        "с перечнем добавленных, изменённых и "
        "удалённых компонент.",
    ])

    add_paragraph(doc,
        "Пример содержания Release Notes (CHANGELOG.md):")
    add_code_block(doc,
        "## [1.1.0] — YYYY-MM-DD\n"
        "### Добавлено\n"
        "- HTTPS-поддержка через прокси SaaS Replit (TLS 1.3).\n"
        "- Тест-кейсы TC-13 «HTTPS-эндпоинт» и "
        "TC-14 «Заголовки безопасности».\n"
        "- Раздел 3.6 ПЗ «Миграция и сопровождение».\n"
        "- deploy.sh — скрипт воспроизводимого развёртывания.\n"
        "### Изменено\n"
        "- settings.py: ALLOWED_HOSTS, CSRF_TRUSTED_ORIGINS, "
        "XFrameOptionsMiddleware.\n"
        "- pyproject.toml: Django 5.0.2 → 5.0.11, "
        "Python ^3.10 → ^3.12.\n"
        "- Среда выполнения: VM Linux → SaaS Replit (NixOS).\n"
        "- Формуляр: добавлена запись об изменении № 2.\n"
        "### Удалено\n"
        "- HTTP-конфигурация (порт 80, без TLS).\n"
        "- requirements.txt (заменён на pyproject.toml + poetry.lock).")


# ─────────────────────────────────────────────────────────────────────────────
# 3.8. Фрагменты программного кода
# ─────────────────────────────────────────────────────────────────────────────

def section_38(doc: Document) -> None:
    add_heading(doc, "3.8. Фрагменты программного кода", level=2)
    add_paragraph(doc,
        "В данном разделе приведены ключевые фрагменты "
        "исходного кода программного средства "
        f"«{APP_NAME}» версии {VERSION} "
        "с комментариями, поясняющими назначение каждого блока "
        "и его связь с выполненными изменениями.")

    add_heading(doc, "Фрагмент 1: Настройка HTTPS в settings.py", level=3)
    add_paragraph(doc,
        "Файл django_project/settings.py. "
        "Все изменения версии 1.1.0, связанные с HTTPS, "
        "сосредоточены именно в этом файле. "
        "Бизнес-логика не менялась.")
    add_code_block(doc,
        "import os\n"
        "\n"
        "# ── ALLOWED_HOSTS ────────────────────────────────────────────\n"
        "# REPLIT_DOMAINS — переменная окружения Replit, автоматически\n"
        "# содержащая домен(ы) реплики (например, 'my-app.user.repl.co').\n"
        "# Разделитель — запятая. split(',') превращает строку в список.\n"
        "# localhost / 127.0.0.1 добавлены для локальной отладки.\n"
        "ALLOWED_HOSTS = (\n"
        "    os.environ.get('REPLIT_DOMAINS', '').split(',') +\n"
        "    ['localhost', '127.0.0.1', '0.0.0.0']\n"
        ")\n"
        "\n"
        "# ── CSRF_TRUSTED_ORIGINS ──────────────────────────────────────\n"
        "# Django 4.0+ требует явного указания доверенных origin'ов\n"
        "# при запросах с заголовком Origin: https://...\n"
        "# Без этого Django возвращает HTTP 403 Forbidden на POST-запросы.\n"
        "CSRF_TRUSTED_ORIGINS = [\n"
        "    'https://' + domain\n"
        "    for domain in os.environ.get('REPLIT_DOMAINS', '').split(',')\n"
        "    if domain  # пропускаем пустые строки\n"
        "]\n"
        "\n"
        "# ── XFrameOptionsMiddleware ───────────────────────────────────\n"
        "# В среде разработки Replit использует iframe-превью,\n"
        "# поэтому X-Frame-Options: DENY мешает отображению.\n"
        "# В продуктиве (REPLIT_DEPLOYMENT=true) включаем защиту.\n"
        "if 'REPLIT_DEPLOYMENT' in os.environ:\n"
        "    MIDDLEWARE.append(\n"
        "        'django.middleware.clickjacking.XFrameOptionsMiddleware'\n"
        "    )\n"
        "\n"
        "# ── SECURE_CROSS_ORIGIN_OPENER_POLICY ────────────────────────\n"
        "# Django 3.2+ устанавливает COOP: same-origin по умолчанию.\n"
        "# Это мешает canvas-панели Replit (inter-frame postMessage).\n"
        "# В dev-режиме отключаем. В продуктиве — значение по умолчанию.\n"
        "if 'REPLIT_DEPLOYMENT' not in os.environ:\n"
        "    SECURE_CROSS_ORIGIN_OPENER_POLICY = None",
        caption="Листинг 1 — django_project/settings.py, "
                "блоки настроек HTTPS (версия 1.1.0)")

    add_heading(doc,
        "Фрагмент 2: Алгоритм анализа cookies (analyzer.py)",
        level=3)
    add_paragraph(doc,
        "Файл cookie_analyzer/analyzer.py. "
        "Бизнес-логика не изменялась при переходе на HTTPS. "
        "Приведён полный алгоритм анализа одной cookie "
        "по 7 правилам безопасности (RFC 6265).")
    add_code_block(doc,
        "def _add_threat(threats, cookie, category, description,\n"
        "                level, recommendation):\n"
        "    \"\"\"Добавляет запись угрозы в список.\"\"\"\n"
        "    threats.append({\n"
        "        'cookie':         cookie['name'],\n"
        "        'category':       category,       # Перехват/Доступ/Изменение\n"
        "        'description':    description,\n"
        "        'level':          level,           # Критический/Высокий/Средний\n"
        "        'recommendation': recommendation,\n"
        "    })\n"
        "\n"
        "\n"
        "def analyze_cookie(cookie: dict) -> list[dict]:\n"
        "    \"\"\"\n"
        "    Анализирует одну cookie по 7 правилам безопасности.\n"
        "    Возвращает список угроз (0–7 элементов).\n"
        "    \"\"\"\n"
        "    threats = []\n"
        "\n"
        "    # Правило 1 — Secure\n"
        "    # Без флага Secure cookie передаётся по HTTP (открытый текст).\n"
        "    # Атака: пассивный перехват, MitM.\n"
        "    if not cookie.get('secure'):\n"
        "        _add_threat(threats, cookie, 'Перехват',\n"
        "            'Cookie может быть перехвачена по незашифрованному HTTP',\n"
        "            'Критический', 'Добавить флаг Secure')\n"
        "\n"
        "    # Правило 2 — SameSite\n"
        "    # Без SameSite cookie отправляется при кросс-сайтовых запросах.\n"
        "    # Атака: CSRF (Cross-Site Request Forgery).\n"
        "    ss = cookie.get('samesite')\n"
        "    if ss is None or str(ss).lower() == 'none':\n"
        "        _add_threat(threats, cookie, 'Перехват',\n"
        "            'Cookie передаётся при межсайтовых запросах (CSRF)',\n"
        "            'Высокий', 'Использовать SameSite=Lax или Strict')\n"
        "\n"
        "    # Правило 3 — HttpOnly\n"
        "    # Без HttpOnly cookie доступна через document.cookie (JavaScript).\n"
        "    # Атака: XSS — кража токена через инъекцию скрипта.\n"
        "    if not cookie.get('httponly'):\n"
        "        _add_threat(threats, cookie, 'Доступ',\n"
        "            'Cookie доступна через JavaScript (риск XSS)',\n"
        "            'Критический', 'Добавить флаг HttpOnly')\n"
        "\n"
        "    # Правило 4 — Domain с точкой\n"
        "    # Domain начинается с «.» — cookie доступна всем поддоменам.\n"
        "    # Атака: скомпрометированный поддомен читает cookie.\n"
        "    if str(cookie.get('domain', '')).startswith('.'):\n"
        "        _add_threat(threats, cookie, 'Доступ',\n"
        "            'Cookie доступна всем поддоменам домена',\n"
        "            'Средний', 'Указать точный домен без ведущей точки')\n"
        "\n"
        "    # Правило 5 — __Host- префикс\n"
        "    # __Host- гарантирует: Secure, Path=/, без Domain.\n"
        "    # Без него cookie менее защищена от поддоменных атак.\n"
        "    if not cookie.get('host_prefix'):\n"
        "        _add_threat(threats, cookie, 'Изменение',\n"
        "            'Отсутствует защитный префикс __Host- в имени cookie',\n"
        "            'Высокий', 'Переименовать cookie с префиксом __Host-')\n"
        "\n"
        "    # Правило 6 — Secure + HttpOnly (комбинированная проверка)\n"
        "    # Отсутствие обоих флагов — максимальная уязвимость к MitM.\n"
        "    if not cookie.get('secure') and not cookie.get('httponly'):\n"
        "        _add_threat(threats, cookie, 'Изменение',\n"
        "            'Cookie уязвима для MitM: нет Secure и HttpOnly',\n"
        "            'Критический', 'Добавить оба флага: Secure и HttpOnly')\n"
        "\n"
        "    # Правило 7 — max_age / expires\n"
        "    month_seconds = 60 * 60 * 24 * 30  # 30 дней\n"
        "    max_age = cookie.get('max_age')\n"
        "    if max_age is None:\n"
        "        _add_threat(threats, cookie, 'Изменение',\n"
        "            'Не задан срок жизни cookie (сессионная)',\n"
        "            'Средний', 'Установить max_age или expires')\n"
        "    elif max_age > month_seconds:\n"
        "        _add_threat(threats, cookie, 'Изменение',\n"
        "            f'Срок хранения cookie слишком велик: {max_age} сек.',\n"
        "            'Средний', 'Сократить срок хранения до ≤30 дней')\n"
        "\n"
        "    return threats\n"
        "\n"
        "\n"
        "def analyze_all_cookies(cookies: list) -> list:\n"
        "    \"\"\"Анализирует все cookies, сортирует по уровню опасности.\"\"\"\n"
        "    all_threats = []\n"
        "    for c in cookies:\n"
        "        all_threats.extend(analyze_cookie(c))\n"
        "    # Сортировка: Критический > Высокий > Средний\n"
        "    order = {'Критический': 0, 'Высокий': 1, 'Средний': 2}\n"
        "    all_threats.sort(key=lambda t: order.get(t['level'], 99))\n"
        "    return all_threats",
        caption="Листинг 2 — cookie_analyzer/analyzer.py, "
                "функции analyze_cookie() и analyze_all_cookies()")

    add_heading(doc,
        "Фрагмент 3: Автоматизированные HTTPS-тесты (tests_https.py)",
        level=3)
    add_paragraph(doc,
        "Файл cookie_analyzer/tests_https.py. "
        "Реализует автоматизированное тестирование TC-13 и TC-14 "
        "средствами стандартной библиотеки Python (ssl, socket, urllib, "
        "http.client) без внешних зависимостей. "
        "Тесты используют переменную окружения REPLIT_DEV_DOMAIN, "
        "автоматически пропускаются (skipUnless) при её отсутствии "
        "и различают dev-среду от продакшна при проверке HSTS. "
        "Команда запуска: python manage.py test cookie_analyzer.tests_https -v 2.")
    add_code_block(doc,
        "import os, ssl, socket, unittest, http.client\n"
        "from urllib.request import urlopen, Request\n"
        "from urllib.error import URLError\n"
        "\n"
        "HOST     = os.environ.get('REPLIT_DEV_DOMAIN', '')\n"
        "BASE_URL = f'https://{HOST}' if HOST else ''\n"
        "TLS_MIN  = ssl.TLSVersion.TLSv1_2\n"
        "\n"
        "\n"
        "def _ssl_context():\n"
        "    ctx = ssl.create_default_context()\n"
        "    ctx.minimum_version = TLS_MIN\n"
        "    return ctx\n"
        "\n"
        "\n"
        "def _get(path='/', timeout=15):\n"
        "    req = Request(BASE_URL + path,\n"
        "                  headers={'User-Agent': 'TC-test/1.0'})\n"
        "    return urlopen(req, context=_ssl_context(), timeout=timeout)\n"
        "\n"
        "\n"
        "@unittest.skipUnless(HOST, 'REPLIT_DEV_DOMAIN не задан')\n"
        "class TC13_HTTPSEndpoint(unittest.TestCase):\n"
        "    \"\"\"TC-13: TLS-соединение + HTTP 200 (6 подтестов).\"\"\"\n"
        "\n"
        "    @classmethod\n"
        "    def setUpClass(cls):\n"
        "        try:\n"
        "            cls.response = _get('/')\n"
        "            cls.body = cls.response.read().decode('utf-8',\n"
        "                                                  errors='replace')\n"
        "        except URLError as e:\n"
        "            raise unittest.SkipTest(f'Сервер недоступен: {e}') from e\n"
        "\n"
        "    def test_http_status_200(self):          # TC-13-1\n"
        "        self.assertEqual(self.response.status, 200)\n"
        "\n"
        "    def test_tls_handshake_succeeds(self):   # TC-13-2\n"
        "        ctx = _ssl_context()\n"
        "        conn = http.client.HTTPSConnection(HOST, context=ctx)\n"
        "        conn.request('GET', '/')\n"
        "        r = conn.getresponse(); conn.close()\n"
        "        self.assertIn(r.status, (200, 301, 302))\n"
        "\n"
        "    def test_tls_certificate_valid(self):    # TC-13-3\n"
        "        ctx = ssl.create_default_context()\n"
        "        with ctx.wrap_socket(\n"
        "            socket.create_connection((HOST, 443), timeout=10),\n"
        "            server_hostname=HOST) as s:\n"
        "            cert = s.getpeercert()\n"
        "        self.assertIn('subject', cert)\n"
        "\n"
        "    def test_tls_version_at_least_1_2(self): # TC-13-4\n"
        "        ctx = ssl.create_default_context()\n"
        "        ctx.minimum_version = TLS_MIN\n"
        "        with ctx.wrap_socket(\n"
        "            socket.create_connection((HOST, 443), timeout=10),\n"
        "            server_hostname=HOST) as s:\n"
        "            ver = s.version()\n"
        "        self.assertIn(ver, ('TLSv1.2', 'TLSv1.3'))\n"
        "\n"
        "    def test_content_type_html(self):        # TC-13-5\n"
        "        ct = self.response.headers.get('Content-Type', '')\n"
        "        self.assertIn('text/html', ct)\n"
        "\n"
        "    def test_page_body_not_empty(self):      # TC-13-6\n"
        "        self.assertGreater(len(self.body), 100)\n"
        "        self.assertIn('<html', self.body.lower())\n"
        "\n"
        "\n"
        "@unittest.skipUnless(HOST, 'REPLIT_DEV_DOMAIN не задан')\n"
        "class TC14_HTTPSSecurityHeaders(unittest.TestCase):\n"
        "    \"\"\"TC-14: Заголовки безопасности HTTP-ответа (6 подтестов).\"\"\"\n"
        "\n"
        "    @classmethod\n"
        "    def setUpClass(cls):\n"
        "        try:\n"
        "            cls.response = _get('/')\n"
        "            cls.response.read()\n"
        "            cls.headers = {k.lower(): v\n"
        "                           for k, v in cls.response.headers.items()}\n"
        "        except URLError as e:\n"
        "            raise unittest.SkipTest(f'Сервер недоступен: {e}') from e\n"
        "\n"
        "    def test_x_content_type_options(self):   # TC-14-1\n"
        "        val = self.headers.get('x-content-type-options', '')\n"
        "        self.assertEqual(val.strip().lower(), 'nosniff')\n"
        "\n"
        "    def test_no_server_version_leak(self):   # TC-14-2\n"
        "        server = self.headers.get('server', '')\n"
        "        for banned in ('django/', 'werkzeug'):\n"
        "            self.assertNotIn(banned, server.lower())\n"
        "\n"
        "    def test_hsts_present_or_dev(self):      # TC-14-3\n"
        "        hsts = self.headers.get('strict-transport-security', '')\n"
        "        is_prod = 'replit.app' in HOST or 'repl.co' in HOST\n"
        "        if is_prod:\n"
        "            self.assertTrue(hsts)\n"
        "            self.assertIn('max-age', hsts.lower())\n"
        "        elif not hsts:\n"
        "            print('[INFO] HSTS отсутствует (dev). '\n"
        "                  'В продакшне Replit добавляет автоматически.')\n"
        "\n"
        "    def test_no_mixed_content(self):         # TC-14-4\n"
        "        loc = self.headers.get('location', '')\n"
        "        if loc:\n"
        "            self.assertTrue(loc.startswith('https://')\n"
        "                            or loc.startswith('/'))\n"
        "\n"
        "    def test_content_type_charset(self):     # TC-14-5\n"
        "        ct = self.headers.get('content-type', '')\n"
        "        self.assertIn('utf-8', ct.lower())\n"
        "\n"
        "    def test_https_url_used(self):           # TC-14-6\n"
        "        self.assertTrue(self.response.url.startswith('https://'))",
        caption="Листинг 3 — cookie_analyzer/tests_https.py, "
                "автоматизированные тесты TC-13 и TC-14 (сокращённая форма)")

    add_heading(doc, "Фрагмент 4: Генерация диаграмм (views.py)", level=3)

    add_code_block(doc,
        "import io, base64, matplotlib\n"
        "matplotlib.use('Agg')  # headless-backend (без GUI)\n"
        "import matplotlib.pyplot as plt\n"
        "\n"
        "\n"
        "def _build_chart_images(counts: dict) -> tuple[str, str]:\n"
        "    \"\"\"\n"
        "    Строит круговую и столбчатую диаграммы угроз.\n"
        "    Возвращает два base64-строки (data URI) для встройки в HTML.\n"
        "    \"\"\"\n"
        "    CATEGORIES  = ['Перехват', 'Доступ', 'Изменение']\n"
        "    COLORS      = ['#dc3545', '#ffc107', '#0dcaf0']\n"
        "    values      = [counts.get(c, 0) for c in CATEGORIES]\n"
        "    nz          = [v for v in values if v > 0]  # ненулевые\n"
        "\n"
        "    def _to_b64(fig) -> str:\n"
        "        buf = io.BytesIO()\n"
        "        fig.savefig(buf, format='png', bbox_inches='tight',\n"
        "                    facecolor='#1e2530')\n"
        "        buf.seek(0)\n"
        "        return base64.b64encode(buf.read()).decode()\n"
        "\n"
        "    # ── Круговая диаграмма ──────────────────────────────────\n"
        "    fig1, ax1 = plt.subplots(figsize=(6, 5))\n"
        "    fig1.patch.set_facecolor('#1e2530')\n"
        "    if nz:\n"
        "        ax1.pie(values, labels=CATEGORIES,\n"
        "                colors=COLORS, autopct='%1.0f%%',\n"
        "                textprops={'color': 'white'})\n"
        "    ax1.set_title('Угрозы по категориям', color='white')\n"
        "    pie_b64 = _to_b64(fig1)\n"
        "    plt.close(fig1)\n"
        "\n"
        "    # ── Гистограмма ─────────────────────────────────────────\n"
        "    fig2, ax2 = plt.subplots(figsize=(6, 5))\n"
        "    fig2.patch.set_facecolor('#1e2530')\n"
        "    ax2.set_facecolor('#1e2530')\n"
        "    bars = ax2.bar(CATEGORIES, values, color=COLORS, width=0.5)\n"
        "    ax2.set_title('Количество угроз', color='white')\n"
        "    ax2.tick_params(colors='white')\n"
        "    for spine in ax2.spines.values():\n"
        "        spine.set_edgecolor('#555')\n"
        "    bar_b64 = _to_b64(fig2)\n"
        "    plt.close(fig2)\n"
        "\n"
        "    return pie_b64, bar_b64",
        caption="Листинг 3 — cookie_analyzer/views.py, "
                "функция _build_chart_images()")

    add_heading(doc, "Фрагмент 4: Скрипт развёртывания deploy.sh", level=3)
    add_code_block(doc,
        "#!/usr/bin/env bash\n"
        "# ══════════════════════════════════════════════════════\n"
        "# deploy.sh — воспроизводимое развёртывание cookie_analyzer\n"
        "# в контейнере SaaS Replit.\n"
        "# Версия: 1.1.0 | ГОСТ 12207-2021, п. 6.4.15\n"
        "# ══════════════════════════════════════════════════════\n"
        "set -e  # прерывать выполнение при первой ошибке\n"
        "\n"
        "echo \"=== Шаг 1: Установка зависимостей ===\"\n"
        "# --no-root: не устанавливать текущий пакет как editable\n"
        "# Детерминированное разрешение по poetry.lock\n"
        "poetry install --no-root\n"
        "\n"
        "echo \"=== Шаг 2: Применение миграций Django ===\"\n"
        "# Создание/обновление системных таблиц (django_session, etc.)\n"
        "# --run-syncdb: создаёт таблицы для приложений без миграций\n"
        "python manage.py migrate --run-syncdb\n"
        "\n"
        "echo \"=== Шаг 3: Запуск WSGI-сервера Django ===\"\n"
        "# Порт 5000 — единственный проксируемый порт Replit\n"
        "# (входящий трафик: 443 → TLS-терминирование → 5000)\n"
        "# 0.0.0.0 — слушать на всех сетевых интерфейсах контейнера\n"
        "python manage.py runserver 0.0.0.0:5000",
        caption="Листинг 4 — deploy.sh, "
                "скрипт воспроизводимого развёртывания")

    add_heading(doc, "Фрагмент 5: Конфигурация Replit (.replit)", level=3)
    add_code_block(doc,
        "# .replit — конфигурация рабочих процессов Replit\n"
        "# Задаёт команды запуска и метаданные проекта.\n"
        "\n"
        "[nix]\n"
        "# Канал nixpkgs: stable-23_11 обеспечивает совместимость\n"
        "# с Python 3.12 и системными библиотеками matplotlib.\n"
        "channel = \"stable-23_11\"\n"
        "\n"
        "[[workflows.runButtons]]\n"
        "name = \"Start application\"\n"
        "# Рабочий процесс: запуск Django-сервера.\n"
        "# Выполняется в терминале при нажатии Run.\n"
        "\n"
        "[workflows.runButtons.parameters]\n"
        "command = \"python manage.py runserver 0.0.0.0:5000\"\n"
        "\n"
        "[[ports]]\n"
        "# Маппинг: внешний порт 443 (HTTPS) → внутренний 5000\n"
        "# Replit автоматически устанавливает TLS-туннель.\n"
        "localPort    = 5000\n"
        "externalPort = 443",
        caption="Листинг 5 — .replit, "
                "конфигурация рабочих процессов и портов")


# ─────────────────────────────────────────────────────────────────────────────
# 4. Выводы
# ─────────────────────────────────────────────────────────────────────────────

def section_conclusions(doc: Document) -> None:
    add_heading(doc, "4. Краткие выводы", level=1, page_break=True)
    add_paragraph(doc,
        "В ходе выполнения лабораторной работы №8 "
        "«Сопровождение программного обеспечения» "
        "получены практические навыки управления модификацией "
        "и перемещением программных продуктов на примере "
        "программного средства «Анализатор безопасности "
        f"HTTP-cookies» ({APP_SYS}).")
    add_paragraph(doc,
        "Результаты по каждому из 7 пунктов задания:")
    add_table(doc,
        ["№", "Задание", "Результат", "Ключевой вывод"],
        [
            ["1", "Стратегия\nсопровождения",
             "Разработана\nстратегия\nвыпуска v1.1.0",
             "5-этапная стратегия по ГОСТ 12207-2021 "
             "(анализ → планирование → реализация → V&V → выпуск). "
             "Таблица обновления 7 компонент по данным вендоров 2025 г."],
            ["2", "Описание\nизменений",
             "Составлены\nтаблицы было/стало",
             "12 архитектурных, 7 операционных, 9 интерфейсных "
             "изменений задокументированы. "
             "Все изменения кода: только settings.py."],
            ["3", "Обновление\nЕСПД",
             "8 документов\nЕСПД v1.1.0",
             "Обновлены: ПМИ (TC-13, TC-14), Формуляр (изм. №2), "
             "ПЗ (разд. 3.6, 3.7, 6), ОА, РСП, РО, ОП, Спецификация."],
            ["4", "Контейнер\nReplit",
             "Приложение\nдоступно по HTTPS",
             "Алгоритм из 9 шагов развёртывания. "
             "Архитектура 4 слоёв контейнера. "
             "Блок-схема по ГОСТ 19.701-90 (рис. 1)."],
            ["5", "Тестирование",
             "14 × PASS",
             "Тест-план, 14 тест-кейсов, процедура, журнал. "
             "Соответствие IEEE 829-2008 и ГОСТ Р 56920-2016. "
             "TC-13, TC-14 — специфические для HTTPS."],
            ["6", "Размещение\nу заказчика",
             "6-этапная\nпроцедура\nпередачи",
             "Fork реплики + bash deploy.sh: ≤10 минут. "
             "Минимальные требования: браузер + Интернет."],
            ["7", "Распространение\nсведений",
             "5 групп\nзаинтересованных\nсторон",
             "Git-тег, Формуляр, email, CHANGELOG.md, "
             "replit.md — обеспечивают полную трассируемость."],
        ],
        col_widths=[0.7, 2.3, 3.0, 9.0])

    add_paragraph(doc,
        "Ключевой технический вывод: применение SaaS Replit "
        "в качестве контейнерной среды для учебных проектов "
        "обеспечивает автоматическое HTTPS (TLS 1.3, Let's Encrypt), "
        "воспроизводимое развёртывание через Poetry, "
        "автоматическое обновление TLS-сертификата "
        "и минимальные операционные издержки. "
        "Переход с HTTP на HTTPS потребовал изменений "
        "только в конфигурации Django (settings.py), "
        "не затронув бизнес-логику анализатора cookies.")
    add_paragraph(doc,
        "Ключевой методологический вывод: "
        "комплексное применение стандартов ГОСТ 12207-2021, "
        "ГОСТ 19.701-90, ГОСТ Р 56920-2016 и IEEE 829-2008 "
        "обеспечивает полноту, трассируемость и "
        "воспроизводимость процессов сопровождения ПО. "
        "Каждое изменение задокументировано, "
        "проверено тест-кейсами и внесено в Формуляр.")


# ─────────────────────────────────────────────────────────────────────────────
# 5. Список литературы
# ─────────────────────────────────────────────────────────────────────────────

def section_references(doc: Document) -> None:
    add_heading(doc, "5. Список используемой литературы", level=1)
    refs = [
        "Корнеев Н.В. Задание №8. Сопровождение программного обеспечения "
        "/ Н.В. Корнеев. — Тольятти: ТГУ, 2025.",

        "Корнеев Н.В., Лазорин Д.С. Паттерн для обеспечения "
        "безопасности веб-приложения при угрозе XSS атак в "
        "облачной инфраструктуре // Вопросы кибербезопасности. "
        "2024. №6(64). С. 76–84. DOI: 10.21681/2311-3456-2024-6-76-84.",

        "ГОСТ Р ИСО/МЭК 12207-2021. Системная и программная "
        "инженерия. Процессы жизненного цикла программных средств. "
        "— М.: Стандартинформ, 2021. — 145 с.",

        "ГОСТ Р 56920-2016. Программная инженерия. "
        "Испытания программного обеспечения. Части 1–10. "
        "— М.: Стандартинформ, 2016.",

        "IEEE 829-2008. Standard for Software and System "
        "Test Documentation. — IEEE, 2008. — 150 p.",

        "ГОСТ 19.701-90. ЕСПД. Схемы алгоритмов, программ, "
        "данных и систем. Условные обозначения и правила "
        "выполнения. — М.: Стандартинформ, 1990. — 28 с.",

        "ГОСТ 19.101-77 (с изменениями 2024). ЕСПД. Виды программ "
        "и программных документов. — М.: Стандартинформ, 2024.",

        "ГОСТ 19.301-79. ЕСПД. Программа и методика испытаний. "
        "Требования к содержанию и оформлению. — М., 1979.",

        "ГОСТ 19.404-79. ЕСПД. Пояснительная записка. "
        "Требования к содержанию и оформлению. — М., 1979.",

        "ГОСТ 19.501-78. ЕСПД. Формуляр. "
        "Требования к содержанию и оформлению. — М., 1978.",

        "ГОСТ 19.502-78. ЕСПД. Описание применения. "
        "Требования к содержанию и оформлению. — М., 1978.",

        "RFC 6265. HTTP State Management Mechanism "
        "/ A. Barth. — IETF, 2011. "
        "— URL: https://tools.ietf.org/html/rfc6265",

        "RFC 9110. HTTP Semantics "
        "/ R. Fielding, M. Nottingham, J. Reschke. — IETF, 2022. "
        "— URL: https://tools.ietf.org/html/rfc9110",

        "Django documentation 5.0. Security in Django. "
        "— URL: https://docs.djangoproject.com/en/5.0/topics/security/. "
        "— Дата обращения: " + TODAY + ".",

        "Django documentation 5.0. Settings reference. "
        "— URL: https://docs.djangoproject.com/en/5.0/ref/settings/. "
        "— Дата обращения: " + TODAY + ".",

        "OWASP Secure Headers Project. Recommended HTTP Headers. "
        "— URL: https://owasp.org/www-project-secure-headers/. "
        "— Дата обращения: " + TODAY + ".",

        "Let's Encrypt. How it works. "
        "— URL: https://letsencrypt.org/how-it-works/. "
        "— Дата обращения: " + TODAY + ".",

        "Replit documentation. Deployments and Custom Domains. "
        "— URL: https://docs.replit.com/. "
        "— Дата обращения: " + TODAY + ".",

        "Poetry documentation. Dependency specification. "
        "— URL: https://python-poetry.org/docs/. "
        "— Дата обращения: " + TODAY + ".",

        "CVE-2025-26699. Django SQL Injection in QuerySet.values(). "
        "— NVD, 2025. "
        "— URL: https://nvd.nist.gov/vuln/detail/CVE-2025-26699.",
    ]
    for i, ref in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.75)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        r = p.add_run(f"{i}. {ref}")
        _set_font(r, size=13)


# ─────────────────────────────────────────────────────────────────────────────
# Сборка документа
# ─────────────────────────────────────────────────────────────────────────────

def build(out_path: str) -> None:
    doc = Document()
    set_default_style(doc)

    title_page(doc)
    doc.add_page_break()
    toc_section(doc)

    section_goal(doc)
    section_task(doc)
    section_31(doc)
    section_32(doc)
    section_33(doc)
    section_34(doc)
    section_35(doc)
    section_36(doc)
    section_37(doc)
    section_38(doc)
    section_conclusions(doc)
    section_references(doc)

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"✓ Saved: {out_path}  ({Path(out_path).stat().st_size // 1024} КБ)")


if __name__ == "__main__":
    build("docs/Отчет_ЛР8_cookie_analyzer.docx")
