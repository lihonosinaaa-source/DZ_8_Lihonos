"""
Рисует блок-схему алгоритма работы контейнера cookie_analyzer
по ГОСТ 19.701-90 с использованием matplotlib.
Формат: PNG 200 dpi, A3-пропорции (широкая).

ГОСТ 19.701-90 условные обозначения:
  - Терминатор    : скруглённый прямоугольник (начало / конец)
  - Процесс       : прямоугольник
  - Решение       : ромб
  - Ввод / вывод  : параллелограмм
  - Соединитель   : окружность (на больших схемах)
  - Комментарий   : прямая с разрывом
"""
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon
import numpy as np

# ── палитра ────────────────────────────────────────────────────────────────
C_TERM  = "#2E4057"   # тёмно-синий — терминаторы
C_PROC  = "#048A81"   # бирюзовый  — процессы
C_DEC   = "#E76F51"   # оранжевый  — решение
C_IO    = "#8338EC"   # фиолетовый — ввод/вывод
C_WAIT  = "#F4A261"   # янтарный   — ожидание/цикл
C_ARROW = "#333333"
C_TXT   = "white"
C_TXT_D = "white"
C_BG    = "#F8F9FA"

FONT = "DejaVu Sans"
FS   = 8.5   # основной размер шрифта

# ── размер полотна ─────────────────────────────────────────────────────────
FIG_W, FIG_H = 18, 28    # дюймы
DPI          = 160

# ── вспомогательные функции ────────────────────────────────────────────────

def _wrap(text: str, width: int = 26) -> str:
    """Простой перенос по словам."""
    words = text.split()
    lines, cur = [], ""
    for w in words:
        if len(cur) + len(w) + 1 <= width:
            cur = (cur + " " + w).strip()
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return "\n".join(lines)


def term(ax, x, y, w, h, label, color=C_TERM):
    """Терминатор (скруглённый прямоугольник)."""
    box = FancyBboxPatch(
        (x - w/2, y - h/2), w, h,
        boxstyle="round,pad=0.12",
        linewidth=1.5, edgecolor="white", facecolor=color,
        zorder=3)
    ax.add_patch(box)
    ax.text(x, y, label, ha="center", va="center",
            color=C_TXT, fontsize=FS, fontweight="bold",
            fontfamily=FONT, zorder=4, linespacing=1.35)


def proc(ax, x, y, w, h, label, color=C_PROC):
    """Процесс (прямоугольник)."""
    box = FancyBboxPatch(
        (x - w/2, y - h/2), w, h,
        boxstyle="square,pad=0.0",
        linewidth=1.2, edgecolor="#CCCCCC", facecolor=color,
        zorder=3)
    ax.add_patch(box)
    ax.text(x, y, label, ha="center", va="center",
            color=C_TXT, fontsize=FS,
            fontfamily=FONT, zorder=4, linespacing=1.35)


def dec(ax, x, y, w, h, label, color=C_DEC):
    """Решение (ромб)."""
    dx, dy = w/2, h/2
    pts = [(x, y+dy), (x+dx, y), (x, y-dy), (x-dx, y)]
    poly = Polygon(pts, closed=True,
                   linewidth=1.2, edgecolor="#CCCCCC", facecolor=color,
                   zorder=3)
    ax.add_patch(poly)
    ax.text(x, y, label, ha="center", va="center",
            color=C_TXT_D, fontsize=FS-0.5, fontweight="bold",
            fontfamily=FONT, zorder=4, linespacing=1.3)


def io_box(ax, x, y, w, h, label, color=C_IO):
    """Ввод/вывод (параллелограмм)."""
    sk = 0.18  # наклон
    dx = w/2; dy = h/2
    xs = [x-dx+sk*h, x+dx+sk*h, x+dx-sk*h, x-dx-sk*h]
    ys = [y+dy, y+dy, y-dy, y-dy]
    poly = Polygon(list(zip(xs, ys)), closed=True,
                   linewidth=1.2, edgecolor="#CCCCCC", facecolor=color,
                   zorder=3)
    ax.add_patch(poly)
    ax.text(x, y, label, ha="center", va="center",
            color=C_TXT, fontsize=FS,
            fontfamily=FONT, zorder=4, linespacing=1.35)


def arr(ax, x0, y0, x1, y1, label="", color=C_ARROW, lw=1.4):
    """Стрелка."""
    ax.annotate(
        "", xy=(x1, y1), xytext=(x0, y0),
        arrowprops=dict(
            arrowstyle="-|>",
            color=color, lw=lw,
            mutation_scale=12),
        zorder=2)
    if label:
        mx, my = (x0+x1)/2, (y0+y1)/2
        ax.text(mx+0.08, my, label, ha="left", va="center",
                fontsize=FS-1, color="#555555", fontfamily=FONT, zorder=5)


def line(ax, x0, y0, x1, y1, color=C_ARROW, lw=1.2, ls="-"):
    ax.plot([x0, x1], [y0, y1], color=color, lw=lw, ls=ls, zorder=2)


# ══════════════════════════════════════════════════════════════════════════
# Основной рисунок
# ══════════════════════════════════════════════════════════════════════════

def draw(out_path: str) -> None:
    fig, ax = plt.subplots(figsize=(FIG_W, FIG_H), dpi=DPI)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    ax.set_xlim(0, 18)
    ax.set_ylim(0, 28)
    ax.axis("off")

    # ── заголовок схемы ────────────────────────────────────────────────
    ax.text(9, 27.4,
            "СХЕМА АЛГОРИТМА РАБОТЫ КОНТЕЙНЕРА SaaS Replit",
            ha="center", va="center",
            fontsize=11, fontweight="bold", fontfamily=FONT, color="#1A1A2E")
    ax.text(9, 27.0,
            "Программное средство «Анализатор безопасности HTTP-cookies»  |  ГОСТ 19.701-90",
            ha="center", va="center",
            fontsize=8.5, fontfamily=FONT, color="#444444")

    # ── координаты главной колонки (x = 9) ────────────────────────────
    CX  = 9.0    # центр главной оси
    BW  = 5.2    # ширина блока «процесс»
    BH  = 0.58   # высота блока «процесс»
    DW  = 4.6    # ширина ромба (полудиагональ = DW/2)
    DH  = 0.9    # высота ромба (полудиагональ = DH/2)
    GAP = 1.0    # шаг между центрами блоков

    # ── вертикальные позиции (y) — сверху вниз ────────────────────────
    Y = {}
    Y["start"]      = 26.3
    Y["nix"]        = 25.3
    Y["poetry"]     = 24.4
    Y["migrate"]    = 23.5
    Y["runserver"]  = 22.6
    Y["wait_lbl"]   = 21.85
    Y["wait"]       = 21.1    # ромб «Ожидание события»
    Y["dec_type"]   = 19.8    # ромб «Тип события?»
    Y["proxy"]      = 18.65   # левая ветка: HTTP-запрос
    Y["mw"]         = 17.75
    Y["route"]      = 16.85
    Y["analyze"]    = 15.95
    Y["count"]      = 15.05
    Y["charts"]     = 14.15
    Y["render"]     = 13.25
    Y["response"]   = 12.2
    Y["back_arr"]   = 11.6    # точка возврата к ромбу wait
    Y["end"]        = 1.0

    # ── БЛОКИ ──────────────────────────────────────────────────────────

    # 1. Начало
    term(ax, CX, Y["start"], BW, BH,
         "НАЧАЛО\n(Инициализация контейнера)")

    # 2. Nix
    proc(ax, CX, Y["nix"], BW, BH+0.12,
         "Nix Store: загрузка python-3.12,\nbash, git, системных библиотек")

    # 3. Poetry
    proc(ax, CX, Y["poetry"], BW, BH+0.12,
         "poetry install --no-root\n(Django 5.0, matplotlib 3.10, …)")

    # 4. Migrate
    proc(ax, CX, Y["migrate"], BW, BH,
         "python manage.py migrate\n(создание системных таблиц Django)")

    # 5. Runserver
    proc(ax, CX, Y["runserver"], BW, BH+0.12,
         "Запуск StatReloader +\nrunserver 0.0.0.0:5000")

    # -- метка цикла
    ax.text(CX, Y["wait_lbl"], "◄ ЦИКЛ ОЖИДАНИЯ ►",
            ha="center", va="center",
            fontsize=8, color=C_WAIT, fontweight="bold", fontfamily=FONT)

    # 6. Ромб «Ожидание события»
    dec(ax, CX, Y["wait"], DW+0.8, DH+0.3,
        "Ожидание\nвходящего события", color=C_WAIT)

    # 7. Ромб «Тип события?»
    dec(ax, CX, Y["dec_type"], DW, DH+0.2, "Тип события?", color=C_DEC)

    # ── Левая ветка: HTTPS-запрос (x = 9) ────────────────────────────
    # 8. Прокси
    proc(ax, CX, Y["proxy"], BW, BH+0.12,
         "Прокси Replit:\nTLS-терминирование (443 → 5000)")

    # 9. Middleware
    proc(ax, CX, Y["mw"], BW, BH+0.24,
         "Middleware-цепочка Django:\nSecurity → Session → Common\n→ CSRF → Auth → Messages")

    # 10. Маршрутизация
    proc(ax, CX, Y["route"], BW, BH,
         "Маршрутизация:\n/  →  views.index(request)")

    # 11. Анализ
    proc(ax, CX, Y["analyze"], BW, BH+0.24,
         "analyze_all_cookies(COOKIES)\n4 cookies × 7 правил = 28 проверок\n→ threats[0..16]")

    # 12. Подсчёт категорий
    proc(ax, CX, Y["count"], BW, BH+0.12,
         "count_by_category(threats)\n→ {Перехват:4, Доступ:4, Изменение:8}")

    # 13. Диаграммы
    proc(ax, CX, Y["charts"], BW, BH+0.24,
         "_build_chart_images(counts)\nmatplotlib (Agg backend):\n2 × PNG → base64 URI")

    # 14. Render
    proc(ax, CX, Y["render"], BW, BH+0.12,
         "render(request, 'index.html', context)\nDjango-шаблонизатор → HTML (~70 КБ)")

    # 15. Ответ (ввод/вывод)
    io_box(ax, CX, Y["response"], BW, BH+0.12,
           "HTTP 200 OK → mTLS-туннель\n→ прокси → TLS → браузер клиента")

    # ── Правая ветка: Изменение файла ────────────────────────────────
    RX = 14.5    # x правой ветки
    RY_dec  = Y["dec_type"]
    RY_rel  = Y["dec_type"] - 0.8
    RY_proc = Y["dec_type"] - 1.65

    proc(ax, RX, RY_proc, 3.8, BH+0.12,
         "StatReloader:\nобнаружение изменения файла\n→ перезапуск Django-процесса",
         color="#6B4226")

    # ── Конец
    term(ax, CX, Y["end"], BW, BH,
         "КОНЕЦ (SIGTERM / остановка контейнера)", color="#7B2D8B")

    # ══════════════════════════════════════════════════════════════════
    # СТРЕЛКИ
    # ══════════════════════════════════════════════════════════════════

    # Начало → Nix
    arr(ax, CX, Y["start"]-BH/2, CX, Y["nix"]+BH/2+0.06)
    # Nix → Poetry
    arr(ax, CX, Y["nix"]-BH/2-0.06, CX, Y["poetry"]+BH/2+0.06)
    # Poetry → Migrate
    arr(ax, CX, Y["poetry"]-BH/2-0.06, CX, Y["migrate"]+BH/2)
    # Migrate → Runserver
    arr(ax, CX, Y["migrate"]-BH/2, CX, Y["runserver"]+BH/2+0.06)
    # Runserver → wait_lbl
    arr(ax, CX, Y["runserver"]-BH/2-0.06, CX, Y["wait_lbl"]+0.12)
    # wait_lbl → wait (ромб)
    arr(ax, CX, Y["wait_lbl"]-0.12, CX, Y["wait"]+DH/2+0.15)
    # wait → dec_type
    arr(ax, CX, Y["wait"]-DH/2-0.15, CX, Y["dec_type"]+DH/2+0.1)

    # dec_type → proxy (HTTPS-запрос, вниз по центру)
    arr(ax, CX, Y["dec_type"]-DH/2-0.1, CX, Y["proxy"]+BH/2+0.06,
        label="HTTPS-запрос")
    # proxy → mw
    arr(ax, CX, Y["proxy"]-BH/2-0.06, CX, Y["mw"]+BH/2+0.12)
    # mw → route
    arr(ax, CX, Y["mw"]-BH/2-0.12, CX, Y["route"]+BH/2)
    # route → analyze
    arr(ax, CX, Y["route"]-BH/2, CX, Y["analyze"]+BH/2+0.12)
    # analyze → count
    arr(ax, CX, Y["analyze"]-BH/2-0.12, CX, Y["count"]+BH/2+0.06)
    # count → charts
    arr(ax, CX, Y["count"]-BH/2-0.06, CX, Y["charts"]+BH/2+0.12)
    # charts → render
    arr(ax, CX, Y["charts"]-BH/2-0.12, CX, Y["render"]+BH/2+0.06)
    # render → response
    arr(ax, CX, Y["render"]-BH/2-0.06, CX, Y["response"]+BH/2+0.06)

    # response → возврат к циклу (линия влево и вверх)
    line(ax, CX, Y["response"]-BH/2-0.06, CX, Y["back_arr"])
    line(ax, CX, Y["back_arr"], 2.8, Y["back_arr"])
    line(ax, 2.8, Y["back_arr"], 2.8, Y["wait"]+0.05)
    arr(ax, 2.8, Y["wait"]+0.05, CX-DW/2-0.4, Y["wait"],
        label="возврат в цикл")

    # dec_type → правая ветка (Изменение файла)
    arr(ax, CX+DW/2, Y["dec_type"], RX, RY_dec,
        label="изм. файла")
    # правая ветка → возврат (линия вниз и влево к wait)
    line(ax, RX, RY_proc-BH/2-0.06, RX, Y["wait"])
    arr(ax, RX, Y["wait"], CX+DW/2+0.4, Y["wait"],
        label="возврат в цикл")

    # wait → конец (SIGTERM — вниз влево)
    line(ax, CX-DW/2-0.4, Y["wait"], 2.0, Y["wait"])
    line(ax, 2.0, Y["wait"], 2.0, Y["end"])
    arr(ax, 2.0, Y["end"], CX-BW/2, Y["end"], label="SIGTERM")

    # ══════════════════════════════════════════════════════════════════
    # Легенда
    # ══════════════════════════════════════════════════════════════════
    lx, ly = 0.3, 5.5
    legend_items = [
        (C_TERM,  "Терминатор (начало / конец)"),
        (C_PROC,  "Процесс"),
        (C_DEC,   "Решение / ветвление"),
        (C_IO,    "Ввод / вывод"),
        (C_WAIT,  "Ожидание / цикл"),
        ("#6B4226", "Фоновый процесс (StatReloader)"),
    ]
    ax.text(lx, ly+0.55, "Условные обозначения (ГОСТ 19.701-90):",
            fontsize=8, fontweight="bold", fontfamily=FONT,
            color="#1A1A2E", va="center")
    for i, (c, lbl) in enumerate(legend_items):
        iy = ly - i*0.42
        box = FancyBboxPatch((lx, iy-0.15), 0.4, 0.3,
                              boxstyle="round,pad=0.04",
                              facecolor=c, edgecolor="white",
                              linewidth=0.8, zorder=5)
        ax.add_patch(box)
        ax.text(lx+0.52, iy, lbl,
                fontsize=8, fontfamily=FONT,
                color="#333333", va="center", zorder=5)

    # Штамп
    ax.text(0.3, 0.55,
            f"Обозначение: АБС.00001-01  |  Версия: 1.1.0  |  "
            f"ГОСТ 19.701-90  |  ЛР8 «Сопровождение ПО»",
            fontsize=7, fontfamily=FONT, color="#888888")

    plt.tight_layout(pad=0.3)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor=C_BG)
    plt.close(fig)
    print(f"✓ Flowchart saved: {out_path}")


if __name__ == "__main__":
    draw("docs/flowchart_lr8.png")
