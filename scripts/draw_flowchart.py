"""
Блок-схема алгоритма работы контейнера cookie_analyzer v1.1.0
ГОСТ 19.701-90: схемы алгоритмов, программ, данных и систем.

Символы ГОСТ 19.701-90:
  Терминатор    — «стадион» (прямоугольник с полукруглыми торцами)
  Процесс       — прямоугольник
  Решение       — ромб
  Ввод/Вывод    — параллелограмм
  Соединитель   — окружность
"""
import math
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Polygon, Arc, FancyArrowPatch
from matplotlib.path import Path as MPath
import numpy as np

# ── цвета ──────────────────────────────────────────────────────────────────
C_TERM   = "#1B3A5C"   # терминатор
C_PROC   = "#1B6CA8"   # процесс
C_DEC    = "#C0392B"   # решение
C_IO     = "#7D3C98"   # ввод/вывод
C_CONN   = "#117A65"   # соединитель
C_STAT   = "#784212"   # StatReloader (предопределённый процесс)
C_WHITE  = "#FFFFFF"
C_BG     = "#F4F6F7"
C_LINE   = "#2C3E50"
FONT     = "DejaVu Sans"

# ── полотно ────────────────────────────────────────────────────────────────
FW, FH = 16, 28
DPI     = 160


# ── примитивы ──────────────────────────────────────────────────────────────

def _txt(ax, x, y, s, fs=8.5, color=C_WHITE, bold=False, va="center"):
    ax.text(x, y, s, ha="center", va=va,
            color=color, fontsize=fs, fontfamily=FONT,
            fontweight="bold" if bold else "normal",
            linespacing=1.3, zorder=6)


def stadium(ax, cx, cy, w, h, label, color=C_TERM, fs=8.5):
    """
    Терминатор ГОСТ 19.701-90 — «стадион»:
    прямоугольник с полукруглыми торцами (r = h/2).
    """
    r = h / 2
    inner_w = w - 2 * r          # ширина центрального прямоугольника
    # Строим путь: два полукруга + два горизонтальных отрезка
    from matplotlib.patches import PathPatch
    t = np.linspace(math.pi / 2, -math.pi / 2, 40)   # правый торец
    t2 = np.linspace(-math.pi / 2, math.pi / 2, 40)  # левый торец
    rx = np.concatenate([
        cx + inner_w/2 + r * np.cos(t),
        cx - inner_w/2 + r * np.cos(t2),
    ])
    ry = np.concatenate([cy + r * np.sin(t), cy + r * np.sin(t2)])
    verts = list(zip(rx, ry))
    verts.append(verts[0])
    codes = [MPath.MOVETO] + [MPath.LINETO] * (len(verts) - 2) + [MPath.CLOSEPOLY]
    patch = mpatches.PathPatch(
        MPath(verts, codes),
        facecolor=color, edgecolor=C_WHITE, linewidth=1.5, zorder=4)
    ax.add_patch(patch)
    _txt(ax, cx, cy, label, fs=fs, bold=True)


def rect(ax, cx, cy, w, h, label, color=C_PROC, fs=8.3):
    """Процесс — прямоугольник."""
    box = plt.Rectangle((cx - w/2, cy - h/2), w, h,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.2, zorder=4)
    ax.add_patch(box)
    _txt(ax, cx, cy, label, fs=fs)


def predef_rect(ax, cx, cy, w, h, label, color=C_STAT, fs=8.3):
    """
    Предопределённый процесс ГОСТ 19.701-90 —
    прямоугольник с двумя вертикальными чертами по краям.
    """
    box = plt.Rectangle((cx - w/2, cy - h/2), w, h,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.2, zorder=4)
    ax.add_patch(box)
    stripe = 0.35
    for sx in [cx - w/2 + stripe, cx + w/2 - stripe]:
        ax.plot([sx, sx], [cy - h/2, cy + h/2],
                color=C_WHITE, lw=1.0, zorder=5)
    _txt(ax, cx, cy, label, fs=fs)


def diamond(ax, cx, cy, w, h, label, color=C_DEC, fs=8.2):
    """Решение — ромб."""
    pts = [(cx, cy + h/2), (cx + w/2, cy),
           (cx, cy - h/2), (cx - w/2, cy)]
    poly = Polygon(pts, closed=True,
                   facecolor=color, edgecolor=C_WHITE,
                   linewidth=1.4, zorder=4)
    ax.add_patch(poly)
    _txt(ax, cx, cy, label, fs=fs, bold=True)


def parallelogram(ax, cx, cy, w, h, label, color=C_IO, fs=8.3, skew=0.4):
    """Ввод/Вывод — параллелограмм."""
    d = skew * h
    pts = [(cx - w/2 + d, cy + h/2),
           (cx + w/2 + d, cy + h/2),
           (cx + w/2 - d, cy - h/2),
           (cx - w/2 - d, cy - h/2)]
    poly = Polygon(pts, closed=True,
                   facecolor=color, edgecolor=C_WHITE,
                   linewidth=1.2, zorder=4)
    ax.add_patch(poly)
    _txt(ax, cx, cy, label, fs=fs)


def connector(ax, cx, cy, r=0.28, color=C_CONN, label=""):
    """Соединитель — окружность."""
    circ = plt.Circle((cx, cy), r, facecolor=color,
                       edgecolor=C_WHITE, linewidth=1.2, zorder=4)
    ax.add_patch(circ)
    if label:
        _txt(ax, cx, cy, label, fs=7.5, bold=True)


def arrow(ax, x0, y0, x1, y1, label="", lpos="mid", loff=(0.15, 0)):
    """Прямая стрелка."""
    ax.annotate("", xy=(x1, y1), xytext=(x0, y0),
                arrowprops=dict(arrowstyle="-|>", color=C_LINE,
                                lw=1.3, mutation_scale=11), zorder=3)
    if label:
        if lpos == "mid":
            lx, ly = (x0+x1)/2 + loff[0], (y0+y1)/2 + loff[1]
        else:
            lx, ly = lpos
        ax.text(lx, ly, label, ha="left", va="center",
                fontsize=8, color="#444", fontfamily=FONT, zorder=6)


def polyline(ax, pts, end_arrow=True):
    """Ломаная линия (опционально со стрелкой в конце)."""
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    ax.plot(xs[:-1], ys[:-1], color=C_LINE, lw=1.3, zorder=3)
    if end_arrow:
        ax.annotate("", xy=pts[-1], xytext=pts[-2],
                    arrowprops=dict(arrowstyle="-|>", color=C_LINE,
                                    lw=1.3, mutation_scale=11), zorder=3)
    else:
        ax.plot([xs[-2], xs[-1]], [ys[-2], ys[-1]],
                color=C_LINE, lw=1.3, zorder=3)


# ══════════════════════════════════════════════════════════════════════════
def draw(out_path: str) -> None:

    fig, ax = plt.subplots(figsize=(FW, FH), dpi=DPI)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    ax.set_xlim(0, FW)
    ax.set_ylim(0, FH)
    ax.set_aspect("equal")
    ax.axis("off")

    # ── Размеры типовых блоков ────────────────────────────────────────
    CX   = 8.0    # центральная ось
    PW   = 6.0    # ширина блока «процесс»
    PH   = 0.70   # высота блока «процесс»
    DW   = 5.4    # диагональ ромба по горизонтали
    DH   = 1.20   # диагональ ромба по вертикали
    IW   = 5.6    # ширина параллелограмма
    IH   = 0.72
    STEP = 1.05   # шаг между центрами по Y

    # ── Координаты блоков (Y убывает сверху вниз) ─────────────────────
    # Инициализация
    Y_start   = 27.0
    Y_nix     = 25.8
    Y_poetry  = 24.7
    Y_migrate = 23.6
    Y_run     = 22.5

    # Соединитель — метка цикла
    Y_conn    = 21.55

    # Ромб «Тип события?»
    Y_dec     = 20.35

    # Ветка HTTPS (вниз по центру)
    Y_proxy   = 19.0
    Y_mw      = 17.9
    Y_route   = 16.8
    Y_analyze = 15.65
    Y_count   = 14.55
    Y_charts  = 13.45
    Y_render  = 12.35
    Y_resp    = 11.1   # параллелограмм
    Y_conn2   = 9.9    # нижний соединитель

    # Ветка SIGTERM (влево вниз)
    Y_end     = 8.9

    # Ветка StatReloader (вправо)
    RX        = 13.5
    RY        = 20.35   # на той же высоте, что ромб

    # ── БЛОКИ ─────────────────────────────────────────────────────────

    # 1. Начало
    stadium(ax, CX, Y_start, PW, PH, "НАЧАЛО  (инициализация контейнера)")

    # 2–5. Инициализация (прямоугольники)
    rect(ax, CX, Y_nix, PW, PH,
         "Nix: загрузка python-3.12, bash, git\nиз Nix Store (детерминированно)")
    rect(ax, CX, Y_poetry, PW, PH,
         "poetry install --no-root\n(Django 5.0, matplotlib 3.10, …)")
    rect(ax, CX, Y_migrate, PW, PH,
         "python manage.py migrate\n(создание системных таблиц SQLite)")
    rect(ax, CX, Y_run, PW, PH,
         "Запуск StatReloader\n+ runserver  0.0.0.0 : 5000")

    # Соединитель — начало цикла
    connector(ax, CX, Y_conn, label="1")
    ax.text(CX + 0.45, Y_conn, "начало цикла",
            ha="left", va="center", fontsize=7.5,
            color="#117A65", fontfamily=FONT, zorder=6)

    # 6. Ромб «Тип входящего события?»
    diamond(ax, CX, Y_dec, DW, DH, "Тип входящего события?")

    # Метки ветвей ромба
    ax.text(CX - 0.25, Y_dec - DH/2 - 0.12, "HTTPS-\nзапрос",
            ha="center", va="top", fontsize=8, color=C_DEC,
            fontfamily=FONT, fontweight="bold", zorder=6)
    ax.text(CX + DW/2 + 0.12, Y_dec + 0.15, "изм.\nфайла",
            ha="left", va="center", fontsize=8, color=C_DEC,
            fontfamily=FONT, fontweight="bold", zorder=6)
    ax.text(CX - DW/2 - 0.12, Y_dec + 0.15, "SIGTERM",
            ha="right", va="center", fontsize=8, color=C_DEC,
            fontfamily=FONT, fontweight="bold", zorder=6)

    # 7–13. Ветка HTTPS (центральная колонка)
    rect(ax, CX, Y_proxy, PW, PH,
         "Прокси Replit: TLS-терминирование\n(443 → туннель → 5000)")
    rect(ax, CX, Y_mw, PW, PH + 0.25,
         "Middleware-цепочка Django:\nSecurity → Session → Common\n→ CSRF → Auth → Messages")
    rect(ax, CX, Y_route, PW, PH,
         "Маршрутизация:\n/  →  views.index(request)")
    rect(ax, CX, Y_analyze, PW, PH + 0.25,
         "analyze_all_cookies(COOKIES)\n4 cookies × 7 правил → 28 проверок\n→ threats[0 … 15]  (16 угроз)")
    rect(ax, CX, Y_count, PW, PH,
         "count_by_category(threats)\n→ {Перехват: 4, Доступ: 4, Изменение: 8}")
    rect(ax, CX, Y_charts, PW, PH + 0.25,
         "_build_chart_images(counts)\nmatplotlib / Agg (headless):\nкруговая + гистограмма → base64")
    rect(ax, CX, Y_render, PW, PH,
         "render(request, 'index.html', context)\nDjango-шаблонизатор → HTML (~70 КБ)")

    # Ввод/Вывод — HTTP-ответ
    parallelogram(ax, CX, Y_resp, IW, IH,
                  "HTTP 200 OK  →  mTLS-туннель  →  прокси\n→  TLS-шифрование  →  браузер клиента")

    # Соединитель — конец цикла
    connector(ax, CX, Y_conn2, label="1")
    ax.text(CX + 0.45, Y_conn2, "возврат в цикл",
            ha="left", va="center", fontsize=7.5,
            color="#117A65", fontfamily=FONT, zorder=6)

    # Ветка StatReloader (правая сторона)
    predef_rect(ax, RX, RY, 4.2, PH + 0.25,
                "StatReloader:\nобнаружение изменения файла\n→ перезапуск Django-процесса")

    # Конец
    Y_end_box = Y_dec - DH/2 - 1.2
    stadium(ax, CX - DW/2 - 1.5, Y_end_box, 3.5, PH,
            "КОНЕЦ  (SIGTERM)", color="#6C1E4F")

    # ── СТРЕЛКИ ────────────────────────────────────────────────────────

    # Начало → Nix
    arrow(ax, CX, Y_start - PH/2, CX, Y_nix + PH/2)
    # Nix → Poetry
    arrow(ax, CX, Y_nix - PH/2, CX, Y_poetry + PH/2)
    # Poetry → Migrate
    arrow(ax, CX, Y_poetry - PH/2, CX, Y_migrate + PH/2)
    # Migrate → Run
    arrow(ax, CX, Y_migrate - PH/2, CX, Y_run + PH/2)
    # Run → Соединитель-цикл
    arrow(ax, CX, Y_run - PH/2, CX, Y_conn + 0.28)
    # Соединитель-цикл → Ромб
    arrow(ax, CX, Y_conn - 0.28, CX, Y_dec + DH/2)

    # Ромб → Proxy (HTTPS-запрос, вниз)
    arrow(ax, CX, Y_dec - DH/2, CX, Y_proxy + PH/2)
    # Proxy → MW
    arrow(ax, CX, Y_proxy - PH/2, CX, Y_mw + (PH+0.25)/2)
    # MW → Route
    arrow(ax, CX, Y_mw - (PH+0.25)/2, CX, Y_route + PH/2)
    # Route → Analyze
    arrow(ax, CX, Y_route - PH/2, CX, Y_analyze + (PH+0.25)/2)
    # Analyze → Count
    arrow(ax, CX, Y_analyze - (PH+0.25)/2, CX, Y_count + PH/2)
    # Count → Charts
    arrow(ax, CX, Y_count - PH/2, CX, Y_charts + (PH+0.25)/2)
    # Charts → Render
    arrow(ax, CX, Y_charts - (PH+0.25)/2, CX, Y_render + PH/2)
    # Render → Resp (параллелограмм)
    arrow(ax, CX, Y_render - PH/2, CX, Y_resp + IH/2)
    # Resp → Соединитель-конец-цикла
    arrow(ax, CX, Y_resp - IH/2, CX, Y_conn2 + 0.28)

    # Соединитель-конец-цикла → (линия вправо → вверх → к соединителю-начала)
    conn2_to_loop_x = CX + PW/2 + 0.8
    loop_up_x = CX + PW/2 + 0.8
    polyline(ax, [
        (CX, Y_conn2),
        (conn2_to_loop_x, Y_conn2),
        (loop_up_x, Y_conn + 0.02),
        (CX + 0.28, Y_conn + 0.02),
    ])

    # Ромб → StatReloader (ВПРАВО: изм. файла)
    arrow(ax, CX + DW/2, Y_dec, RX - 4.2/2, RY)
    # StatReloader → возврат к соединителю (вверх → влево)
    stat_top = RY + (PH + 0.25)/2
    polyline(ax, [
        (RX, stat_top),
        (RX, Y_conn + 0.02),
        (CX + 0.28, Y_conn + 0.02),
    ])

    # Ромб → КОНЕЦ (ВЛЕВО: SIGTERM)
    end_cx = CX - DW/2 - 1.5
    polyline(ax, [
        (CX - DW/2, Y_dec),
        (end_cx, Y_dec),
        (end_cx, Y_end_box + PH/2),
    ])

    # ── ЗАГОЛОВОК СХЕМЫ ───────────────────────────────────────────────
    ax.text(FW/2, 27.7,
            "СХЕМА АЛГОРИТМА РАБОТЫ КОНТЕЙНЕРА",
            ha="center", va="center", fontsize=12,
            fontweight="bold", fontfamily=FONT, color="#1A1A2E", zorder=6)
    ax.text(FW/2, 27.35,
            f"ПС «Анализатор безопасности HTTP-cookies»  |  v1.1.0  |  ГОСТ 19.701-90",
            ha="center", va="center", fontsize=9,
            fontfamily=FONT, color="#555", zorder=6)

    # ── ЛЕГЕНДА ───────────────────────────────────────────────────────
    LX = 0.35
    LY = 10.5
    ax.text(LX, LY + 0.5, "Условные обозначения (ГОСТ 19.701-90):",
            fontsize=8.5, fontweight="bold", fontfamily=FONT,
            color="#1A1A2E", zorder=6)
    items = [
        (C_TERM,  "стадион",     "Терминатор (начало / конец)"),
        (C_PROC,  "rect",        "Процесс"),
        (C_DEC,   "diamond",     "Решение / ветвление"),
        (C_IO,    "para",        "Ввод / вывод"),
        (C_CONN,  "circle",      "Соединитель"),
        (C_STAT,  "predef",      "Предопределённый процесс (StatReloader)"),
    ]
    for i, (c, shape, lbl) in enumerate(items):
        iy = LY - i * 0.58
        if shape == "circle":
            circ = plt.Circle((LX + 0.22, iy), 0.2,
                              facecolor=c, edgecolor=C_WHITE,
                              linewidth=0.8, zorder=5)
            ax.add_patch(circ)
        elif shape == "diamond":
            pts = [(LX+0.22, iy+0.22), (LX+0.5, iy),
                   (LX+0.22, iy-0.22), (LX-0.06, iy)]
            ax.add_patch(Polygon(pts, closed=True,
                                 facecolor=c, edgecolor=C_WHITE,
                                 linewidth=0.8, zorder=5))
        elif shape == "para":
            d = 0.1
            pts = [(LX-0.06+d, iy+0.2), (LX+0.5+d, iy+0.2),
                   (LX+0.5-d, iy-0.2), (LX-0.06-d, iy-0.2)]
            ax.add_patch(Polygon(pts, closed=True,
                                 facecolor=c, edgecolor=C_WHITE,
                                 linewidth=0.8, zorder=5))
        elif shape == "predef":
            ax.add_patch(plt.Rectangle((LX-0.06, iy-0.2), 0.56, 0.4,
                                       facecolor=c, edgecolor=C_WHITE,
                                       linewidth=0.8, zorder=5))
            for sx in [LX-0.06+0.1, LX+0.5-0.1]:
                ax.plot([sx, sx], [iy-0.2, iy+0.2],
                        color=C_WHITE, lw=0.7, zorder=6)
        else:  # rect / stादion — показываем маленький прямоугольник
            ax.add_patch(plt.Rectangle((LX-0.06, iy-0.2), 0.56, 0.4,
                                       facecolor=c, edgecolor=C_WHITE,
                                       linewidth=0.8, zorder=5))
        ax.text(LX + 0.7, iy, lbl, fontsize=8.5, va="center",
                fontfamily=FONT, color="#333", zorder=6)

    # ── ШТАМП ─────────────────────────────────────────────────────────
    stamp = [
        ("Обозначение", "АБС.00001-01"),
        ("Документ",    "Схема алгоритма"),
        ("Версия",      "1.1.0"),
        ("ГОСТ",        "19.701-90"),
        ("Лист",        "1"),
    ]
    sx0, sy0 = 0.3, 3.6
    bw, bh = 2.5, 0.45
    for i, (k, v) in enumerate(stamp):
        bx = sx0
        by = sy0 - i * bh
        ax.add_patch(plt.Rectangle((bx, by - bh), bw * 2, bh,
                                   facecolor="white", edgecolor="#AAAAAA",
                                   linewidth=0.6, zorder=5))
        ax.add_patch(plt.Rectangle((bx, by - bh), bw, bh,
                                   facecolor="#E8ECF0", edgecolor="#AAAAAA",
                                   linewidth=0.6, zorder=5))
        ax.text(bx + bw/2, by - bh/2, k,
                ha="center", va="center", fontsize=7.5,
                fontfamily=FONT, color="#555", zorder=6)
        ax.text(bx + bw + bw/2, by - bh/2, v,
                ha="center", va="center", fontsize=7.5,
                fontweight="bold", fontfamily=FONT, color="#1A1A2E", zorder=6)

    # ── НУМЕРАЦИЯ БЛОКОВ ──────────────────────────────────────────────
    num_items = [
        (CX + PW/2 + 0.12, Y_nix,     "1"),
        (CX + PW/2 + 0.12, Y_poetry,  "2"),
        (CX + PW/2 + 0.12, Y_migrate, "3"),
        (CX + PW/2 + 0.12, Y_run,     "4"),
        (CX + PW/2 + 0.12, Y_proxy,   "5"),
        (CX + PW/2 + 0.12, Y_mw,      "6"),
        (CX + PW/2 + 0.12, Y_route,   "7"),
        (CX + PW/2 + 0.12, Y_analyze, "8"),
        (CX + PW/2 + 0.12, Y_count,   "9"),
        (CX + PW/2 + 0.12, Y_charts,  "10"),
        (CX + PW/2 + 0.12, Y_render,  "11"),
        (CX + PW/2 + 0.12, Y_resp,    "12"),
    ]
    for nx, ny, n in num_items:
        ax.text(nx, ny, n, ha="left", va="center",
                fontsize=7.5, color="#888", fontfamily=FONT, zorder=6)

    plt.tight_layout(pad=0.2)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight",
                facecolor=C_BG)
    plt.close(fig)
    print(f"✓ Flowchart: {out_path}")


if __name__ == "__main__":
    draw("docs/flowchart_lr8.png")
