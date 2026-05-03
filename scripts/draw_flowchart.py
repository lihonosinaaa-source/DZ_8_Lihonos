"""
Блок-схема алгоритма контейнера cookie_analyzer v1.1.0
ГОСТ 19.701-90 — упрощённая, лаконичная версия.
"""
import math
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import Polygon
from matplotlib.path import Path as MPath
import numpy as np

C_TERM  = "#1B3A5C"
C_PROC  = "#1B6CA8"
C_DEC   = "#C0392B"
C_IO    = "#7D3C98"
C_CONN  = "#117A65"
C_STAT  = "#6E2F05"
C_WHITE = "#FFFFFF"
C_BG    = "#F4F6F7"
C_LINE  = "#2C3E50"
FONT    = "DejaVu Sans"

FW, FH = 12, 26
DPI    = 160

# ── примитивы ──────────────────────────────────────────────────────────────

def _text(ax, x, y, s, fs=9, color=C_WHITE, bold=False):
    ax.text(x, y, s, ha="center", va="center",
            color=color, fontsize=fs, fontfamily=FONT,
            fontweight="bold" if bold else "normal",
            linespacing=1.3, zorder=6)


def stadium(ax, cx, cy, w, h, label, color=C_TERM, fs=9):
    """Терминатор: стадион (прямоугольник с полукруглыми торцами)."""
    r = h / 2
    t1 = np.linspace(math.pi/2, -math.pi/2, 40)
    t2 = np.linspace(-math.pi/2, math.pi/2, 40)
    iw = max(w - 2*r, 0)
    rx = np.concatenate([cx + iw/2 + r*np.cos(t1),
                         cx - iw/2 + r*np.cos(t2)])
    ry = np.concatenate([cy + r*np.sin(t1), cy + r*np.sin(t2)])
    verts = list(zip(rx, ry)) + [(rx[0], ry[0])]
    codes = [MPath.MOVETO] + [MPath.LINETO]*(len(verts)-2) + [MPath.CLOSEPOLY]
    ax.add_patch(mpatches.PathPatch(
        MPath(verts, codes),
        facecolor=color, edgecolor=C_WHITE, linewidth=1.5, zorder=4))
    _text(ax, cx, cy, label, fs=fs, bold=True)


def rect(ax, cx, cy, w, h, label, color=C_PROC, fs=9):
    """Процесс: прямоугольник."""
    ax.add_patch(plt.Rectangle(
        (cx-w/2, cy-h/2), w, h,
        facecolor=color, edgecolor=C_WHITE, linewidth=1.2, zorder=4))
    _text(ax, cx, cy, label, fs=fs)


def predef(ax, cx, cy, w, h, label, color=C_STAT, fs=8.5):
    """Предопределённый процесс: прямоугольник с вертикальными чертами."""
    ax.add_patch(plt.Rectangle(
        (cx-w/2, cy-h/2), w, h,
        facecolor=color, edgecolor=C_WHITE, linewidth=1.2, zorder=4))
    for sx in [cx-w/2+0.25, cx+w/2-0.25]:
        ax.plot([sx, sx], [cy-h/2, cy+h/2],
                color=C_WHITE, lw=1.0, zorder=5)
    _text(ax, cx, cy, label, fs=fs)


def diamond(ax, cx, cy, w, h, label, color=C_DEC, fs=9):
    """Решение: ромб."""
    pts = [(cx, cy+h/2), (cx+w/2, cy), (cx, cy-h/2), (cx-w/2, cy)]
    ax.add_patch(Polygon(pts, closed=True,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.4, zorder=4))
    _text(ax, cx, cy, label, fs=fs, bold=True)


def parallelogram(ax, cx, cy, w, h, label, color=C_IO, fs=8.5):
    """Ввод/Вывод: параллелограмм."""
    d = 0.35*h
    pts = [(cx-w/2+d, cy+h/2), (cx+w/2+d, cy+h/2),
           (cx+w/2-d, cy-h/2), (cx-w/2-d, cy-h/2)]
    ax.add_patch(Polygon(pts, closed=True,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.2, zorder=4))
    _text(ax, cx, cy, label, fs=fs)


def circle(ax, cx, cy, r=0.28, color=C_CONN, label=""):
    ax.add_patch(plt.Circle((cx, cy), r,
                             facecolor=color, edgecolor=C_WHITE,
                             linewidth=1.2, zorder=4))
    if label:
        _text(ax, cx, cy, label, fs=7.5, bold=True)


def arr(ax, x0, y0, x1, y1):
    ax.annotate("", xy=(x1, y1), xytext=(x0, y0),
                arrowprops=dict(arrowstyle="-|>", color=C_LINE,
                                lw=1.3, mutation_scale=11), zorder=3)


def lbl(ax, x, y, s, ha="left", color="#C0392B"):
    ax.text(x, y, s, ha=ha, va="center",
            fontsize=8.2, color=color, fontfamily=FONT,
            fontweight="bold", zorder=6)


def polyline(ax, pts):
    for i in range(len(pts)-2):
        ax.plot([pts[i][0], pts[i+1][0]],
                [pts[i][1], pts[i+1][1]],
                color=C_LINE, lw=1.3, zorder=3)
    ax.annotate("", xy=pts[-1], xytext=pts[-2],
                arrowprops=dict(arrowstyle="-|>", color=C_LINE,
                                lw=1.3, mutation_scale=11), zorder=3)


# ══════════════════════════════════════════════════════════════════════════

def draw(out_path: str) -> None:
    fig, ax = plt.subplots(figsize=(FW, FH), dpi=DPI)
    fig.patch.set_facecolor(C_BG)
    ax.set_facecolor(C_BG)
    ax.set_xlim(0, FW)
    ax.set_ylim(0, FH)
    ax.set_aspect("equal")
    ax.axis("off")

    # геометрия
    CX = 6.0          # центральная ось
    W  = 5.2          # ширина блока процесса
    H  = 0.65         # высота блока
    DW = 4.8          # полуось ромба по X (полная ширина)
    DH = 1.1          # высота ромба
    RX = 10.5         # X правой ветки (StatReloader)

    # Y-координаты (сверху вниз)
    Y = {
        "start":    24.8,
        "nix":      23.6,
        "poetry":   22.7,
        "migrate":  21.8,
        "run":      20.9,
        "conn1":    20.1,   # соединитель — начало цикла
        "dec":      18.9,   # ромб
        "proxy":    17.6,
        "mw":       16.7,
        "route":    15.8,
        "analyze":  14.9,
        "count":    14.0,
        "charts":   13.1,
        "render":   12.2,
        "resp":     11.2,   # параллелограмм
        "conn2":    10.2,   # соединитель — конец цикла
        "end":      18.0,   # терминатор КОНЕЦ (левая ветка)
        "stat":     18.9,   # StatReloader (правая ветка)
    }

    # ── блоки ─────────────────────────────────────────────────────────
    stadium(ax, CX, Y["start"], 4.4, H, "НАЧАЛО")
    rect(ax, CX, Y["nix"],     W, H, "Nix: загрузка python, bash, git")
    rect(ax, CX, Y["poetry"],  W, H, "poetry install")
    rect(ax, CX, Y["migrate"], W, H, "manage.py migrate")
    rect(ax, CX, Y["run"],     W, H, "Запуск runserver 0.0.0.0:5000")
    circle(ax, CX, Y["conn1"], label="1")

    diamond(ax, CX, Y["dec"], DW, DH, "Тип события?")

    rect(ax, CX, Y["proxy"],   W, H, "Прокси: TLS → порт 5000")
    rect(ax, CX, Y["mw"],      W, H, "Middleware-цепочка")
    rect(ax, CX, Y["route"],   W, H, "Маршрутизация: /  →  views.index()")
    rect(ax, CX, Y["analyze"], W, H, "analyze_all_cookies()  →  16 угроз")
    rect(ax, CX, Y["count"],   W, H, "count_by_category()")
    rect(ax, CX, Y["charts"],  W, H, "_build_chart_images()  →  2×PNG")
    rect(ax, CX, Y["render"],  W, H, "render(index.html)")
    parallelogram(ax, CX, Y["resp"], W, H, "HTTP 200 OK  →  браузер")
    circle(ax, CX, Y["conn2"], label="1")

    # StatReloader — предопределённый процесс
    predef(ax, RX, Y["stat"], 3.8, H, "StatReloader:\nперезапуск Django")

    # КОНЕЦ
    stadium(ax, CX - DW/2 - 1.8, Y["end"], 3.2, H, "КОНЕЦ", color="#6C1E4F")

    # ── стрелки (главная ось) ──────────────────────────────────────────
    pairs = [
        ("start", "nix"),  ("nix", "poetry"), ("poetry", "migrate"),
        ("migrate", "run"), ("run", "conn1"),
    ]
    for a_key, b_key in pairs:
        arr(ax, CX, Y[a_key]-H/2, CX, Y[b_key]+H/2)
    # conn1 → ромб
    arr(ax, CX, Y["conn1"]-0.28, CX, Y["dec"]+DH/2)
    # ромб → proxy (вниз)
    arr(ax, CX, Y["dec"]-DH/2, CX, Y["proxy"]+H/2)

    chain = ["proxy","mw","route","analyze","count","charts","render"]
    for i in range(len(chain)-1):
        arr(ax, CX, Y[chain[i]]-H/2, CX, Y[chain[i+1]]+H/2)
    # render → resp
    arr(ax, CX, Y["render"]-H/2, CX, Y["resp"]+H/2)
    # resp → conn2
    arr(ax, CX, Y["resp"]-H/2, CX, Y["conn2"]+0.28)

    # conn2 → обратно к conn1 (линия вправо → вверх → соединитель)
    rx_loop = CX + W/2 + 0.6
    polyline(ax, [
        (CX,        Y["conn2"]),
        (rx_loop,   Y["conn2"]),
        (rx_loop,   Y["conn1"]),
        (CX+0.28,   Y["conn1"]),
    ])

    # ромб → StatReloader (вправо)
    arr(ax, CX+DW/2, Y["dec"], RX-3.8/2, Y["stat"])
    lbl(ax, CX+DW/2+0.1, Y["dec"]+0.18, "изм. файла")

    # StatReloader → возврат к conn1
    stat_top = Y["stat"] + H/2
    polyline(ax, [
        (RX,       stat_top),
        (RX,       Y["conn1"]),
        (CX+0.28,  Y["conn1"]),
    ])

    # ромб → КОНЕЦ (влево: SIGTERM)
    end_cx = CX - DW/2 - 1.8
    polyline(ax, [
        (CX-DW/2,  Y["dec"]),
        (end_cx,   Y["dec"]),
        (end_cx,   Y["end"]+H/2),
    ])
    lbl(ax, CX-DW/2-0.1, Y["dec"]+0.2, "SIGTERM", ha="right")

    # подписи ветвей ромба
    lbl(ax, CX-0.15, Y["dec"]-DH/2-0.25, "HTTPS-запрос", ha="center")

    # ── заголовок ─────────────────────────────────────────────────────
    ax.text(CX, 25.55, "Алгоритм работы контейнера cookie_analyzer v1.1.0",
            ha="center", va="center", fontsize=11, fontweight="bold",
            fontfamily=FONT, color="#1A1A2E", zorder=6)
    ax.text(CX, 25.2, "ГОСТ 19.701-90",
            ha="center", va="center", fontsize=9,
            fontfamily=FONT, color="#666", zorder=6)

    # ── легенда ───────────────────────────────────────────────────────
    LX, LY, LH = 0.3, 9.2, 0.55
    ax.text(LX, LY+0.4, "Обозначения (ГОСТ 19.701-90):",
            fontsize=8.5, fontweight="bold",
            fontfamily=FONT, color="#1A1A2E", zorder=6)
    leg = [
        (C_TERM,  "Терминатор (начало / конец)"),
        (C_PROC,  "Процесс"),
        (C_DEC,   "Решение / ветвление"),
        (C_IO,    "Ввод / вывод"),
        (C_CONN,  "Соединитель"),
        (C_STAT,  "Предопределённый процесс"),
    ]
    for i, (c, txt) in enumerate(leg):
        iy = LY - i*LH
        ax.add_patch(plt.Rectangle((LX, iy-0.18), 0.6, 0.36,
                                   facecolor=c, edgecolor=C_WHITE,
                                   linewidth=0.8, zorder=5))
        ax.text(LX+0.75, iy, txt, va="center",
                fontsize=8.5, fontfamily=FONT, color="#333", zorder=6)

    plt.tight_layout(pad=0.2)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor=C_BG)
    plt.close(fig)
    print(f"✓ {out_path}")


if __name__ == "__main__":
    draw("docs/flowchart_lr8.png")
