"""
Блок-схема алгоритма cookie_analyzer v1.1.0
ГОСТ 19.701-90 — без соединителей, петля возврата прямой линией.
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
C_STAT  = "#6E2F05"
C_WHITE = "#FFFFFF"
C_BG    = "#F4F6F7"
C_LINE  = "#2C3E50"
FONT    = "DejaVu Sans"

FW, FH = 13, 28
DPI    = 160


# ── примитивы ──────────────────────────────────────────────────────────────

def _text(ax, x, y, s, fs=9, color=C_WHITE, bold=False):
    ax.text(x, y, s, ha="center", va="center",
            color=color, fontsize=fs, fontfamily=FONT,
            fontweight="bold" if bold else "normal",
            linespacing=1.3, zorder=6)


def stadium(ax, cx, cy, w, h, label, color=C_TERM, fs=9):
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
    ax.add_patch(plt.Rectangle(
        (cx-w/2, cy-h/2), w, h,
        facecolor=color, edgecolor=C_WHITE, linewidth=1.2, zorder=4))
    _text(ax, cx, cy, label, fs=fs)


def predef(ax, cx, cy, w, h, label, color=C_STAT, fs=8.5):
    ax.add_patch(plt.Rectangle(
        (cx-w/2, cy-h/2), w, h,
        facecolor=color, edgecolor=C_WHITE, linewidth=1.2, zorder=4))
    for sx in [cx-w/2+0.22, cx+w/2-0.22]:
        ax.plot([sx, sx], [cy-h/2, cy+h/2],
                color=C_WHITE, lw=1.0, zorder=5)
    _text(ax, cx, cy, label, fs=fs)


def diamond(ax, cx, cy, w, h, label, color=C_DEC, fs=9):
    pts = [(cx, cy+h/2), (cx+w/2, cy), (cx, cy-h/2), (cx-w/2, cy)]
    ax.add_patch(Polygon(pts, closed=True,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.4, zorder=4))
    _text(ax, cx, cy, label, fs=fs, bold=True)


def parallelogram(ax, cx, cy, w, h, label, color=C_IO, fs=8.5):
    d = 0.32*h
    pts = [(cx-w/2+d, cy+h/2), (cx+w/2+d, cy+h/2),
           (cx+w/2-d, cy-h/2), (cx-w/2-d, cy-h/2)]
    ax.add_patch(Polygon(pts, closed=True,
                         facecolor=color, edgecolor=C_WHITE,
                         linewidth=1.2, zorder=4))
    _text(ax, cx, cy, label, fs=fs)


def arr(ax, x0, y0, x1, y1):
    ax.annotate("", xy=(x1, y1), xytext=(x0, y0),
                arrowprops=dict(arrowstyle="-|>", color=C_LINE,
                                lw=1.3, mutation_scale=11), zorder=3)


def lbl(ax, x, y, s, ha="left", color="#C0392B"):
    ax.text(x, y, s, ha=ha, va="center",
            fontsize=8.5, color=color, fontfamily=FONT,
            fontweight="bold", zorder=7)


def polyline(ax, pts):
    """Ломаная со стрелкой на последнем сегменте."""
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

    CX  = 6.5    # центральная ось
    W   = 5.2    # ширина прямоугольника
    H   = 0.65   # высота блока
    DW  = 4.8    # ширина ромба (полная)
    DH  = 1.1    # высота ромба
    RX  = 11.2   # X центра StatReloader (правая ветка)
    SW  = 3.6    # ширина StatReloader
    EW  = 3.0    # ширина терминатора КОНЕЦ

    # Y-координаты (убывают сверху вниз)
    Y_start   = 26.8
    Y_nix     = 25.7
    Y_poetry  = 24.8
    Y_migrate = 23.9
    Y_run     = 23.0
    Y_dec     = 21.6   # ромб
    Y_stat    = 21.6   # StatReloader (то же Y, правее)
    Y_end     = 21.6   # КОНЕЦ (то же Y, левее)
    Y_proxy   = 20.2
    Y_mw      = 19.3
    Y_route   = 18.4
    Y_analyze = 17.5
    Y_count   = 16.6
    Y_charts  = 15.7
    Y_render  = 14.8
    Y_resp    = 13.8   # параллелограмм (HTTP-ответ)

    # ── блоки ─────────────────────────────────────────────────────────
    stadium(ax, CX, Y_start,   4.4, H, "НАЧАЛО")
    rect(ax, CX, Y_nix,        W,  H, "Nix: python, bash, git")
    rect(ax, CX, Y_poetry,     W,  H, "poetry install")
    rect(ax, CX, Y_migrate,    W,  H, "manage.py migrate")
    rect(ax, CX, Y_run,        W,  H, "runserver 0.0.0.0:5000")

    diamond(ax, CX, Y_dec, DW, DH, "Тип события?")

    # правая ветка — StatReloader
    predef(ax, RX, Y_stat, SW, H, "StatReloader: перезапуск")

    # левая ветка — КОНЕЦ
    end_cx = CX - DW/2 - EW/2 - 0.4
    stadium(ax, end_cx, Y_end, EW, H, "КОНЕЦ", color="#6C1E4F")

    # центральная цепочка (HTTPS-запрос)
    rect(ax, CX, Y_proxy,   W, H, "Прокси: TLS → :5000")
    rect(ax, CX, Y_mw,      W, H, "Middleware")
    rect(ax, CX, Y_route,   W, H, "Маршрутизация → views.index()")
    rect(ax, CX, Y_analyze, W, H, "analyze_all_cookies()  16 угроз")
    rect(ax, CX, Y_count,   W, H, "count_by_category()")
    rect(ax, CX, Y_charts,  W, H, "_build_chart_images()  2×PNG")
    rect(ax, CX, Y_render,  W, H, "render(index.html)")
    parallelogram(ax, CX, Y_resp, W, H, "HTTP 200 → браузер")

    # ── стрелки главной оси ────────────────────────────────────────────
    for y0, y1 in [
        (Y_start-H/2,   Y_nix+H/2),
        (Y_nix-H/2,     Y_poetry+H/2),
        (Y_poetry-H/2,  Y_migrate+H/2),
        (Y_migrate-H/2, Y_run+H/2),
        (Y_run-H/2,     Y_dec+DH/2),
        (Y_dec-DH/2,    Y_proxy+H/2),
        (Y_proxy-H/2,   Y_mw+H/2),
        (Y_mw-H/2,      Y_route+H/2),
        (Y_route-H/2,   Y_analyze+H/2),
        (Y_analyze-H/2, Y_count+H/2),
        (Y_count-H/2,   Y_charts+H/2),
        (Y_charts-H/2,  Y_render+H/2),
        (Y_render-H/2,  Y_resp+H/2),
    ]:
        arr(ax, CX, y0, CX, y1)

    # ── ветвь «HTTPS-запрос» (метка вниз от ромба) ────────────────────
    lbl(ax, CX+0.12, Y_dec-DH/2-0.22, "HTTPS-запрос", ha="center")

    # ── ветвь «изм. файла» → StatReloader ─────────────────────────────
    arr(ax, CX+DW/2, Y_dec, RX-SW/2, Y_stat)
    lbl(ax, CX+DW/2+0.12, Y_dec+0.2, "изм. файла")

    # StatReloader → возврат: вверх выше run → влево → вниз к dec
    above_run = Y_run + H/2 + 0.35
    polyline(ax, [
        (RX,  Y_stat+H/2),
        (RX,  above_run),
        (CX,  above_run),
        (CX,  Y_dec+DH/2),
    ])

    # ── ветвь «SIGTERM» → КОНЕЦ ────────────────────────────────────────
    arr(ax, CX-DW/2, Y_dec, end_cx+EW/2, Y_end)
    lbl(ax, CX-DW/2-0.12, Y_dec+0.2, "SIGTERM", ha="right")

    # ── петля возврата: resp → dec (левая сторона) ────────────────────
    lx_loop = CX - W/2 - 0.7
    polyline(ax, [
        (CX,      Y_resp-H/2),
        (lx_loop, Y_resp-H/2),
        (lx_loop, Y_dec+DH/2),
        (CX,      Y_dec+DH/2),
    ])

    # ── заголовок ─────────────────────────────────────────────────────
    ax.text(CX, 27.55,
            "Алгоритм работы cookie_analyzer v1.1.0",
            ha="center", va="center", fontsize=12, fontweight="bold",
            fontfamily=FONT, color="#1A1A2E", zorder=6)
    ax.text(CX, 27.18, "ГОСТ 19.701-90",
            ha="center", va="center", fontsize=9,
            fontfamily=FONT, color="#666", zorder=6)

    # ── легенда ───────────────────────────────────────────────────────
    LX, LY, LH = 0.3, 11.0, 0.58
    ax.text(LX, LY+0.45, "Обозначения (ГОСТ 19.701-90):",
            fontsize=8.5, fontweight="bold",
            fontfamily=FONT, color="#1A1A2E", zorder=6)
    leg = [
        (C_TERM,  "Терминатор (начало / конец)"),
        (C_PROC,  "Процесс"),
        (C_DEC,   "Решение / ветвление"),
        (C_IO,    "Ввод / вывод"),
        (C_STAT,  "Предопределённый процесс"),
    ]
    for i, (c, txt) in enumerate(leg):
        iy = LY - i*LH
        ax.add_patch(plt.Rectangle((LX, iy-0.19), 0.6, 0.38,
                                   facecolor=c, edgecolor=C_WHITE,
                                   linewidth=0.8, zorder=5))
        ax.text(LX+0.78, iy, txt, va="center",
                fontsize=8.5, fontfamily=FONT, color="#333", zorder=6)

    plt.tight_layout(pad=0.2)
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor=C_BG)
    plt.close(fig)
    print(f"✓ {out_path}")


if __name__ == "__main__":
    draw("docs/flowchart_lr8.png")
