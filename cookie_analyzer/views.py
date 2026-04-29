"""
Представления приложения cookie_analyzer (индивидуальная часть ЛР4).
Готовит данные анализа cookies и графики (круговая диаграмма и
гистограмма) и передаёт их в HTML-шаблон index.html.
"""
from __future__ import annotations
import base64
import io

import matplotlib
matplotlib.use("Agg")  # серверный backend без GUI
import matplotlib.pyplot as plt

from django.shortcuts import render

from .analyzer import COOKIES, analyze_all_cookies, count_by_category


# ФИО автора отображается в заголовке приложения.
# Для смены имени достаточно изменить значение этой константы.
AUTHOR_FULL_NAME = "Лихонос П. Ю."


def _build_chart_images(counts: dict[str, int]) -> tuple[str, str]:
    """Строит круговую диаграмму и гистограмму, возвращает их в base64."""
    # Жёстко фиксируем порядок категорий, чтобы на гистограмме
    # средний столбец всегда подписывался "Доступ".
    labels = ["Перехват", "Доступ", "Изменение"]
    values = [counts.get(label, 0) for label in labels]
    colors = ["#ff6b6b", "#ffd166", "#4dabf7"]

    # 1. Круговая диаграмма (доля каждой категории угроз)
    pie_buf = io.BytesIO()
    plt.figure(figsize=(6, 5))
    # Фильтруем нулевые значения, чтобы pie не падал
    nz = [(l, v, c) for l, v, c in zip(labels, values, colors) if v > 0]
    if nz:
        plt.pie([v for _, v, _ in nz],
                labels=[l for l, _, _ in nz],
                autopct="%1.1f%%",
                colors=[c for _, _, c in nz])
    plt.title("Круговая диаграмма угроз")
    plt.tight_layout()
    plt.savefig(pie_buf, format="png", dpi=120)
    plt.close()
    pie_b64 = base64.b64encode(pie_buf.getvalue()).decode("ascii")

    # 2. Гистограмма (абсолютное количество угроз каждого типа)
    bar_buf = io.BytesIO()
    plt.figure(figsize=(6, 5))
    plt.bar(labels, values, color=colors)
    plt.title("Гистограмма угроз")
    plt.xlabel("Категория угрозы")
    plt.ylabel("Количество")
    plt.tight_layout()
    plt.savefig(bar_buf, format="png", dpi=120)
    plt.close()
    bar_b64 = base64.b64encode(bar_buf.getvalue()).decode("ascii")

    return pie_b64, bar_b64


def index(request):
    """Главная страница: запускает анализ и рендерит шаблон index.html."""
    # Шаг 1: анализ всех cookies
    threats = analyze_all_cookies(COOKIES)
    # Шаг 2: подсчёт количества угроз по категориям
    counts = count_by_category(threats)
    # Шаг 3: построение графиков (PNG в base64 для встраивания в HTML)
    pie_b64, bar_b64 = _build_chart_images(counts)

    context = {
        "author": AUTHOR_FULL_NAME,
        "cookies": COOKIES,
        "threats": threats,
        "threats_total": len(threats),
        "counts": counts,
        "pie_b64": pie_b64,
        "bar_b64": bar_b64,
    }
    return render(request, "cookie_analyzer/index.html", context)
