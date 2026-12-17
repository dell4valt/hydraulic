"""Отчёт о русловых деформациях на шаблоне гидравлического отчёта."""
from bisect import bisect_left
from io import BytesIO

import pandas as pd
from docx.oxml import OxmlElement
from docx.shared import Cm
from matplotlib.figure import Figure
from matplotlib.ticker import FormatStrFormatter
from report.core import Report

from hydraulic import config
from hydraulic.deformation_profile import bank_crests, profile_scour
from hydraulic.precision import display, fmt, station_label
from hydraulic.profile_data import make_morfostvor
from hydraulic.scour import CHANNEL_PROCESSES, VERTICAL_PROCESSES

METHODS = {
    "vsn": "ВСН 163-83",
    "mountain_1972": "Устойчивые аллювиальные русла горных рек, 1972 г.",
    "reach_minimum": "По минимуму дна на участке",
}


def number(value, kind="elevation"):
    return "—" if value is None else display(value, kind).replace(".", ",")


def raw(value):
    return "—" if value is None else f"{value:.10g}".replace(".", ",")


def table(report, title, columns, rows, widths):
    data = pd.DataFrame(list(rows), columns=columns)
    if data.empty:
        return
    result = report.insert_df_to_table(data, title, col_widths=widths)
    result.autofit = False
    for column, width in zip(result.columns, widths):
        column.width = Cm(width)
    result.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    report.doc.paragraphs[-2].paragraph_format.keep_with_next = True
    for row in result.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def parameters(report, title, rows):
    table(report, title, ("Параметр", "Значение", "Источник"), rows, (6, 4, 6))


def plot(report, title, series, *, relative=False, marks=()):
    fig = Figure(figsize=(8, 4.1), layout="constrained")
    ax = fig.subplots()
    for label, points, color, line in series:
        xs, ys = zip(*points)
        ax.plot(xs, ys, line, color=color, label=label, linewidth=1.6)
    for label, x, y in marks:
        ax.scatter(x, y, label=label, s=30, zorder=5)
    ax.set_xlabel("От оси совмещения, м" if relative else "Расстояние от начала створа, м")
    ax.set_ylabel(f"Отметка, м {config.ALTITUDE_SYSTEM}")
    ax.yaxis.set_major_formatter(FormatStrFormatter(fmt("elevation")))
    ax.grid(color="#dce1e6", linewidth=0.6)
    ax.set_axisbelow(True)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.18), ncols=2, fontsize=8, frameon=False)
    image = BytesIO()
    fig.savefig(image, format="png", dpi=220)
    fig.clear()
    image.seek(0)
    report.insert_picture(image, title=title if config.GRAPHICS_TITLES_TEXT else "", width=16)


def comparison(points, line):
    """На общей части двух ломаных максимум разности достигается в узле одной из них."""
    def nodes(path):
        result = {}
        for x, z in path:
            result.setdefault(x, []).append(z)
        return result, sorted(result)

    def values(x, lookup, xs):
        if x in lookup:
            return lookup[x]
        index = bisect_left(xs, x)
        if not 0 < index < len(xs):
            return []
        a, b = xs[index - 1], xs[index]
        # При вертикальном откосе сохраняем обе вершины с одинаковым пикетажем.
        za, zb = lookup[a][-1], lookup[b][0]
        return [za + (zb - za) * (x - a) / (b - a)]

    bed, bed_x = nodes(points)
    predicted, predicted_x = nodes(line)
    rows, differences = [], []
    for x in sorted(bed.keys() | predicted.keys()):
        ground = values(x, bed, bed_x)
        forecast = values(x, predicted, predicted_x)
        for i in range(max(len(ground), len(forecast))):
            z = ground[min(i, len(ground)-1)] if ground else None
            ppr = forecast[min(i, len(forecast)-1)] if forecast else None
            delta = None if z is None or ppr is None else z - ppr
            if delta is not None:
                differences.append((delta, x))
            node = "Обе линии" if x in bed and x in predicted else ("Съёмка" if x in bed else "ППР")
            rows.append((station_label(x), number(x, "station"), number(z), number(ppr), number(delta, "depth"), node))
    return rows, max(differences, default=(None, None), key=lambda pair: pair[0])


def alignment(report, profiles, p, d):
    seasonal = p["alignment_seasonal"]
    lines, rows = [], []
    for key, path in d["aligned"]:
        source = profiles[key]
        axis = source["points"][0][0] - path[0][0]
        rows.append((source["title"], number(axis, "station"), number(path[0][0], "station"),
                     number(path[-1][0], "station"), number(min(y for _, y in path))))
        lines.append((source["title"], path, None, "-"))
    table(report, "Совмещение поперечников", ("Створ", "Ось, м", "Начало, м", "Конец, м", "Дно min, м"),
          rows, (6, 2.5, 2.5, 2.5, 2.5))
    if "alignment_speed" in p and "alignment_years" in p:
        k, speed, years = p.get("alignment_reserve", 2), p["alignment_speed"], p["alignment_years"]
        report.add_paragraph(f"Длина участка совмещения по формуле (25) ВСН 163-83. "
                             f"L = k × v × T = {raw(k)} × {raw(speed)} м/год × {raw(years)} лет = "
                             f"{number(k * speed * years, 'width')} м.")
    envelope = d["envelope"]
    forecast = [(x, y - seasonal) for x, y in envelope]
    lines.append(("Нижняя огибающая", envelope, "#202735", "--"))
    if seasonal:
        lines.append(("Сезонное понижение", forecast, "#b52528", "-"))
    plot(report, "Совмещённые поперечники и нижняя огибающая", lines, relative=True)
    table(report, "Сезонная поправка к огибающей", ("От оси, м", "ПК проекта", "Огибающая, м", "Понижение, м", "Прогноз, м"),
          ((number(x, "station"), station_label(x + d["origin"]), number(y), number(seasonal, "depth"),
            number(y - seasonal)) for x, y in envelope), (3, 3.5, 3.5, 3, 3))


def mountain(report, p, d, bed):
    slope, armor = d["slope"], d["armor"]
    parameters(report, "Параметры устойчивого аллювиального русла", [
        ("Уклон, м/м", raw(slope), "Вручную" if "mountain_slope" in p else "Продольный профиль"),
        ("Мутность, г/м³", raw(p.get("mountain_turbidity")), "Исходные данные"),
        ("Диаметр отложений, мм", raw(p.get("mountain_deposits")), "Исходные данные"),
        ("Диаметр отмостки, мм", raw(armor), "Измерения" if "mountain_armor" in p else
         ("1,8 × диаметр отложений" if armor is not None else "Не задан")),
        ("Коэффициент K", raw(p.get("mountain_coefficient")), "Вручную" if "mountain_coefficient" in p else "Таблица 11"),
    ])
    report.add_paragraph("Средняя глубина H = K × (Q / √9,81)⁰·⁴ / I⁰·⁰³. Максимальная глубина Hмакс = 1,6 × H. "
                         "Прогнозная отметка равна отметке воды за вычетом Hмакс.")
    rows = []
    for i, (key, q, z, k, mean, maximum, forecast) in enumerate(d["scenarios"], 1):
        ratio = mean * 1000 / armor if armor else None
        rows.append((key.split(" · ")[0], number(q, "flow"), number(z), number(k, "coefficient"),
                     number(ratio, "coefficient"), number(mean, "depth"), number(maximum, "depth"),
                     number(forecast), number(max(0, bed - forecast), "depth")))
        if key == d["selected"]:
            chosen = (i, q, z, k, mean, maximum, forecast)
    table(report, "Расчётные случаи по суммарной кривой Q(H)",
          ("P", "Q, м³/с", "Уровень, м", "K", "H/d", "H, м", "Hмакс, м", "Дно, м", "Размыв, м"),
          rows, (1.4, 2, 2.1, 1.3, 1.6, 1.7, 1.9, 2, 2))
    i, q, z, k, mean, maximum, forecast = chosen
    reason = "по выбору пользователя" if p.get("mountain_scenario") == d["selected"] else "по минимуму прогнозной отметки"
    report.add_paragraph(f"Принят случай № {i} {reason}. H = {raw(k)} × ({raw(q)} / √9,81)⁰·⁴ / "
                         f"{raw(slope)}⁰·⁰³ = {number(mean, 'depth')} м. "
                         f"Z = {raw(z)} − {raw(maximum)} = {number(forecast)} м. "
                         f"С ограничением по существующему дну принято {number(d['base'])} м.")
    for case, reason in d.get("excluded", []):
        report.add_paragraph(f"Исключён случай {case}. {reason}")


def reach(report, profiles, p, d):
    table(report, "Промерные створы участка", ("Створ", "Минимум дна, м", "Урез у минимума, м", "Глубина max, м"),
          ((profiles[key]["title"], number(z), number(w), number(h, "depth"))
           for key, z, w, h in d.get("observations", [])), (6, 3, 4, 3))
    effective = d["effective"]
    rows = []
    for field, title in (("reach_bottom", "Минимум дна, м"), ("reach_water", "Урез у минимума, м"),
                         ("reach_depth", "Максимальная глубина, м")):
        if field in effective:
            origin = "Вручную" if field in p else profiles[d["automatic"][field][1]]["title"]
            rows.append((title, raw(effective[field]), origin))
    bottom = effective["reach_bottom"]
    depth = effective.get("reach_depth")
    if depth is None:
        depth = effective["reach_water"] - bottom
        rows.append(("Максимальная глубина, м", raw(depth), "Урез минус отметка дна"))
    k = p.get("reach_dune_coefficient", 0.13)
    z, height, delta, error = d["reach"]
    for field, title, value in (("reach_dune_coefficient", "Коэффициент высоты гряд", k),
                                ("reach_survey_error", "Погрешность промеров, м", error)):
        rows.append((title, raw(value), "Вручную" if field in p else "По умолчанию"))
    parameters(report, "Принятые параметры участка", rows)
    report.add_paragraph(f"Высота гряд h = {raw(k)} × {raw(depth)} = {number(height, 'depth')} м. "
                         f"Zппр = {raw(bottom)} − {raw(height)} − {raw(delta)} − {raw(error)} = {number(z)} м.")

def banks(report, points, crests, p, d, retreats):
    if not retreats:
        if "reach" in d and "reach_left_limit" not in p:
            report.add_paragraph("Горизонталь ППР принята между крайними пикетами съёмки.")
        if "base" in d:
            report.add_paragraph("ППР построен горизонтально в пределах съёмки. Отступление берегов не определялось.")
        return
    rows = []
    left, right = crests.values()
    width = points[right][0] - points[left][0]
    if "reach" in d:
        report.add_paragraph(f"Срок прогноза T = {raw(p['reach_years'])} лет. Отступление каждого берега равно v × T.")
    else:
        scheme = "9б, естественный упругий изгиб" if p.get("elastic_bend", True) else "9а, искусственное гнутьё"
        report.add_paragraph(f"Схема построения по ВСН 163-83, рис. {scheme}.")
        if d["reduced"] and p.get("channel_process") in VERTICAL_PROCESSES:
            report.add_paragraph(f"По формуле (26) отступление каждой бровки равно "
                                 f"max(20, ({raw(p['maximum_width'])} − {raw(width)}) / 2) = "
                                 f"{number(retreats[0], 'width')} м.")
    for side, field, index, shift, sign in zip(("Левый", "Правый"), ("left", "right"),
                                                (left, right), retreats, (-1, 1)):
        x, y = points[index]
        rows.append((side, station_label(x), number(y), raw(p.get(f"reach_{field}_rate")) if "reach" in d else "—",
                     number(shift, "width"), station_label(x + sign * shift)))
    table(report, "Прогноз отступления берегов",
          ("Берег", "ПК бровки", "Отметка, м", "Скорость, м/год", "Отступление, м", "ПК после смещения"),
          rows, (2, 3, 2.5, 2.5, 2.5, 3.5))
    report.add_paragraph(f"Ширина между бровками до смещения {number(width, 'width')} м, "
                         f"после смещения {number(width + sum(retreats), 'width')} м.")


def section(report, key, profiles, p, longitudinal, model=None):
    source = profiles[key]
    points = source["points"]
    method = p.get("vertical_method", "vsn")
    process = p.get("channel_process")
    bed = min(z for x, z in points)
    d = {}
    if model is None and method == "mountain_1972":
        if not p.get("scour_profile", {}).get(process) or process == "free_meandering" or p.get("reduced_survey"):
            model = make_morfostvor(source)
            model.calculate(levels_only=True)
    scour = profile_scour(key, model, p, profiles, longitudinal, details=d)
    if not scour.line:
        if "excluded" in d and not d.get("scenarios"):
            raise ValueError(d["excluded"][0][1])
        raise ValueError("Не удалось построить ППР. Проверьте параметры выбранного метода на странице «Деформации».")
    minimum = min(z for x, z in scour.line)
    rows, (delta, peak) = comparison(points, scour.line)
    crests = bank_crests(points, source.get("situation_borders", []), p)
    marks = [(f"{side} бровка", *points[index]) for side, index in crests.items() if index is not None]
    series = [("Линия земли", points, "#593622", "-"), ("Профиль возможного размыва", scour.line, "#c52c30", "--")]
    if "survey" in d:
        for field, label, color in (("survey", "Урез при съёмке", "#348da3"), ("water", "Уровень 5 %", "#2054ab")):
            series.append((label, [(points[0][0], d[field]), (points[-1][0], d[field])], color, ":"))
    if "dune" in d:
        index = d["vertical"]
        if index is None:
            index = next(i for i, point in enumerate(points) if point[1] == bed)
        x, z = points[index]
        marks.append(("Расчётная вертикаль", x, z))

    report.add_paragraph(source["title"], style="З-приложение-подзаголовок")
    report.add_paragraph(f"Минимальная отметка дна {number(bed)} м, профиля возможного размыва (ППР) "
                         f"{number(minimum)} м. Система высот — {config.ALTITUDE_SYSTEM}.")
    if delta is not None and delta > 0:
        report.add_paragraph(f"Наибольшее понижение дна {number(delta, 'depth')} м на ПК {station_label(peak)}.")
    plot(report, f"Прогноз деформаций русла. {source['title']}", series, marks=marks)
    mode = METHODS[method]
    if "manual" in d:
        mode = "Заданный профиль размыва"
    elif "aligned" in d and "base" not in d:
        mode = "Совмещение поперечников по ВСН 163-83"
    facts = [("Метод", mode, "Параметры деформаций"),
             ("Русловой процесс", CHANNEL_PROCESSES.get(process, "Не указан"), "Параметры деформаций"),
             ("Границы съёмки", f"{station_label(points[0][0])} – {station_label(points[-1][0])}", "Пикетаж створа")]
    if d["reduced"] and "reach" not in d:
        facts.append(("Объём изысканий", "Сокращённый", "ВСН 163-83, п. 9.9"))
    if "survey" in d:
        facts.extend([("Отметка уреза, м", number(d["survey"]), "Вручную" if "survey" in p else "Данные створа"),
                      ("Отметка воды 5 %, м", number(d["water"]), "Вручную" if "five_percent" in p else "Расчёт по расходу 5 %")])
    if "dune" in d:
        facts.extend([("Расчётная вертикаль", station_label(x), "Выбрана вручную" if d["vertical"] is not None else "Минимум дна"),
                      ("Дно на вертикали, м", number(z), "Промеры")])
    if method == "vsn" and "base" in d:
        facts.append(("До учёта гряд, м", number(d.get("unadjusted", d["base"])),
                      "Вручную" if "base" in p else "По совмещению"))
    for bank, crest in crests.items():
        if crest is not None:
            field = "left_crest" if bank == "Левая" else "right_crest"
            cx, cy = points[crest]
            facts.append((f"{bank} бровка", f"ПК {station_label(cx)}, {number(cy)} м",
                          "Вручную" if list(points[crest]) == p.get(field) else "Из створа"))
    parameters(report, "Исходные данные расчёта", facts)
    if "manual" in d:
        report.add_paragraph("Использована введённая линия с сопряжением с поверхностью земли.")
        table(report, "Заданные координаты до сопряжения", ("ПК", "Расстояние, м", "Отметка, м"),
              [(station_label(a), number(a, "station"), number(b)) for a, b in d["manual"]], (5, 5, 6))
    if "aligned" in d:
        alignment(report, profiles, p, d)
    if "dune" in d:
        report.add_paragraph(f"Глубина на вертикали при съёмке {number(d['survey']-z, 'depth')} м, "
                             f"при уровне 5 % — {number(d['water']-z, 'depth')} м.")
    if "survey" in d:
        correction = d["dune"] if "dune" in d else d["reach"][2]
        report.add_paragraph(f"Переформирование гряд по формуле (27) ВСН 163-83. "
                             f"Δг = 0,1 × 1,3 × ({raw(d['water'])} − {raw(d['survey'])}) = "
                             f"{number(correction, 'depth')} м.")
    if "dune" in d:
        report.add_paragraph(f"Zр = {raw(d['unadjusted'])} − {raw(d['dune'])} = {number(d['base'])} м.")
    elif method == "vsn" and "base" in d:
        report.add_paragraph("Дополнительная поправка на гряды не применялась.")
    if "reach" in d:
        reach(report, profiles, p, d)
        if "reach_left_limit" in p:
            report.add_paragraph(f"Горизонтальный участок задан от ПК {station_label(p['reach_left_limit'])} "
                                 f"до ПК {station_label(p['reach_right_limit'])}.")
        if "reach_left_angle" in p or "reach_right_angle" in p:
            report.add_paragraph(f"Углы откосов к горизонту, градусы. Левый — {raw(p.get('reach_left_angle'))}, "
                                 f"правый — {raw(p.get('reach_right_angle'))}.")
    if "scenarios" in d:
        mountain(report, p, d, bed)
    banks(report, points, crests, p, d, scour.retreats)
    table(report, "Координаты съёмки и профиля возможного размыва",
          ("ПК", "X, м", "Земля, м", "ППР, м", "ΔZ, м", "Узел линии"), rows, (3, 2.6, 2.5, 2.5, 2.3, 3.1))
    report.add_paragraph("ΔZ = Zземли − Zппр. Положительные значения означают понижение. "
                         "В узлах одной линии отметка второй определена линейной интерполяцией. "
                         "За пределами линии стоит прочерк. Расчёт выполнен до округления.")
    left, right = scour.retreats or (None, None)
    return (source["title"], number(bed), number(minimum), number(bed - minimum, "depth"),
            number(max(0, delta), "depth") if delta is not None else "—",
            number(left, "width"), number(right, "width"))


def generate_deformation_report(project_name, keys, profiles, deformations, longitudinal, *, calculated=None):
    report = Report()
    report.add_paragraph("Расчёт русловых деформаций", style="З-приложение-подзаголовок")
    report.add_paragraph(project_name)
    summary = []
    for key in keys:
        if summary:
            report.doc.add_page_break()
        try:
            model = calculated.get(key) if calculated else None
            summary.append(section(report, key, profiles, deformations.get(key, {}), longitudinal, model))
        except ValueError as exc:
            raise ValueError(f"Створ «{profiles[key]['title']}». {exc}") from exc
    if len(summary) > 1:
        report.doc.add_page_break()
        report.add_paragraph("Сводные результаты по створам", style="З-приложение-подзаголовок")
        table(report, "Вертикальные деформации и отступление берегов, м",
              ("Створ", "Дно min", "ППР min", "Разность минимумов", "Понижение max", "Левый берег", "Правый берег"),
              summary, (4, 2, 2, 2, 2, 2, 2))
        report.add_paragraph("Разность минимумов сравнивает самые низкие отметки двух линий. "
                             "Максимальное понижение определено на одной вертикали. "
                             "Прочерк в графе берега означает, что отступление не рассчитано.")
    stream = BytesIO()
    report.doc.save(stream)
    return stream.getvalue()
