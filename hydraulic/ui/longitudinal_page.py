"""Построение продольного профиля по створам открытого проекта."""

from io import BytesIO
from math import isfinite, sqrt

import pandas as pd
import streamlit as st
from pathvalidate import sanitize_filename

from hydraulic.precision import fmt, spec
from hydraulic import config
from hydraulic.deformation_profile import profile_scour
from hydraulic.longitudinal import station_distance, water_surface_slopes
from hydraulic.longitudinal_graph import (
    WATER_SLOPE, LongitudinalStation, normalize_probability_label, longitudinal_level_colors,
    longitudinal_profile_figures, profile_line_levels,
)
from hydraulic.profile_data import make_morfostvor
from hydraulic.profile_validation import is_number
from hydraulic.ui import notifications as notify
from hydraulic.ui.page_layout import page_heading
from hydraulic.ui.project_ui import calculation_signature, profile_calculation_signature


BOTTOM = "Низшее дно"
WATERLINE = "Урез воды"
DESIGN = "РУВВ"
EROSION = "Предельный размыв"
TOP = "Верхняя граница сооружения"
DISTANCE = "Расстояние вдоль русла, м"
ORDER = "№ створа"
TITLE = "Створ"
_MAX_DRAWING_PIXELS = 32_000_000


def numeric_level(value):
    """Преобразует числовой урез, в том числе из старых файлов проекта."""
    try:
        level = float(str(value).strip().replace(",", "."))
    except ValueError:
        return None
    return level if isfinite(level) else None


def probability_label(value):
    label = str(value).strip()
    number = numeric_level(label.removesuffix("%"))
    return f"Обеспеченность {number:g}%" if number is not None else f"Обеспеченность «{label}»"


def source_levels(profile):
    water_elevation = make_morfostvor(profile).longitudinal_water_elevation
    levels = {
        BOTTOM: min(y for _, y in profile["points"]),
        WATERLINE: water_elevation,
        EROSION: profile["erosion_limit"],
        TOP: profile["top_limit"],
    }
    levels.update(profile_line_levels(profile))
    return levels


def probability_series(profile):
    occurrences = {}
    for probability, _ in profile["probability"]:
        label = probability_label(probability)
        occurrences[label] = occurrences.get(label, 0) + 1
        yield f"{label} ({occurrences[label]})" if occurrences[label] > 1 else label


def render_chart(table, levels, axis):
    data = table.melt(
        id_vars=[ORDER, TITLE, DISTANCE, WATER_SLOPE],
        value_vars=levels,
        var_name="Уровень",
        value_name="Отметка, м",
    ).sort_values(axis)
    # Null elevations start a new segment so a missing observation leaves a gap.
    data["Участок"] = (
        data["Отметка, м"].isna().groupby(data["Уровень"], sort=False).cumsum()
    )
    data = data.dropna(subset=["Отметка, м"])
    if data.empty:
        notify.info("Для выбранных уровней пока нет отметок.")
        return

    import altair as alt

    x = alt.X(field=axis, type="quantitative", scale=alt.Scale(zero=False))
    if axis == ORDER:
        x = x.axis(values=table[ORDER].tolist(), format="d")
    else:
        x = x.axis(format=spec("station"))
    chart = alt.Chart(data).mark_line(point=True).encode(
        x=x,
        y=alt.Y(field="Отметка, м", type="quantitative", scale=alt.Scale(zero=False)).axis(format=spec("elevation")),
        color=alt.Color(
            field="Уровень", type="nominal", sort=levels,
            scale=alt.Scale(domain=levels, range=longitudinal_level_colors(levels)),
        ),
        detail=alt.Detail(field="Участок", type="nominal"),
        order=alt.Order(field=axis, type="quantitative"),
        tooltip=[
            alt.Tooltip(field=TITLE, type="nominal"),
            alt.Tooltip(field=axis, type="quantitative", format="d" if axis == ORDER else spec("station")),
            alt.Tooltip(field="Уровень", type="nominal"),
            alt.Tooltip(field="Отметка, м", type="quantitative", format=spec("elevation")),
            alt.Tooltip(field=WATER_SLOPE, type="quantitative", format=spec("slope")),
        ],
    ).properties(height=420)
    st.altair_chart(chart, width="stretch")


def render_longitudinal_export(actions, table, levels, settings, axis, state, prefix, png_slot, parameters, progress):
    project_name = st.session_state["project_name"]
    signature = calculation_signature([project_name, levels, table.to_json(orient="split", double_precision=15), settings])
    has_elevations = bool(levels) and table[levels].notna().any().any()
    stations = [
        LongitudinalStation(
            int(row[ORDER]),
            None if pd.isna(row[DISTANCE]) else float(row[DISTANCE]),
            {level: float(row[level]) for level in levels},
            water_slope=None if pd.isna(row[WATER_SLOPE]) else float(row[WATER_SLOPE]),
        )
        for row in table.to_dict("records")
    ]

    def build_longitudinal(horizontal, _vertical):
        figure = longitudinal_profile_figures(stations, levels, horizontal_scale=horizontal)[0]
        return figure, figure.axes[0], None

    spans = None
    if has_elevations and axis == DISTANCE and len(stations) > 1:
        values = table[levels]
        spans = (table[DISTANCE].max() - table[DISTANCE].min(), values.max().max() - values.min().min() or 1)
    from hydraulic.ui.profile_export import render_export

    result = render_export(actions, "longitudinal", signature, "Продольный профиль", spans,
                           build_longitudinal, parameters=parameters, progress=progress)
    if not has_elevations:
        return result

    # PNG сохраняет исходную разбивку на листы и оформление графика Matplotlib.
    drawing = state.get("drawing")
    if not drawing or drawing[0] != signature:
        try:
            images = []
            for figure in longitudinal_profile_figures(stations, levels):
                image = BytesIO()
                width, height = figure.get_size_inches()
                dpi = min(config.FIG_DPI, int(sqrt(_MAX_DRAWING_PIXELS / (width * height))))
                figure.savefig(image, format="png", dpi=max(dpi, 1))
                images.append(image.getvalue())
                figure.clear()
            state["drawing"] = (signature, images, None)
        except Exception as exc:
            notify.warning(f"Не удалось подготовить PNG. {notify.reason(exc)}")
            return result
    _, images, document = state["drawing"]
    name = sanitize_filename(project_name) or "project"
    page = 1
    if len(images) > 1:
        page = parameters.selectbox("Лист PNG", range(1, len(images) + 1), key=f"{prefix}_drawing_page")
    image = images[page - 1]
    suffix = f"_{page}" if len(images) > 1 else ""
    png_slot.download_button(
        "Скачать PNG", image, file_name=f"{name}_продольный_профиль{suffix}.png",
        mime="image/png", on_click="ignore",
    )
    with st.expander("Просмотр PNG и отчёт Word"):
        if document is None and st.button("Создать отчёт Word"):
            from hydraulic.report import generate_longitudinal_report

            document = generate_longitudinal_report(project_name, images)
            state["drawing"] = (signature, images, document)
        if document is not None:
            st.download_button(
                "Скачать отчёт Word", document, file_name=f"{name}_продольный_профиль.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                on_click="ignore",
            )
        st.image(image, width="stretch")
    return result


def render_longitudinal(*, export=False, png_slot=None, actions=None, parameters=None, progress=None):
    def save_selection(widget_key, state_key):
        state[state_key] = st.session_state[widget_key]


    def save_longitudinal_inputs(widget_key, displayed_profiles):
        edited_rows = st.session_state[widget_key]["edited_rows"]
        for row, changes in edited_rows.items():
            profile_id = displayed_profiles[row]
            for column, state_key in ((DISTANCE, "stations"), (WATER_SLOPE, "slopes")):
                if column not in changes:
                    continue
                overrides = state.setdefault(state_key, {})
                value = changes[column]
                if value is None:
                    overrides.pop(profile_id, None)
                elif is_number(value) and (column == WATER_SLOPE or value >= 0):
                    overrides[profile_id] = value / 1000 if column == WATER_SLOPE else value
        # The next render can reorder rows. Discard edits indexed by the old order.
        state["distance_editor_revision"] = state.get("distance_editor_revision", 0) + 1


    if not export:
        actions = page_heading("Продольный профиль")
    profiles = st.session_state["project_profiles"]
    if not profiles:
        notify.info("Добавьте створы на странице «Створ» или импортируйте их через меню «Проект».")
        st.stop()

    state = st.session_state.setdefault("longitudinal_state", {"stations": {}, "results": {}})
    generation = st.session_state.get("project_generation", 0)
    prefix = f"longitudinal_{generation}"
    numbers = {key: number for number, key in enumerate(profiles, 1)}
    selected_key = f"{prefix}_profiles"
    selection = [key for key in state.get("profiles", profiles) if key in profiles]
    if export:
        selected = selection
    else:
        if st.session_state.get(selected_key) != selection:
            st.session_state[selected_key] = selection
        st.sidebar.divider()
        with st.sidebar.container(key="longitudinal_profile_picker"):
            selected = st.multiselect(
                "Створы для построения", list(profiles),
                placeholder="Выберите створы",
                wrap=True,
                format_func=lambda key: f"{numbers[key]}. {profiles[key]['title']}",
                key=selected_key, on_change=save_selection, args=(selected_key, "profiles"),
            )

    if not selected:
        notify.info("Выберите створы на странице «Продольный профиль».")
        st.stop()

    row_ids = tuple(key for key in profiles if key in selected)
    base_levels = {key: source_levels(profiles[key]) for key in row_ids}
    distances = {key: station_distance(key, profiles[key], state["stations"]) for key in row_ids}
    slopes = water_surface_slopes({key: (distances[key], base_levels[key][WATERLINE]) for key in row_ids})
    slopes.update(state.get("slopes", {}))
    probabilities = {key: list(probability_series(profiles[key])) for key in row_ids}
    calculated_options = [DESIGN, *dict.fromkeys(level for labels in probabilities.values() for level in labels)]
    options = [*dict.fromkeys(level for values in base_levels.values() for level in values), *calculated_options]
    level_key = f"{prefix}_levels"
    if "levels" in state:
        state["levels"] = list(dict.fromkeys(map(normalize_probability_label, state["levels"])))
    visible_levels = [level for level in state.get("levels", [BOTTOM, WATERLINE]) if level in options]
    if export:
        levels = visible_levels
    else:
        if st.session_state.get(level_key) != visible_levels:
            st.session_state[level_key] = visible_levels
        with st.sidebar.container(key="longitudinal_level_picker"):
            levels = st.multiselect(
                "Отображаемые уровни", options, key=level_key,
                placeholder="Выберите уровни", wrap=True,
                on_change=save_selection, args=(level_key, "levels"),
            )

    settings = st.session_state["project_settings"]
    results = state["results"]
    existing_results = st.session_state.get("calculation_results_by_source", {})
    deformations = st.session_state.get("project_deformations", {})
    signatures = {key: profile_calculation_signature(profiles[key], settings) for key in row_ids}
    for key in row_ids:
        existing = existing_results.get(key, {})
        if existing.get("calculation_key") == signatures[key]:
            results[key] = (signatures[key], existing["calculated"].levels_result["H"].tolist())

    failures = []
    status = actions.empty()
    if actions.button("Рассчитать уровни", icon=":material/calculate:", type="secondary" if export else "primary"):
        with notify.busy("Выполняется расчёт уровней…", target=status):
            for key in row_ids:
                source = profiles[key]
                if key in results and results[key][0] == signatures[key]:
                    continue
                try:
                    profile = make_morfostvor(source)
                    profile.calculate(levels_only=True)
                    results[key] = (signatures[key], profile.levels_result["H"].tolist())
                except Exception as exc:
                    failures.append(f"№{numbers[key]} «{source['title']}» — {notify.reason(exc)}")

    if failures:
        notify.level_errors(failures)

    rows = []
    missing = []
    for key in row_ids:
        source = profiles[key]
        result = results.get(key)
        elevations = {}
        if EROSION in levels and key in deformations:
            existing = existing_results.get(key, {})
            calculated = existing["calculated"] if existing.get("calculation_key") == signatures[key] else None
            scour = profile_scour(key, calculated, deformations[key], profiles, state)
            if scour.line:
                elevations[EROSION] = min(y for _, y in scour.line)
        if result and result[0] == signatures[key]:
            elevations.update(zip(probabilities[key], result[1]))
            elevations[DESIGN] = result[1][source["design_water_level_index"]]
        else:
            missing.append(str(numbers[key]))
        rows.append({
            ORDER: numbers[key], TITLE: source["title"], DISTANCE: distances[key],
            WATER_SLOPE: 1000 * slopes[key] if key in slopes else None,
            **base_levels[key], **elevations,
        })

    table = pd.DataFrame.from_records(rows, columns=[ORDER, TITLE, DISTANCE, WATER_SLOPE, *levels])
    table[[DISTANCE, WATER_SLOPE, *levels]] = table[[DISTANCE, WATER_SLOPE, *levels]].astype(float)
    axis = ORDER
    if table[DISTANCE].notna().all():
        if table[DISTANCE].is_unique:
            axis = DISTANCE
        else:
            notify.warning("Расстояния выбранных створов должны различаться. На графике используются номера створов.")
    table = table.sort_values(axis)
    displayed_profiles = tuple(row_ids[index] for index in table.index)

    if missing:
        notify.status("Не все уровни рассчитаны" if len(missing) < len(row_ids) else "Уровни не рассчитаны", target=status)
    else:
        notify.status("Расчёт уровней актуален", target=status)

    if export:
        st.caption("Створы, уровни и расстояния задаются на странице «Продольный профиль».")
        if not levels:
            notify.info("Выберите уровни на странице «Продольный профиль».")
            return
        if missing and any(level in calculated_options for level in levels):
            if not failures:
                notify.info(f"Рассчитайте уровни для створов № {', '.join(missing)}.")
            return
        return render_longitudinal_export(actions, table, levels, settings, axis, state, prefix, png_slot, parameters, progress)

    st.subheader("Предварительный просмотр")
    needs_calculation = missing and any(level in calculated_options for level in levels)
    if needs_calculation and not failures:
        notify.info(f"Рассчитайте уровни для створов № {', '.join(missing)}.")
    if not levels:
        notify.info("Выберите уровни для отображения на графике.")
    elif not needs_calculation or table[levels].notna().any().any():
        render_chart(table, levels, axis)

    st.subheader("Расстояния и отметки")
    if table[DISTANCE].isna().any():
        st.caption("Заполните пустые расстояния, чтобы построить график по метрам вдоль русла.")
    editor_key = f"{prefix}_distance_table_{state.get('distance_editor_revision', 0)}"
    st.data_editor(
        table, hide_index=True, width="stretch", disabled=[ORDER, TITLE, *levels],
        key=editor_key, on_change=save_longitudinal_inputs, args=(editor_key, displayed_profiles),
        column_config={
            DISTANCE: st.column_config.NumberColumn(
                "Расстояние, м", min_value=0.0, format=fmt("station"),
                help="Считывается из названия створа. Чтобы вернуть распознанное значение, очистите ячейку.",
            ),
            WATER_SLOPE: st.column_config.NumberColumn(
                WATER_SLOPE, format=fmt("slope"),
                help="Внутри профиля уклон считается между предыдущим и следующим створами, на краях — по ближайшей паре. "
                     "Очистите ручное значение, чтобы вернуть автоматический уклон.",
            ),
            **{level: st.column_config.NumberColumn(f"{level}, м", format=fmt("elevation")) for level in levels},
        },
    )
