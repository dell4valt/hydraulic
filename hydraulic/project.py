"""Формат файлов проекта Hydraulic."""

import json
from datetime import date
from math import isfinite
from base64 import b64decode
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import PureWindowsPath
from uuid import uuid4

from hydraulic import config
from hydraulic.profile_data import read_excel_profiles, validate_profile_data
from hydraulic.profile_validation import is_number
from hydraulic.scour import CHANNEL_PROCESSES


FORMAT = "hydraulic-project"
VERSION = 2

# Эти параметры относятся к запуску программы, а не к данным проекта.
_RUNTIME_SETTINGS = {
    "SHEZI_TYPE_DEFAULTS", "TEMP_DIR_NAME", "GRAPHICS_DIR_NAME", "FIG_DPI",
    "PROFILE_SIZE", "LONGITUDINAL_SHEET_FORMATS", "EXPORT_SHEET_FORMATS", "DEBUG", "SAVE_REPORT", "PROFILE_SAVE_PICTURES", "CURVE_SAVE_PICTURES",
}
DEFAULT_SETTINGS = {
    name: deepcopy(value)
    for name, value in vars(config).items()
    if name.isupper() and name not in _RUNTIME_SETTINGS
}
LONGITUDINAL_DRAWING_SETTINGS = ("LONGITUDINAL_WATER_FILL", "LONGITUDINAL_SPLIT_SHEETS", "LONGITUDINAL_SHOW_SHEET_NUMBER", "LONGITUDINAL_SHEET_FORMAT", "LONGITUDINAL_PROBABILITY_COLORS", "LONGITUDINAL_LINE_COLORS")

_SHEZI_TYPES = tuple(config.SHEZI_TYPE_DEFAULTS)
SETTING_RANGES = {
    "DECIMALS": (0, 6),
    "CALC_TYPE": (1, 3),
    "PRC_CALCS_AFTER_MAX_Q": (0, 100),
    "HYDRAULIC_CURVE_SMOOTHING_TOLERANCE": (0.0, 0.08),
    "HYDRAULIC_CURVE_SMOOTHING_POINTS_PER_INTERVAL": (1, 20),
    "HYDRAULIC_CURVE_SMOOTHING_PRESERVE_INITIAL_POINTS": (0, 100),
    "HYDRAULIC_CURVE_SMOOTHING_WINDOW": (0, 50),
    "HYDRAULIC_CURVE_SMOOTHING_STRENGTH": (0.0, 1.0),
    "HYDRAULIC_CURVE_RAW_POINTS_ALPHA": (0.0, 1.0),
    "PROFILE_WET_PERIMETER_NUM": (1, 200),
    "FONT_SIZE": (5, 48),
    "LINE_WIDTH": (0.1, 10.0),
    "TRANSPARENCY": (0.0, 1.0),
    "PADDING": (0, 40),
}


@dataclass(frozen=True)
class Project:
    name: str
    settings: dict
    profiles: dict[str, dict]
    selected_profile: str | None = None
    longitudinal_profiles: list[str] | None = None
    longitudinal_levels: list[str] | None = None
    deformations: dict[str, dict] | None = None
    longitudinal_stations: dict[str, float] = field(default_factory=dict)
    longitudinal_slopes: dict[str, float] = field(default_factory=dict)
    export_options: dict[str, str | int] = field(default_factory=dict)


def shared_export_options(options, selected):
    """Объединяет прежние наборы настроек с приоритетом активного створа."""
    if options and all(isinstance(value, dict) for value in options.values()):
        merged = {}
        for fields in options.values():
            merged.update(fields)
        merged.update(options.get(selected, {}))
        options = merged
    if "x" in options or "y" in options:
        options = options.copy()
        for axis in ("x", "y"):
            if axis in options:
                value = options.pop(axis)
                for kind in ("cross", "longitudinal"):
                    options.setdefault(f"{kind}_{axis}", value)
    return options


def _load_export_options(document, selected):
    options = document.get("export_options", {})
    error = "Неверные параметры экспорта профилей."
    if not isinstance(options, dict):
        raise ValueError(error)
    options = shared_export_options(options, selected)
    numbers = {"cross_x", "cross_y", "longitudinal_x", "longitudinal_y", "page", "pages_total", "page_continuous"}
    texts = {"project_name", "document_type", "document_name", "organization", "shifr",
             "stage", "city", "year", "author", "reviewer"}
    for name, value in options.items():
        if name in numbers:
            if type(value) is not int or not 1 <= value <= 2**53 - 1:
                raise ValueError(error)
        elif name == "issue_date":
            try:
                date.fromisoformat(value)
            except (TypeError, ValueError) as exc:
                raise ValueError("Неверная дата основной надписи.") from exc
        elif name not in texts or not isinstance(value, str):
            raise ValueError(error)
    return options


def _validate_deformations(value: object, profiles: dict) -> dict | None:
    if value is None:
        return None
    if not isinstance(value, dict):
        raise ValueError("Неверные параметры деформаций в проекте.")
    for profile_id, parameters in value.items():
        if profile_id not in profiles or not isinstance(parameters, dict):
            raise ValueError("Параметры деформаций должны относиться к створу проекта.")
        for field, item in parameters.items():
            if field in {"vertical", "left_crest", "right_crest"}:
                valid = isinstance(item, list) and len(item) == 2 and all(map(is_number, item))
            elif field in {"survey", "five_percent", "base", "left_retreat", "right_retreat", "maximum_width"}:
                valid = is_number(item) and (not field.endswith("_retreat") or item >= 0)
                if field == "maximum_width":
                    valid = valid and item > 0
            elif field in {"mountain_slope", "mountain_coefficient", "mountain_turbidity", "mountain_deposits", "mountain_armor", "mountain_discharge", "mountain_water_level"}:
                valid = is_number(item) and (field == "mountain_water_level" or item >= 0)
            elif field in {"elastic_bend", "include_dunes", "reduced_survey"}:
                valid = type(item) is bool
            elif field == "channel_process":
                valid = isinstance(item, str) and item in CHANNEL_PROCESSES
            elif field == "vertical_method":
                valid = isinstance(item, str) and item in {"vsn", "mountain_1972", "reach_minimum"}
            elif field in {"reach_bottom", "reach_water", "reach_left_limit", "reach_right_limit"}:
                valid = is_number(item)
            elif field in {"reach_depth", "reach_dune_coefficient", "reach_survey_error", "reach_left_rate", "reach_right_rate", "reach_years"}:
                valid = is_number(item) and item >= 0
            elif field in {"reach_left_angle", "reach_right_angle"}:
                valid = is_number(item) and 0 < item <= 90
            elif field == "mountain_scenario":
                valid = isinstance(item, str)
            elif field == "scour_profile":
                valid = isinstance(item, dict) and all(
                    process in CHANNEL_PROCESSES and isinstance(text, str) for process, text in item.items()
                )
            elif field in {"alignment_profiles", "reach_profiles"}:
                valid = isinstance(item, list) and all(isinstance(key, str) and key for key in item)
            elif field == "alignment_axes":
                valid = isinstance(item, dict) and all(is_number(axis) for axis in item.values())
            elif field in {"alignment_seasonal", "alignment_speed", "alignment_years"}:
                valid = is_number(item) and item >= 0
            elif field == "alignment_reserve":
                valid = is_number(item) and item in (1.2, 2)
            else:
                valid = False
            if not valid:
                raise ValueError(f"Недопустимый параметр деформаций «{field}».")
    return value


def _validate_setting(value, default, name: str, group: str) -> None:
    valid = type(value) is type(default)
    if group in SETTING_RANGES:
        minimum, maximum = SETTING_RANGES[group]
        valid_type = type(value) is int if type(minimum) is int else type(value) in (int, float)
        valid = valid_type and minimum <= value <= maximum
    elif group == "LONGITUDINAL_SHEET_FORMAT":
        valid = valid and value in config.LONGITUDINAL_SHEET_FORMATS
    elif group in ("EXPORT_FIRST_FORM", "EXPORT_NEXT_FORM"):
        valid = valid and value in (3, 5, 6)
    elif group in ("EXPORT_SHEET_FORMAT", "EXPORT_LONGITUDINAL_SHEET_FORMAT"):
        valid = valid and value in config.EXPORT_SHEET_FORMATS
    elif group == "COLOR":
        from matplotlib.colors import is_color_like

        valid = valid and is_color_like(value)
    elif group == "SHEZI_TYPE":
        valid = valid and value in _SHEZI_TYPES
    if not valid:
        raise ValueError(f"Недопустимое значение настройки «{name}».")


def probability_color_key(value):
    try:
        probability = float(str(value).strip().removesuffix("%").replace(",", "."))
    except ValueError:
        raise ValueError("Укажите обеспеченность числом от 0 до 100.") from None
    if not isfinite(probability) or not 0 <= probability <= 100:
        raise ValueError("Укажите обеспеченность числом от 0 до 100.")
    return f"{probability:g}"


def _validate_settings(settings: object) -> None:
    if not isinstance(settings, dict) or settings.keys() != DEFAULT_SETTINGS.keys():
        raise ValueError("Неверный набор настроек проекта.")
    for name, default in DEFAULT_SETTINGS.items():
        value = settings[name]
        if name == "LONGITUDINAL_LINE_COLORS":
            if not isinstance(value, dict) or not all(isinstance(label, str) and label for label in value):
                raise ValueError("Неверный набор цветов линий продольного профиля.")
            for label, color in value.items():
                _validate_setting(color, "", label, "COLOR")
        elif name == "LONGITUDINAL_PROBABILITY_COLORS":
            if not isinstance(value, dict) or not default.keys() <= value.keys():
                raise ValueError("Неверный набор цветов обеспеченностей.")
            for probability, color in value.items():
                if probability_color_key(probability) != probability:
                    raise ValueError(f"Некорректный ключ обеспеченности «{probability}».")
                _validate_setting(color, "", probability, "COLOR")
        elif isinstance(default, dict):
            if not isinstance(value, dict) or value.keys() != default.keys():
                raise ValueError(f"Неверный набор настроек «{name}».")
            for key, item in value.items():
                _validate_setting(item, default[key], f"{name}.{key}", name)
        else:
            _validate_setting(value, default, name, name)


def dump_project(project: Project) -> bytes:
    """Сохраняет глобальные настройки и параметры всех створов в одном JSON."""
    return json.dumps(
        {
            "format": FORMAT,
            "version": VERSION,
            "name": project.name,
            "settings": project.settings,
            "export_options": project.export_options,
            "profiles": [{"id": key, "parameters": data} for key, data in project.profiles.items()],
            "selected_profile": project.selected_profile,
            "longitudinal_profiles": project.longitudinal_profiles,
            "longitudinal_levels": project.longitudinal_levels,
            "deformations": project.deformations,
            "longitudinal_stations": project.longitudinal_stations,
            "longitudinal_slopes": project.longitudinal_slopes,
        },
        ensure_ascii=False,
        allow_nan=False,
        indent=2,
    ).encode("utf-8")


def load_project(data: bytes) -> Project:
    """Проверяет файл целиком перед тем, как приложение сменит проект."""
    try:
        document = json.loads(data.decode("utf-8-sig"))
    except (ValueError, RecursionError) as exc:
        raise ValueError("Не удалось прочитать JSON проекта.") from exc

    if not isinstance(document, dict) or document.get("format") != FORMAT:
        raise ValueError("Файл не является проектом Hydraulic.")
    if type(document.get("version")) is not int or document["version"] not in (1, VERSION):
        raise ValueError("Эта версия формата проекта не поддерживается.")
    settings = document.get("settings")
    if isinstance(settings, dict):
        for name in (*LONGITUDINAL_DRAWING_SETTINGS, "EXPORT_SHEET_FORMAT", "EXPORT_FIRST_FORM", "EXPORT_NEXT_FORM", "DECIMALS"):
            settings.setdefault(name, deepcopy(DEFAULT_SETTINGS[name]))
        settings.setdefault("EXPORT_LONGITUDINAL_SHEET_FORMAT", settings["EXPORT_SHEET_FORMAT"])
    _validate_settings(settings)
    if document["version"] == 1:
        return _migrate_workbook_project(document, settings)

    name = document.get("name")
    if not isinstance(name, str) or not name.strip():
        raise ValueError("В проекте отсутствует название.")
    entries = document.get("profiles")
    if not isinstance(entries, list):
        raise ValueError("Неверный список створов проекта.")
    profiles = {}
    for number, item in enumerate(entries, 1):
        key = item.get("id") if isinstance(item, dict) else None
        if not isinstance(key, str) or not key or key in profiles:
            raise ValueError(f"Повторный или некорректный идентификатор створа №{number}.")
        try:
            profiles[key] = validate_profile_data(item.get("parameters"), allow_duplicate_sectors=True)
        except ValueError as exc:
            raise ValueError(f"Створ №{number}: {exc}") from exc

    selected = document.get("selected_profile")
    if selected is not None and (not isinstance(selected, str) or selected not in profiles):
        raise ValueError("Выбранный створ отсутствует в проекте.")
    longitudinal = {}
    for field in ("longitudinal_profiles", "longitudinal_levels"):
        values = document.get(field)
        if values is not None and (
            not isinstance(values, list) or not all(isinstance(value, str) and value for value in values)
        ):
            raise ValueError("Неверный выбор створов или уровней продольного профиля.")
        longitudinal[field] = None if values is None else list(dict.fromkeys(values))

    if longitudinal["longitudinal_profiles"] is not None:
        longitudinal["longitudinal_profiles"] = [
            key for key in longitudinal["longitudinal_profiles"] if key in profiles
        ]
    deformations = _validate_deformations(document.get("deformations"), profiles)
    stations = document.get("longitudinal_stations")
    if stations is None:
        stations = {}
    if not isinstance(stations, dict) or any(
        not key or not is_number(distance) or distance < 0 for key, distance in stations.items()
    ):
        raise ValueError("Неверные расстояния створов на продольном профиле.")
    slopes = document.get("longitudinal_slopes", {})
    if not isinstance(slopes, dict) or any(
        not key or not is_number(slope) for key, slope in slopes.items()
    ):
        raise ValueError("Неверные уклоны створов на продольном профиле.")
    return Project(
        name, settings, profiles, selected or next(iter(profiles), None),
        longitudinal_slopes={key: slope for key, slope in slopes.items() if key in profiles},
        longitudinal_stations={key: distance for key, distance in stations.items() if key in profiles},
        deformations=deformations,
        export_options=_load_export_options(document, selected),
        **longitudinal,
    )


def _migrate_workbook_project(document: dict, settings: dict) -> Project:
    workbook = document.get("workbook")
    if not isinstance(workbook, dict):
        raise ValueError("В проекте отсутствует книга Excel.")
    name = workbook.get("name")
    if not isinstance(name, str) or not name.strip():
        raise ValueError("Недопустимое имя книги Excel в проекте.")
    encoded = workbook.get("data")
    if not isinstance(encoded, str):
        raise ValueError("В проекте отсутствуют данные книги Excel.")
    try:
        imported = read_excel_profiles(b64decode(encoded, validate=True))
    except Exception as exc:
        raise ValueError(f"Не удалось преобразовать книгу Excel из проекта: {exc}") from exc

    profiles = {}
    selected = None
    for sheet, data in imported:
        key = uuid4().hex
        profiles[key] = data
        if sheet == document.get("selected_sheet"):
            selected = key
    return Project(PureWindowsPath(name).stem or "Проект Hydraulic", settings, profiles, selected or next(iter(profiles)))
