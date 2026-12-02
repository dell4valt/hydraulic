"""Формат файлов проекта Hydraulic."""

import json
from base64 import b64decode
from copy import deepcopy
from dataclasses import dataclass
from pathlib import PureWindowsPath
from uuid import uuid4

from matplotlib.colors import is_color_like

from hydraulic import config
from hydraulic.profile_data import read_excel_profiles, validate_profile_data


FORMAT = "hydraulic-project"
VERSION = 2

# Эти параметры относятся к запуску программы, а не к данным проекта.
_RUNTIME_SETTINGS = {
    "SHEZI_TYPE_DEFAULTS", "TEMP_DIR_NAME", "GRAPHICS_DIR_NAME", "FIG_DPI",
    "PROFILE_SIZE", "DEBUG", "SAVE_REPORT", "PROFILE_SAVE_PICTURES", "CURVE_SAVE_PICTURES",
}
DEFAULT_SETTINGS = {
    name: deepcopy(value)
    for name, value in vars(config).items()
    if name.isupper() and name not in _RUNTIME_SETTINGS
}
_SHEZI_TYPES = tuple(config.SHEZI_TYPE_DEFAULTS)
SETTING_RANGES = {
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


def _validate_setting(value, default, name: str, group: str) -> None:
    valid = type(value) is type(default)
    if group in SETTING_RANGES:
        minimum, maximum = SETTING_RANGES[group]
        valid_type = type(value) is int if type(minimum) is int else type(value) in (int, float)
        valid = valid_type and minimum <= value <= maximum
    elif group == "COLOR":
        valid = valid and is_color_like(value)
    elif group == "SHEZI_TYPE":
        valid = valid and value in _SHEZI_TYPES
    if not valid:
        raise ValueError(f"Недопустимое значение настройки «{name}».")


def _validate_settings(settings: object) -> None:
    if not isinstance(settings, dict) or settings.keys() != DEFAULT_SETTINGS.keys():
        raise ValueError("Неверный набор настроек проекта.")
    for name, default in DEFAULT_SETTINGS.items():
        value = settings[name]
        if isinstance(default, dict):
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
            "profiles": [{"id": key, "parameters": data} for key, data in project.profiles.items()],
            "selected_profile": project.selected_profile,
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
            profiles[key] = validate_profile_data(item.get("parameters"))
        except ValueError as exc:
            raise ValueError(f"Створ №{number}: {exc}") from exc

    selected = document.get("selected_profile")
    if selected is not None and (not isinstance(selected, str) or selected not in profiles):
        raise ValueError("Выбранный створ отсутствует в проекте.")
    return Project(name, settings, profiles, selected or next(iter(profiles), None))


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
