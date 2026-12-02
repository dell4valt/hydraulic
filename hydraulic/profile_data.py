"""Исходные параметры створа, пригодные для хранения в JSON."""

import io
from contextlib import closing
from copy import deepcopy
from datetime import date
from sys import float_info

from openpyxl import load_workbook

from hydraulic.lib import split_list_by_min_value
from hydraulic.models import ProfileSector, SituationBorder, SituationSector
from hydraulic.profile import Morfostvor


OPTIONAL_FIELDS = {
    "date": "",
    "coords": "",
    "waterline": "",
    "erosion_limit": None,
    "erosion_limit_coord": [],
    "top_limit": None,
    "top_limit_description": "",
    "situation": [],
    "situation_borders": [],
}
REQUIRED_FIELDS = {"title", "points", "sectors", "probability", "design_water_level_index", "dh"}


def _number(value) -> bool:
    return type(value) in (int, float) and -float_info.max <= value <= float_info.max


def _index(value, size: int) -> bool:
    return type(value) is int and 0 <= value < size


def validate_profile_data(data: object) -> dict:
    """Проверяет и дополняет необязательные исходные параметры створа."""
    if not isinstance(data, dict) or not REQUIRED_FIELDS <= data.keys():
        raise ValueError("Заполните название, точки, участки, обеспеченности, индекс РУВВ и расчётный шаг.")
    unknown = data.keys() - REQUIRED_FIELDS - OPTIONAL_FIELDS.keys()
    if unknown:
        raise ValueError(f"Неизвестные поля створа: {', '.join(sorted(unknown))}.")
    data = {**deepcopy(OPTIONAL_FIELDS), **data}

    for key in ("title", "date", "coords", "top_limit_description"):
        if not isinstance(data[key], str):
            raise ValueError(f"Поле «{key}» должно быть строкой.")
    if not data["title"].strip():
        raise ValueError("Укажите название створа.")
    if not _number(data["dh"]) or data["dh"] < 1:
        raise ValueError("Расчётный шаг dh должен быть не меньше 1 см.")
    if not isinstance(data["waterline"], str) and not _number(data["waterline"]):
        raise ValueError("Урез воды должен быть числом или строкой.")
    for key in ("erosion_limit", "top_limit"):
        if data[key] is not None and not _number(data[key]):
            raise ValueError(f"Поле «{key}» должно быть числом или null.")
    limits = data["erosion_limit_coord"]
    if not isinstance(limits, list) or len(limits) not in (0, 2, 4) or not all(map(_number, limits)):
        raise ValueError("Для границ размыва укажите 0, 2 или 4 координаты.")

    points = data["points"]
    if not isinstance(points, list) or len(points) < 2 or any(
        not isinstance(point, list) or len(point) != 2 or not all(map(_number, point)) for point in points
    ):
        raise ValueError("Укажите как минимум две точки в виде пар [пикетаж, отметка].")
    x = [point[0] for point in points]
    if x[0] == x[-1] or any(left > right for left, right in zip(x, x[1:])):
        raise ValueError("Пикетаж должен идти по возрастанию, а ширина створа должна быть положительной.")

    sections = data["sectors"]
    if not isinstance(sections, list) or not sections:
        raise ValueError("Укажите хотя бы один расчётный участок.")
    start = 0
    for item in sections:
        if not isinstance(item, dict) or item.keys() != {"name", "start_point", "end_point", "roughness", "slope"}:
            raise ValueError("Для каждого участка укажите название, индексы точек, шероховатость и уклон.")
        end = item["end_point"]
        if (
            not _index(item["start_point"], len(points)) or item["start_point"] != start
            or not _index(end, len(points)) or end <= start
        ):
            raise ValueError("Участки должны последовательно покрывать профиль. Индексы точек начинаются с 0.")
        if not isinstance(item["name"], str) or not item["name"].strip() or item["name"] == "Сумма":
            raise ValueError("Укажите название участка. Название «Сумма» занято расчётной строкой.")
        if any(not _number(item[key]) or item[key] <= 0 for key in ("roughness", "slope")):
            raise ValueError("Коэффициент шероховатости и уклон должны быть положительными числами.")
        start = end
    if start != len(points) - 1:
        raise ValueError("Последний участок должен заканчиваться на последней точке.")

    probabilities = data["probability"]
    if not isinstance(probabilities, list) or any(
        not isinstance(row, list) or len(row) != 2
        or not (_number(row[0]) or isinstance(row[0], str) and row[0].strip())
        or not _number(row[1]) or row[1] < 0
        for row in probabilities
    ) or not any(row[1] > 0 for row in probabilities):
        raise ValueError("Укажите пары [обеспеченность, расход] с хотя бы одним положительным расходом.")
    if not _index(data["design_water_level_index"], len(probabilities)):
        raise ValueError("Индекс РУВВ должен указывать на строку в списке обеспеченностей, начиная с 0.")

    for key, indexes in (("situation", ("start_point", "end_point")), ("situation_borders", ("point",))):
        if not isinstance(data[key], list) or any(
            not isinstance(item, dict) or item.keys() != {"type", *indexes}
            or not isinstance(item["type"], str)
            or not all(_index(item[index], len(points)) for index in indexes)
            or item[indexes[0]] > item[indexes[-1]]
            for item in data[key]
        ):
            raise ValueError(f"В поле «{key}» укажите тип и допустимые индексы точек.")
    return data


def make_morfostvor(data: dict) -> Morfostvor:
    """Создаёт экземпляр для расчёта из проверенных исходных данных."""
    source = deepcopy(data)
    x, y = map(list, zip(*source["points"]))
    waterline = source["waterline"]
    morfostvor = Morfostvor(
        title=source["title"], date=source["date"], coords=source["coords"], x=x, y=y,
        dh=source["dh"], waterline=waterline if isinstance(waterline, str) else float(waterline),
        erosion_limit=source["erosion_limit"] or 0,
        erosion_limit_coord=source["erosion_limit_coord"], top_limit=source["top_limit"] or 0,
        top_limit_description=source["top_limit_description"], ele_min=min(y), ele_max=max(y),
        probability=source["probability"], design_water_level_index=source["design_water_level_index"],
    )
    for number, item in enumerate(source["sectors"], 1):
        start, end = item["start_point"], item["end_point"]
        morfostvor.sectors.append(ProfileSector(
            number, item["name"], start, end, float(item["roughness"]), float(item["slope"]),
            (x[start:end + 1], y[start:end + 1]),
        ))
    morfostvor.situation = [SituationSector(number, **item) for number, item in enumerate(source["situation"], 1)]
    morfostvor.situation_borders = [
        SituationBorder(number, **item) for number, item in enumerate(source["situation_borders"], 1)
    ]
    left, right = split_list_by_min_value(morfostvor.sectors[-1].coord[1])
    morfostvor.max_l, morfostvor.max_r = max(left), max(right)
    return morfostvor


def read_excel_profiles(content: bytes) -> list[tuple[str, dict]]:
    """Преобразует каждый лист книги в независимый набор параметров."""
    profiles = []
    with closing(load_workbook(io.BytesIO(content), read_only=True, data_only=True, keep_links=False)) as workbook:
        for sheet in workbook.worksheets:
            try:
                profile = Morfostvor()
                profile.read_sheet(sheet)
                profiles.append((sheet.title, _from_morfostvor(profile, sheet.title)))
            except (Exception, SystemExit) as exc:
                raise ValueError(f"Лист «{sheet.title}»: не удалось прочитать створ ({exc}).") from exc
    if not profiles:
        raise ValueError("В книге нет листов со створами.")
    return profiles


def _from_morfostvor(profile: Morfostvor, sheet_name: str) -> dict:
    return validate_profile_data({
        "title": str(profile.title).strip() or sheet_name,
        "date": profile.date.isoformat() if isinstance(profile.date, date) else str(profile.date),
        "coords": str(profile.coords),
        "waterline": profile.waterline,
        "dh": 1 if isinstance(profile.dh, str) or profile.dh == 0 else profile.dh,
        "erosion_limit": profile.erosion_limit if profile.erosion_limit != "" else None,
        "erosion_limit_coord": profile.erosion_limit_coord,
        "top_limit": profile.top_limit if profile.top_limit != "" else None,
        "top_limit_description": str(profile.top_limit_description),
        "points": [list(point) for point in zip(profile.x, profile.y)],
        "probability": profile.probability,
        "design_water_level_index": profile.design_water_level_index,
        "sectors": [
            {key: getattr(sector, key) for key in ("name", "start_point", "end_point", "roughness", "slope")}
            for sector in profile.sectors
        ],
        "situation": [
            {"type": sector.type, "start_point": sector.start_point, "end_point": sector.end_point}
            for sector in profile.situation
        ],
        "situation_borders": [{"type": border.type, "point": border.point} for border in profile.situation_borders],
    })
