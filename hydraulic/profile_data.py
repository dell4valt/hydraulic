"""Исходные параметры створа, пригодные для хранения в JSON."""

import io
from contextlib import closing
from copy import deepcopy
from datetime import date
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from hydraulic.profile import Morfostvor

from hydraulic.profile_validation import is_number, is_index, validate_profile_sectors


OPTIONAL_FIELDS = {
    "date": "",
    "coords": "",
    "azimuth": None,
    "waterline": "",
    "manual_waterline": None,
    "erosion_limit": None,
    "erosion_limit_coord": [],
    "top_limit": None,
    "top_limit_description": "",
    "top_limits": [],
    "situation": [],
    "situation_borders": [],
}
REQUIRED_FIELDS = {"title", "points", "sectors", "probability", "design_water_level_index", "dh"}


def validate_profile_data(data: object, *, allow_duplicate_sectors=False) -> dict:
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
    angle = data["azimuth"]
    if angle is not None and (not is_number(angle) or not 0 <= angle < 360):
        raise ValueError("Азимут створа должен быть от 0° до 360° без включения 360°.")
    if not data["title"].strip():
        raise ValueError("Укажите название створа.")
    if not is_number(data["dh"]) or data["dh"] < 1:
        raise ValueError("Расчётный шаг dh должен быть не меньше 1 см.")
    if not isinstance(data["waterline"], str) and not is_number(data["waterline"]):
        raise ValueError("Урез воды должен быть числом или строкой.")
    if data["manual_waterline"] is not None and not isinstance(data["manual_waterline"], bool):
        raise ValueError("Режим ручного уреза должен быть логическим значением.")
    for key in ("erosion_limit", "top_limit"):
        if data[key] is not None and not is_number(data[key]):
            raise ValueError(f"Поле «{key}» должно быть числом или null.")
    top_limits = data["top_limits"]
    if not isinstance(top_limits, list) or any(
        not isinstance(line, dict) or line.keys() != {"elevation", "start_x", "end_x", "description"}
        or not all(is_number(line[key]) for key in ("elevation", "start_x", "end_x"))
        or line["start_x"] >= line["end_x"] or not isinstance(line["description"], str)
        for line in top_limits
    ):
        raise ValueError("Для каждой произвольной линии укажите отметку и два пикетажа в порядке возрастания.")
    limits = data["erosion_limit_coord"]
    if not isinstance(limits, list) or len(limits) not in (0, 2, 4) or not all(map(is_number, limits)):
        raise ValueError("Для границ размыва укажите 0, 2 или 4 координаты.")

    points = data["points"]
    if not isinstance(points, list) or len(points) < 2 or any(
        not isinstance(point, list) or len(point) != 2 or not all(map(is_number, point)) for point in points
    ):
        raise ValueError("Укажите как минимум две точки в виде пар [пикетаж, отметка].")
    x = [point[0] for point in points]
    if x[0] == x[-1] or any(left > right for left, right in zip(x, x[1:])):
        raise ValueError("Пикетаж должен идти по возрастанию, а ширина створа должна быть положительной.")

    validate_profile_sectors(data["sectors"], len(points), allow_duplicates=allow_duplicate_sectors)

    probabilities = data["probability"]
    if not isinstance(probabilities, list) or any(
        not isinstance(row, list) or len(row) != 2
        or not (is_number(row[0]) or isinstance(row[0], str) and row[0].strip())
        or not is_number(row[1]) or row[1] < 0
        for row in probabilities
    ) or not any(row[1] > 0 for row in probabilities):
        raise ValueError("Укажите пары [обеспеченность, расход] с хотя бы одним положительным расходом.")
    if not is_index(data["design_water_level_index"], len(probabilities)):
        raise ValueError("Индекс РУВВ должен указывать на строку в списке обеспеченностей, начиная с 0.")

    for key, indexes in (("situation", ("start_point", "end_point")), ("situation_borders", ("point",))):
        if not isinstance(data[key], list) or any(
            not isinstance(item, dict) or item.keys() != {"type", *indexes}
            or not isinstance(item["type"], str)
            or not all(is_index(item[index], len(points)) for index in indexes)
            or item[indexes[0]] > item[indexes[-1]]
            for item in data[key]
        ):
            raise ValueError(f"В поле «{key}» укажите тип и допустимые индексы точек.")
    return data


def make_morfostvor(data: dict) -> Morfostvor:
    """Создаёт экземпляр для расчёта из проверенных исходных данных."""
    from hydraulic.lib import split_list_by_min_value
    from hydraulic.models import ProfileSector, SituationBorder, SituationSector
    from hydraulic.profile import Morfostvor

    # Координаты и объекты участков создаются заново. Копируем только
    # изменяемые поля, которые передаются в модель по ссылке.
    source = data
    x, y = map(list, zip(*source["points"]))
    waterline = source["waterline"]
    morfostvor = Morfostvor(
        title=source["title"], date=source["date"], coords=source["coords"], x=x, y=y,
        dh=source["dh"], waterline=waterline if isinstance(waterline, str) else float(waterline),
        manual_waterline=source.get("manual_waterline"),
        erosion_limit=source["erosion_limit"] or 0,
        erosion_limit_coord=source["erosion_limit_coord"].copy(), top_limit=source["top_limit"] or 0,
        top_limit_description=source["top_limit_description"], ele_min=min(y), ele_max=max(y),
        top_limits=deepcopy(source["top_limits"]),
        probability=deepcopy(source["probability"]), design_water_level_index=source["design_water_level_index"],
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
    from openpyxl import load_workbook
    from hydraulic.profile import Morfostvor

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
        "manual_waterline": profile.manual_waterline,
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
