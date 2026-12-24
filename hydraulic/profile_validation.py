"""Проверка расчётных участков и числовых полей створа."""

from sys import float_info


def is_number(value) -> bool:
    return type(value) in (int, float) and -float_info.max <= value <= float_info.max


def is_index(value, size: int) -> bool:
    return type(value) is int and 0 <= value < size


def validate_sector_names(names):
    seen = set()
    for name in names:
        if name in seen:
            raise ValueError(f"Название участка «{name}» повторяется. Укажите разные названия участков.")
        seen.add(name)


def validate_profile_sectors(sections: object, point_count: int, *, allow_duplicates=False) -> None:
    """Проверяет покрытие профиля и обязательные параметры расчётных участков."""
    if not isinstance(sections, list) or not sections:
        raise ValueError("Укажите хотя бы один расчётный участок.")
    boundary = 0
    for number, item in enumerate(sections, 1):
        if not isinstance(item, dict) or item.keys() != {"name", "start_point", "end_point", "roughness", "slope"}:
            raise ValueError("Для каждого участка укажите название, индексы точек, шероховатость и уклон.")
        start, end = item["start_point"], item["end_point"]
        if not is_index(start, point_count) or not is_index(end, point_count):
            raise ValueError(f"Участок №{number}. Укажите начальную и конечную точки с номерами от 0 до {point_count - 1}.")
        if end <= start:
            raise ValueError(f"Участок №{number}. Конечная точка должна идти после начальной.")
        if number == 1 and start != 0:
            raise ValueError(f"Первый участок должен начинаться с точки 0. Сейчас указана точка {start}.")
        if start > boundary:
            raise ValueError(
                f"Перед участком №{number} есть пропуск. Предыдущий участок заканчивается в точке {boundary}, "
                f"а этот начинается в точке {start}. У соседних участков должна быть общая граничная точка."
            )
        if start < boundary:
            raise ValueError(
                f"Участок №{number} начинается в точке {start}, до конца предыдущего участка в точке {boundary}. "
                "Устраните перекрытие или расположите участки по порядку точек."
            )
        boundary = end
    if boundary != point_count - 1:
        raise ValueError(
            f"Последний участок заканчивается в точке {boundary}. "
            f"Продлите его или добавьте участок до последней точки профиля ({point_count - 1})."
        )

    for number, item in enumerate(sections, 1):
        missing = [
            label for key, label in (("roughness", "коэффициент шероховатости n"), ("slope", "уклон"))
            if item[key] is None
        ]
        if missing:
            raise ValueError(f"Участок №{number}. Заполните {' и '.join(missing)}.")
        if not is_number(item["roughness"]) or not 0.01 <= item["roughness"] <= 0.6:
            raise ValueError(f"Участок №{number}. Укажите коэффициент шероховатости n от 0,01 до 0,6 включительно.")
        if not is_number(item["slope"]) or item["slope"] <= 0:
            raise ValueError(f"Участок №{number}. Уклон должен быть больше нуля.")
        if not isinstance(item["name"], str) or not item["name"].strip() or item["name"] == "Сумма":
            raise ValueError(f"Участок №{number}. Укажите название. Слово «Сумма» зарезервировано для итоговой строки.")
    if not allow_duplicates:
        validate_sector_names(item["name"] for item in sections)
