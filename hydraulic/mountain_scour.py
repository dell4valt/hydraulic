"""Глубины устойчивого аллювиального русла по указаниям 1972 года."""

from bisect import bisect_right
from math import isfinite, sqrt


_TURBIDITY_LIMITS = (0.5, 10.0, 100.0, 500.0, 1000.0)
_K_SHALLOW = (0.43, 0.40, 0.43, 0.45, 0.48, 0.55)
_K_DEEP = (0.35, 0.33, 0.35, 0.37, 0.40, 0.45)


def mountain_depths(
    discharge: float,
    slope: float,
    turbidity: float | None = None,
    armor_diameter: float | None = None,
    *,
    coefficient: float | None = None,
) -> tuple[float, float, float]:
    """Возвращает K, среднюю и приближённую максимальную глубины.

    При автоматическом подборе K мутность задаётся в г/л, диаметр отмостки в метрах.
    """
    if not all(map(isfinite, (discharge, slope))):
        raise ValueError("Исходные значения должны быть конечными.")
    if min(discharge, slope) <= 0:
        raise ValueError("Расход и уклон должны быть больше нуля.")
    factor = (discharge / sqrt(9.81)) ** 0.4 / slope ** 0.03
    if coefficient is None:
        if turbidity is None or armor_diameter is None:
            raise ValueError("Для подбора K укажите мутность и диаметр отмостки.")
        if not all(map(isfinite, (turbidity, armor_diameter))) or turbidity < 0 or armor_diameter <= 0:
            raise ValueError("Диаметр отмостки должен быть положительным, мутность неотрицательной.")
        column = bisect_right(_TURBIDITY_LIMITS[:-1], turbidity) + (turbidity > _TURBIDITY_LIMITS[-1])
        shallow, deep = _K_SHALLOW[column], _K_DEEP[column]
        if shallow * factor < 3 * armor_diameter:
            coefficient = shallow
        elif deep * factor > 3 * armor_diameter:
            coefficient = deep
        else:
            raise ValueError("Ни одна строка таблицы 11 не согласуется с условием H/d отм относительно 3.")
    elif not isfinite(coefficient) or coefficient <= 0:
        raise ValueError("Коэффициент K должен быть конечным и больше нуля.")

    mean_depth = coefficient * factor
    return coefficient, mean_depth, 1.6 * mean_depth
