"""Форматы представления величин в текущем проекте."""

from hydraulic import config


COLUMNS = {
    "x": "station", "start_x": "station", "end_x": "station",
    "y": "elevation", "elevation": "elevation", "H": "elevation", "УВ": "elevation",
    "roughness": "roughness", "slope": "slope", "flow": "flow", "Q": "flow", "consumption": "flow",
    "V": "speed", "speed": "speed", "depth": "depth", "Hср": "depth", "Hмакс": "depth",
    "R": "depth", "B": "width", "width": "width", "W": "width", "area": "area", "F": "area",
    "Shezi": "coefficient",
}


def spec(kind):
    return f".{config.DECIMALS[kind]}f"


def fmt(kind):
    return "%" + spec(kind)


def display(value, kind):
    return format(value, spec(kind))


def report_formats(*kinds):
    return tuple(":" + spec(kind) for kind in kinds)


def station_label(distance, divider=100):
    """Округляем до разделения на пикеты, включая переход через сотню метров."""
    whole, _, fraction = display(abs(distance), "station").partition(".")
    first, second = divmod(int(whole), divider)
    sign = "-" if distance < 0 else ""
    return f"{sign}{first}+{second:0{len(str(divider - 1))}d}" + (f".{fraction}" if fraction else "")


def plot_station_label(distance, position=None):
    """Пикетаж на графиках с округлением до целого метра."""
    meters = round(distance)
    station, offset = divmod(abs(meters), 100)
    return f"{'-' if meters < 0 else ''}{station}+{offset:02d}"
