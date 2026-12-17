"""Временное применение настроек проекта к общей конфигурации расчётов."""

from contextlib import contextmanager
from copy import deepcopy
from threading import RLock

from hydraulic import config


_CONFIG_LOCK = RLock()


@contextmanager
def use_project_settings(settings: dict):
    """Изолирует настройки сессии при вызовах библиотеки с общей конфигурацией."""
    with _CONFIG_LOCK:
        names = (*settings, "TEMP_DIR_NAME")
        original = {name: getattr(config, name) for name in names}
        try:
            for name, value in deepcopy(settings).items():
                setattr(config, name, value)
            yield
        finally:
            for name, value in original.items():
                setattr(config, name, value)
