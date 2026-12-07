"""Заготовка Модуля 2 (Курс №2): парсинг грязных чисел, дат и умная дедупликация."""
from typing import Any
import pandas as pd


def parse_number(value: Any) -> float:
    # TODO: убрать пробелы, \u00a0, валюту, заменить запятую на точку
    raise NotImplementedError


def parse_mixed_date(value: Any) -> str:
    # TODO: привести DD.MM.YYYY, YYYY-MM-DD, DD/MM/YY и Excel serial к YYYY-MM-DD
    raise NotImplementedError


def clean_and_deduplicate(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    # TODO: удалить точные дубли, а конфликтные дубли (один order_id, разные суммы) вынести отдельно
    raise NotImplementedError
