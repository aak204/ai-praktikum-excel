"""Заготовка Модуля 4 (Курс №2): генерация чистового Excel в openpyxl."""
from pathlib import Path
import pandas as pd


def write_executive_workbook(
    clean_df: pd.DataFrame,
    issues_df: pd.DataFrame,
    status_df: pd.DataFrame,
    exact_dropped: int,
    output_path: Path,
) -> Path:
    # TODO: собрать 4 листа: Сводка, По филиалам (+ BarChart), На проверку, Контроль файлов
    raise NotImplementedError
