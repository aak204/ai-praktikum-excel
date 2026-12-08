"""Заготовка Модуля 4 (Курс №2): генерация чистового Excel в openpyxl."""
from pathlib import Path
import pandas as pd


def write_executive_workbook(
    clean_df: pd.DataFrame,
    issues_df: pd.DataFrame,
    status_df: pd.DataFrame,
    exact_dropped: int,
    output_path: Path,
    report_period: str = "W43 (19–25 октября 2026)",
    sku_costs_df: pd.DataFrame | None = None,
    branch_plans_df: pd.DataFrame | None = None,
) -> Path:
    # TODO: собрать 6 листов: Сводка, По филиалам (+ BarChart), На проверку, Контроль файлов,
    # План-Факт и ABC (замена ВПР по sku_costs_df/branch_plans_df), Сводная (Филиал × SKU)
    raise NotImplementedError
