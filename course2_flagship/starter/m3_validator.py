"""Заготовка Модуля 3 (Курс №2): скидки 99 vs 100 и сверка арифметики."""
import pandas as pd


def expected_discount_for_qty(qty: int) -> float:
    # TODO: 0.10 при qty >= 100, иначе 0.0
    raise NotImplementedError


def validate_orders(ready_df: pd.DataFrame, conflict_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    # TODO: разделить на clean_df и issues_df с колонкой issue_reason
    raise NotImplementedError
