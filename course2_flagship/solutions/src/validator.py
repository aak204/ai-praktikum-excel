"""Модуль 3: проверка бизнес-правил, порога скидки 99 vs 100 и сверка арифметики."""
from __future__ import annotations

import pandas as pd

WHOLESALE_THRESHOLD = 100
WHOLESALE_DISCOUNT = 0.10
ARITHMETIC_TOLERANCE = 0.01


def expected_discount_for_qty(qty: int) -> float:
    """Оптовая скидка 10% действует при qty >= 100 шт. Для возвратов (qty < 0) скидка 0%."""
    if qty >= WHOLESALE_THRESHOLD:
        return WHOLESALE_DISCOUNT
    return 0.0


def validate_orders(ready_df: pd.DataFrame, conflict_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Разделяет поток на чистые заказы (для сводки) и спорные строки (лист «На проверку»)."""
    if ready_df.empty:
        return ready_df.copy(), conflict_df.copy()

    df = ready_df.copy()
    df["expected_discount"] = df["qty"].apply(expected_discount_for_qty)
    df["expected_total"] = (df["qty"] * df["price"] * (1.0 - df["expected_discount"])).round(2)
    df["diff_rub"] = (df["reported_total"] - df["expected_total"]).round(2)
    df["is_return"] = df["qty"] < 0

    reasons: list[str] = []
    for row in df.itertuples(index=False):
        row_reasons: list[str] = []
        if pd.isna(row.price) or row.price <= 0:
            row_reasons.append("Отрицательная или нулевая цена")
        if row.qty == 0:
            row_reasons.append("Нулевое количество")
        if row.qty > 0 and abs(row.reported_discount - row.expected_discount) > 1e-6:
            row_reasons.append(
                f"Ошибка порога скидки (qty={row.qty}: указано {row.reported_discount:.0%}, нужно {row.expected_discount:.0%})"
            )
        if row.qty < 0 and abs(row.reported_discount) > 1e-6:
            row_reasons.append("Некорректная скидка на возврат")
        if not row_reasons and abs(row.diff_rub) > ARITHMETIC_TOLERANCE:
            row_reasons.append("Арифметическое расхождение суммы")
        reasons.append("; ".join(row_reasons))

    df["issue_reason"] = reasons

    clean_df = df[df["issue_reason"] == ""].copy().reset_index(drop=True)
    bad_df = df[df["issue_reason"] != ""].copy().reset_index(drop=True)

    # Присоединяем конфликтные дубли из этапа очистки
    if not conflict_df.empty:
        conf = conflict_df.copy()
        conf["expected_discount"] = conf["qty"].apply(expected_discount_for_qty)
        conf["expected_total"] = (conf["qty"] * conf["price"] * (1.0 - conf["expected_discount"])).round(2)
        conf["diff_rub"] = (conf["reported_total"] - conf["expected_total"]).round(2)
        conf["is_return"] = conf["qty"] < 0
        issues_df = pd.concat([bad_df, conf], ignore_index=True)
    else:
        issues_df = bad_df

    return clean_df, issues_df.reset_index(drop=True)
