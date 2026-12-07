"""Модуль 2: очистка колонок, чисел, разнородных дат и умная дедупликация."""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta
from typing import Any

import pandas as pd

COLUMN_ALIASES = {
    "номер заказа": "order_id",
    "дата": "order_date",
    "sku": "sku",
    "товар": "product",
    "кол-во": "qty",
    "цена": "price",
    "цена, руб": "price",
    "скидка": "reported_discount",
    "сумма": "reported_total",
    "сумма к оплате": "reported_total",
}


def parse_number(value: Any) -> float:
    """Чистит число от пробелов, неразрывного пробела, валюты и русской запятой."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if text == "" or text.lower() in {"nan", "none", "-"}:
        return float("nan")
    text = (
        text.replace("\u00a0", "")
        .replace(" ", "")
        .replace("₽", "")
        .replace("руб.", "")
        .replace("руб,", "")
        .replace("руб", "")
        .replace(",", ".")
    )
    text = re.sub(r"[^0-9.\-]", "", text).rstrip(".")
    return float(text) if text else float("nan")


def parse_mixed_date(value: Any) -> str:
    """Приводит ISO, русские точки, слеши и Excel serial к строке YYYY-MM-DD."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")

    text = str(value).strip()
    if not text:
        return ""

    # Excel serial date (целое число дней от 1899-12-30)
    if re.fullmatch(r"\d{5}(\.0)?", text):
        serial = int(float(text))
        dt = date(1899, 12, 30) + timedelta(days=serial)
        return dt.strftime("%Y-%m-%d")

    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    return parsed.strftime("%Y-%m-%d") if pd.notna(parsed) else ""


def clean_and_deduplicate(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    """Нормализует таблицу, удаляет точные дубли и изолирует конфликтные дубли по order_id.

    Возвращает:
        (ready_df, conflict_duplicates_df, exact_duplicates_dropped)
    """
    if raw_df.empty:
        return raw_df.copy(), pd.DataFrame(), 0

    df = raw_df.copy()
    new_cols: dict[str, str] = {}
    for col in df.columns:
        key = str(col).strip().lower()
        new_cols[col] = COLUMN_ALIASES.get(key, key)
    df = df.rename(columns=new_cols)

    # Схлопываем одноимённые столбцы-синонимы (например «Цена» из CSV и «Цена, руб» из Excel)
    if df.columns.duplicated().any():
        merged_cols: dict[str, pd.Series] = {}
        for col_name in dict.fromkeys(df.columns):
            sub = df.loc[:, df.columns == col_name]
            if sub.shape[1] == 1:
                merged_cols[col_name] = sub.iloc[:, 0]
            else:
                merged_cols[col_name] = sub.bfill(axis=1).iloc[:, 0]
        df = pd.DataFrame(merged_cols)

    # Удаляем служебные строки «ИТОГО» и пустые order_id
    df["order_id"] = df["order_id"].astype(str).str.strip()
    df = df[~df["order_id"].str.upper().str.startswith("ИТОГО")].copy()
    df = df[df["order_id"].ne("") & df["order_id"].ne("nan")].copy()

    # Чистим строки и числа
    df["sku"] = df["sku"].astype(str).str.strip().str.upper()
    df["product"] = df["product"].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
    df["order_date"] = df["order_date"].apply(parse_mixed_date)

    df["qty"] = df["qty"].apply(parse_number).round().astype(int)
    df["price"] = df["price"].apply(parse_number).round(2)
    df["reported_discount"] = df["reported_discount"].apply(parse_number).round(4)
    df["reported_total"] = df["reported_total"].apply(parse_number).round(2)

    # Шаг 1: удаляем ТОЧНЫЕ дубли (совпадают все ключевые бизнес-поля)
    exact_subset = ["branch_code", "order_id", "sku", "qty", "price", "reported_discount", "reported_total"]
    before_count = len(df)
    df = df.drop_duplicates(subset=exact_subset, keep="first").copy()
    exact_dropped = before_count - len(df)

    # Шаг 2: находим КОНФЛИКТНЫЕ дубли (один order_id в одном филиале с разными суммами/кол-вом)
    dup_mask = df.duplicated(subset=["branch_code", "order_id"], keep=False)
    conflict_df = df[dup_mask].copy()
    if not conflict_df.empty:
        conflict_df["issue_reason"] = "Конфликтный дубль order_id (разные суммы)"
    ready_df = df[~dup_mask].copy()

    return ready_df.reset_index(drop=True), conflict_df.reset_index(drop=True), exact_dropped
