"""Заготовка Курса №1 (Урок 3.1–3.3): сводка по филиалам за 1 вечер.

Задача:
1. Проверить наличие всех филиалов из `data/branches_registry.csv`.
2. Очистить файлы Москвы, СПб и Екатеринбурга.
3. Пересчитать суммы по правилу: скидка 10% при `qty >= 100`, иначе 0%.
4. Вывести найденные денежные ловушки и итоговую чистую выручку.
"""
from pathlib import Path

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def calc_order_total(qty: int, price: float) -> float:
    # TODO: скидка 10% действует от 100 шт включительно
    raise NotImplementedError("Реализуйте расчёт с порогом 100 шт")


if __name__ == "__main__":
    print("Папка с выгрузками:", DATA_DIR)
