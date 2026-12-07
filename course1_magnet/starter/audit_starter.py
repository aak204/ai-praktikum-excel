"""Заготовка Курса №1 (Урок 1.3–1.4): аудит «кривого» Excel-файла.

Задача:
1. Открыть `data/filial_msk.xlsx` через openpyxl или pandas.
2. Найти строку с реальными заголовками (подсказка: ищите ячейку со словом «Номер заказа»).
3. Посчитать число уникальных заказов после удаления дубля и строки «ИТОГО».
"""
from pathlib import Path
import pandas as pd

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def find_header_row(xlsx_path: Path, marker: str = "Номер заказа") -> int:
    # TODO: найдите 1-based номер строки, в которой встречается marker
    raise NotImplementedError("Реализуйте поиск строки заголовков")


if __name__ == "__main__":
    msk_file = DATA_DIR / "filial_msk.xlsx"
    print("Файл для аудита:", msk_file)
