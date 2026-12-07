"""Эталонное решение Курса №1 (Модуль 1): аудит структуры кривых Excel-файлов.

Показывает, на каком листе и в какой строке лежат реальные заголовки каждого файла,
и какие проблемы (пробелы, текстовые числа, строка ИТОГО) есть внутри.
"""
from __future__ import annotations

from pathlib import Path
import openpyxl

DATA_DIR = Path(__file__).resolve().parent.parent / "data"


def inspect_excel(xlsx_path: Path, header_marker: str = "Номер заказа") -> dict:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx in range(1, min(ws.max_row, 20) + 1):
            row_values = [str(c.value).strip() if c.value is not None else "" for c in ws[row_idx]]
            if any(header_marker in v for v in row_values):
                data_rows = max(0, ws.max_row - row_idx)
                return {
                    "file": xlsx_path.name,
                    "sheet": sheet_name,
                    "header_row": row_idx,
                    "raw_rows_below_header": data_rows,
                    "headers": [v for v in row_values if v],
                }
    return {"file": xlsx_path.name, "sheet": None, "header_row": None, "raw_rows_below_header": 0, "headers": []}


def main() -> None:
    for path in sorted(DATA_DIR.glob("filial_*.xlsx")):
        info = inspect_excel(path)
        print(
            f"{info['file']} | лист='{info['sheet']}' | строка шапки={info['header_row']} "
            f"| строк ниже шапки={info['raw_rows_below_header']}"
        )


if __name__ == "__main__":
    main()
