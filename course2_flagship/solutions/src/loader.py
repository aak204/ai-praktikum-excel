"""Модуль 1: загрузка разнородных выгрузок (.xlsx и .csv) + контроль полноты филиалов."""
from __future__ import annotations

import csv
from dataclasses import dataclass
from pathlib import Path

import openpyxl
import pandas as pd


@dataclass(frozen=True)
class BranchFileStatus:
    branch_code: str
    branch_name: str
    region: str
    expected_format: str
    file_name: str
    status: str  # OK | ПУСТОЙ ФАЙЛ | ПРОПАЛ ФАЙЛ
    raw_rows: int


def detect_csv_encoding_and_delim(csv_path: Path) -> tuple[str, str]:
    """Определяет кодировку (utf-8-sig / cp1251) и разделитель (; / ,) CSV-файла."""
    raw_bytes = csv_path.read_bytes()
    chosen_encoding = "utf-8-sig"
    text_sample = ""
    for enc in ("utf-8-sig", "cp1251"):
        try:
            text_sample = raw_bytes.decode(enc)
            chosen_encoding = enc
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f"Не удалось декодировать файл {csv_path.name} в utf-8-sig или cp1251")

    first_line = text_sample.splitlines()[0] if text_sample.splitlines() else ""
    delim = ";" if first_line.count(";") >= first_line.count(",") else ","
    return chosen_encoding, delim


def find_excel_sheet_and_header(xlsx_path: Path, marker: str = "Номер заказа") -> tuple[str, int]:
    """Ищет рабочий лист и 1-based номер строки заголовков по маркеру."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx in range(1, min(ws.max_row, 25) + 1):
            values = [str(cell.value).strip() if cell.value is not None else "" for cell in ws[row_idx]]
            if any(marker in val for val in values):
                return sheet_name, row_idx
    raise ValueError(f"В книге {xlsx_path.name} отсутствует строка заголовков с «{marker}»")


def read_single_export(file_path: Path, branch_code: str) -> pd.DataFrame:
    """Читает один файл филиала (.xlsx или .csv) в сырой DataFrame."""
    suffix = file_path.suffix.lower()
    if suffix == ".xlsx":
        sheet_name, header_row = find_excel_sheet_and_header(file_path)
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row - 1, dtype=object)
    elif suffix == ".csv":
        enc, delim = detect_csv_encoding_and_delim(file_path)
        df = pd.read_csv(
            file_path,
            encoding=enc,
            sep=delim,
            dtype=object,
            quoting=csv.QUOTE_MINIMAL,
        )
    else:
        raise ValueError(f"Неподдерживаемый формат файла: {file_path.name}")

    df.columns = [str(c).strip() for c in df.columns]
    # Убираем полностью пустые строки
    df = df.dropna(how="all").copy()
    df["branch_code"] = branch_code
    df["source_file"] = file_path.name
    return df


def load_all_branches(master_csv: Path, exports_dir: Path, prefix: str = "w43_") -> tuple[pd.DataFrame, pd.DataFrame]:
    """Загружает все выгрузки по реестру branches_master.csv и формирует таблицу контроля полноты."""
    master = pd.read_csv(master_csv, sep=";", encoding="utf-8-sig")
    frames: list[pd.DataFrame] = []
    statuses: list[BranchFileStatus] = []

    for row in master.itertuples(index=False):
        code = str(row.branch_code).strip().lower()
        candidates = [
            exports_dir / f"{prefix}{code}.xlsx",
            exports_dir / f"{prefix}{code}.csv",
        ]
        found = next((p for p in candidates if p.exists()), None)
        if found is None:
            statuses.append(
                BranchFileStatus(
                    branch_code=code,
                    branch_name=row.branch_name,
                    region=row.region,
                    expected_format=row.expected_format,
                    file_name="—",
                    status="ПРОПАЛ ФАЙЛ",
                    raw_rows=0,
                )
            )
            continue

        raw_df = read_single_export(found, branch_code=code)
        if raw_df.empty:
            statuses.append(
                BranchFileStatus(
                    branch_code=code,
                    branch_name=row.branch_name,
                    region=row.region,
                    expected_format=row.expected_format,
                    file_name=found.name,
                    status="ПУСТОЙ ФАЙЛ",
                    raw_rows=0,
                )
            )
            continue

        frames.append(raw_df)
        statuses.append(
            BranchFileStatus(
                branch_code=code,
                branch_name=row.branch_name,
                region=row.region,
                expected_format=row.expected_format,
                file_name=found.name,
                status="OK",
                raw_rows=len(raw_df),
            )
        )

    combined_raw = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    status_df = pd.DataFrame([s.__dict__ for s in statuses])
    return combined_raw, status_df
