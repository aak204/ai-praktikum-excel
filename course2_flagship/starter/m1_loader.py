"""Заготовка Модуля 1 (Курс №2): загрузчик CSV (utf-8-sig/cp1251) и кривых Excel."""
from pathlib import Path
import pandas as pd


def detect_csv_encoding_and_delim(csv_path: Path) -> tuple[str, str]:
    # TODO: попробуйте utf-8-sig, затем cp1251; разделитель выберите по числу ';' и ',' в первой строке
    raise NotImplementedError


def load_all_branches(master_csv: Path, exports_dir: Path, prefix: str = "w43_") -> tuple[pd.DataFrame, pd.DataFrame]:
    # TODO: пройдитесь по branches_master.csv и зафиксируйте статус OK / ПУСТОЙ ФАЙЛ / ПРОПАЛ ФАЙЛ
    raise NotImplementedError
