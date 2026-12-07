"""Автотесты pytest для Курса №1 (учебный стенд «Вектор-Снаб», W42)."""
from __future__ import annotations

import importlib.util
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"


def _load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    spec.loader.exec_module(mod)
    return mod


mod_inspect = _load_module("inspect_mod", ROOT / "solutions" / "01_inspect_messy_excel.py")
mod_audit = _load_module("audit_mod", ROOT / "solutions" / "02_evening_audit_and_summary.py")


def test_msk_header_row_is_4():
    info = mod_inspect.inspect_excel(DATA_DIR / "filial_msk.xlsx")
    assert info["sheet"] == "Выгрузка_МСК"
    assert info["header_row"] == 4


def test_spb_finds_correct_data_sheet():
    info = mod_inspect.inspect_excel(DATA_DIR / "filial_spb.xlsx")
    assert info["sheet"] == "Отгрузки"
    assert info["header_row"] == 3


def test_evening_audit_catches_all_traps_and_totals(tmp_path):
    res = mod_audit.run_evening_audit(DATA_DIR)

    assert res["duplicates_removed"] == 1
    assert res["empty_branches"] == ["ekb"]
    assert res["missing_branches"] == ["kzn"]

    msk_rows = res["all_df"][res["all_df"]["branch"] == "msk"]
    assert len(msk_rows) == 7

    # Проверка границы скидки: 99 шт -> 0%, 100 шт -> 10%
    row_99 = msk_rows[msk_rows["order_id"] == "MSK-1004"].iloc[0]
    row_100 = msk_rows[msk_rows["order_id"] == "MSK-1005"].iloc[0]
    assert row_99["expected_discount"] == 0.0
    assert row_100["expected_discount"] == 0.10

    # Проверка двух зашитых денежных ловушек
    traps = res["traps"].set_index("order_id")
    assert set(traps.index) == {"MSK-1005", "SPB-2004"}
    assert traps.loc["MSK-1005", "diff_rub"] == 15000.0
    assert traps.loc["SPB-2004", "diff_rub"] == -24000.0

    # Контрольный чистый итог
    assert res["grand_clean_total"] == 900950.0

    # Проверка генерации итогового Excel-файла и наличия явной строки итога
    out_xlsx = mod_audit.save_evening_report(res, tmp_path / "summary.xlsx")
    assert out_xlsx.exists()

    import openpyxl

    wb = openpyxl.load_workbook(out_xlsx, data_only=True)
    assert "Сводка" in wb.sheetnames
    ws_sum = wb["Сводка"]
    rows = list(ws_sum.iter_rows(values_only=True))
    headers = rows[0]
    branch_idx = headers.index("branch")
    clean_idx = headers.index("clean_revenue")
    total_rows = [r for r in rows[1:] if r[branch_idx] == "Итоговая чистая выручка (W42)"]
    assert len(total_rows) == 1
    assert float(total_rows[0][clean_idx]) == 900950.0
