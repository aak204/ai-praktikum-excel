"""Точка входа боевого конвейера Курса №2: сборка еженедельного отчёта по 12 филиалам."""
from __future__ import annotations

import argparse
from pathlib import Path
import sys

# Позволяет запускать скрипт из любой директории
SOLUTIONS_DIR = Path(__file__).resolve().parent
if str(SOLUTIONS_DIR) not in sys.path:
    sys.path.insert(0, str(SOLUTIONS_DIR))

from src.cleaner import clean_and_deduplicate
from src.loader import load_all_branches
from src.reporter import write_executive_workbook
from src.validator import validate_orders


def run_pipeline(data_dir: Path, output_path: Path, prefix: str = "w43_") -> dict:
    master_csv = data_dir / "branches_master.csv"
    exports_dir = data_dir / "exports_w43"

    raw_df, status_df = load_all_branches(master_csv, exports_dir, prefix=prefix)
    ready_df, conflict_df, exact_dropped = clean_and_deduplicate(raw_df)
    clean_df, issues_df = validate_orders(ready_df, conflict_df)
    saved_file = write_executive_workbook(
        clean_df=clean_df,
        issues_df=issues_df,
        status_df=status_df,
        exact_dropped=exact_dropped,
        output_path=output_path,
    )

    missing = sorted(status_df.loc[status_df["status"] == "ПРОПАЛ ФАЙЛ", "branch_code"].tolist())
    empty = sorted(status_df.loc[status_df["status"] == "ПУСТОЙ ФАЙЛ", "branch_code"].tolist())

    return {
        "output_file": saved_file,
        "clean_orders": len(clean_df),
        "returns_count": int(clean_df["is_return"].sum()) if not clean_df.empty else 0,
        "issue_rows": len(issues_df),
        "exact_dropped": exact_dropped,
        "net_revenue": round(float(clean_df["expected_total"].sum()), 2) if not clean_df.empty else 0.0,
        "missing_branches": missing,
        "empty_branches": empty,
    }


def main() -> None:
    course_root = SOLUTIONS_DIR.parent
    parser = argparse.ArgumentParser(description="Сборка еженедельного отчёта «Вектор-Снаб» (W43)")
    parser.add_argument("--data-dir", type=Path, default=course_root / "data")
    parser.add_argument("--output", type=Path, default=course_root / "output" / "weekly_report_W43.xlsx")
    args = parser.parse_args()

    result = run_pipeline(args.data_dir, args.output)
    print("=== ГОТОВО: ЕЖЕНЕДЕЛЬНЫЙ ОТЧЁТ W43 ===")
    print(f"Чистых строк:          {result['clean_orders']} (включая возвратов: {result['returns_count']})")
    print(f"Чистая выручка:        {result['net_revenue']:,.2f} ₽")
    print(f"Спорных строк:         {result['issue_rows']} (лист «На проверку»)")
    print(f"Удалено точных дублей: {result['exact_dropped']}")
    print(f"Пустые филиалы:        {', '.join(result['empty_branches']) or 'нет'}")
    print(f"Пропавшие филиалы:     {', '.join(result['missing_branches']) or 'нет'}")
    print(f"Итоговый файл:         {result['output_file']}")


if __name__ == "__main__":
    main()
