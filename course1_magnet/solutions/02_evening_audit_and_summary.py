"""Эталонное решение Курса №1 (Модуль 2–3): очистка, поиск 2 денежных ловушек и итоговая сводка."""
from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import pandas as pd

DATA_DIR = Path(__file__).resolve().parent.parent / "data"
OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"


def parse_ru_number(val: object) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val).replace("\u00a0", "").replace(" ", "").replace("₽", "").replace("руб.", "").replace(",", ".").strip()
    cleaned = re.sub(r"[^0-9.\-]", "", cleaned)
    return float(cleaned) if cleaned else 0.0


def find_sheet_and_header(xlsx_path: Path, marker: str = "Номер заказа") -> tuple[str, int]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    for name in wb.sheetnames:
        ws = wb[name]
        for row_idx in range(1, min(ws.max_row, 20) + 1):
            vals = [str(c.value).strip() if c.value is not None else "" for c in ws[row_idx]]
            if any(marker in v for v in vals):
                return name, row_idx
    raise ValueError(f"В файле {xlsx_path.name} не найдена строка заголовков с «{marker}»")


def load_branch_excel(xlsx_path: Path, branch_code: str) -> pd.DataFrame:
    sheet, header_row = find_sheet_and_header(xlsx_path)
    df = pd.read_excel(xlsx_path, sheet_name=sheet, header=header_row - 1)
    df.columns = [str(c).strip() for c in df.columns]

    rename_map = {
        "Номер заказа": "order_id",
        "Дата": "order_date",
        "Товар": "product",
        "Кол-во": "qty",
        "Цена, руб": "price",
        "Скидка": "reported_discount",
        "Сумма к оплате": "reported_total",
    }
    df = df.rename(columns=rename_map)

    if df.empty:
        df["branch"] = pd.Series(dtype="str")
        return df

    # Убираем пустые строки и служебную строку ИТОГО
    df["order_id"] = df["order_id"].astype(str).str.strip()
    df = df[~df["order_id"].str.upper().str.startswith("ИТОГО")].copy()
    df = df[df["order_id"].ne("") & df["order_id"].ne("nan")].copy()

    df["product"] = df["product"].astype(str).str.strip()
    df["qty"] = df["qty"].apply(parse_ru_number).astype(int)
    df["price"] = df["price"].apply(parse_ru_number)
    df["reported_discount"] = df["reported_discount"].apply(parse_ru_number)
    df["reported_total"] = df["reported_total"].apply(parse_ru_number)
    df["branch"] = branch_code
    return df


def run_evening_audit(data_dir: Path = DATA_DIR) -> dict:
    registry = pd.read_csv(data_dir / "branches_registry.csv", sep=";", encoding="utf-8-sig")

    frames = []
    branch_statuses = []
    missing_branches = []
    empty_branches = []

    for row in registry.itertuples(index=False):
        fpath = data_dir / row.expected_file
        if not fpath.exists():
            missing_branches.append(row.branch_code)
            branch_statuses.append({"branch_code": row.branch_code, "branch_name": row.branch_name, "status": "ПРОПАЛ ФАЙЛ", "rows": 0})
            continue
        bdf = load_branch_excel(fpath, row.branch_code)
        if bdf.empty:
            empty_branches.append(row.branch_code)
            branch_statuses.append({"branch_code": row.branch_code, "branch_name": row.branch_name, "status": "ПУСТОЙ ФАЙЛ", "rows": 0})
            continue
        frames.append(bdf)
        branch_statuses.append({"branch_code": row.branch_code, "branch_name": row.branch_name, "status": "OK", "rows": len(bdf)})

    all_df = pd.concat(frames, ignore_index=True)

    # Удаляем точные дубли заказов
    before_dedup = len(all_df)
    all_df = all_df.drop_duplicates(subset=["order_id", "product", "qty", "price", "reported_total"]).copy()
    duplicates_removed = before_dedup - len(all_df)

    # Пересчитываем по регламенту: скидка 10% от 100 шт включительно
    all_df["expected_discount"] = all_df["qty"].apply(lambda q: 0.10 if q >= 100 else 0.0)
    all_df["expected_total"] = (all_df["qty"] * all_df["price"] * (1.0 - all_df["expected_discount"])).round(2)
    all_df["diff_rub"] = (all_df["reported_total"] - all_df["expected_total"]).round(2)

    traps = all_df[all_df["diff_rub"].abs() > 0.01].copy()

    summary_by_branch = (
        all_df.groupby("branch", as_index=False)
        .agg(orders=("order_id", "count"), clean_revenue=("expected_total", "sum"), reported_revenue=("reported_total", "sum"))
    )

    return {
        "all_df": all_df,
        "traps": traps,
        "summary_by_branch": summary_by_branch,
        "branch_statuses": pd.DataFrame(branch_statuses),
        "missing_branches": missing_branches,
        "empty_branches": empty_branches,
        "duplicates_removed": duplicates_removed,
        "grand_clean_total": round(float(all_df["expected_total"].sum()), 2),
    }


def save_evening_report(result: dict, out_path: Path) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    summary_df = result["summary_by_branch"]
    total_row = pd.DataFrame(
        [
            {
                "branch": "Итоговая чистая выручка (W42)",
                "orders": int(summary_df["orders"].sum()) if not summary_df.empty else 0,
                "clean_revenue": result["grand_clean_total"],
                "reported_revenue": round(float(summary_df["reported_revenue"].sum()), 2) if not summary_df.empty else 0.0,
            }
        ]
    )
    summary_with_total = pd.concat([summary_df, total_row], ignore_index=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary_with_total.to_excel(writer, sheet_name="Сводка", index=False)
        result["traps"][["branch", "order_id", "product", "qty", "price", "reported_total", "expected_total", "diff_rub"]].to_excel(
            writer, sheet_name="Найдены_ошибки", index=False
        )
        result["branch_statuses"].to_excel(writer, sheet_name="Контроль_филиалов", index=False)

        ws_sum = writer.book["Сводка"]
        bold_font = openpyxl.styles.Font(bold=True)
        for cell in ws_sum[ws_sum.max_row]:
            cell.font = bold_font

        for ws in writer.book.worksheets:
            for col in ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=10)
                ws.column_dimensions[col[0].column_letter].width = max(12, min(max_len + 5, 38))
    return out_path


if __name__ == "__main__":
    res = run_evening_audit()
    report_file = save_evening_report(res, OUTPUT_DIR / "evening_summary_w42.xlsx")
    print(f"Удалено точных дублей: {res['duplicates_removed']}")
    print(f"Пустые филиалы: {res['empty_branches']} | Пропавшие филиалы: {res['missing_branches']}")
    print("\nНайденные денежные ловушки:")
    print(res["traps"][["branch", "order_id", "qty", "reported_total", "expected_total", "diff_rub"]].to_string(index=False))
    print(f"\nИтоговая чистая выручка (W42): {res['grand_clean_total']:,.2f} руб.")
    print(f"Отчёт сохранён: {report_file}")
