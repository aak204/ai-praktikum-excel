"""Модуль 4: генерация форматированного Excel-отчёта в openpyxl с графиком и листом «На проверку»."""
from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

RUB_FMT = '#,##0.00" ₽"'
INT_FMT = "#,##0"
PCT_FMT = "0%"


def _autofit_columns(ws: openpyxl.worksheet.worksheet.Worksheet, min_width: int = 12, max_width: int = 44) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            if val.startswith("="):
                val = "12 345 678.00 ₽"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 4, max_width))


def _style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int, col_count: int) -> None:
    ws.row_dimensions[row_idx].height = 24
    for col_idx in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def build_branch_summary(clean_df: pd.DataFrame, status_df: pd.DataFrame) -> pd.DataFrame:
    """Агрегирует чистую выручку, число заказов и возвратов по всем 12 филиалам из справочника."""
    if clean_df.empty:
        agg = pd.DataFrame(columns=["branch_code", "orders_count", "returns_count", "net_revenue"])
    else:
        agg = (
            clean_df.groupby("branch_code", as_index=False)
            .agg(
                orders_count=("order_id", "count"),
                returns_count=("is_return", "sum"),
                net_revenue=("expected_total", "sum"),
            )
        )

    merged = status_df[["branch_code", "branch_name", "region", "status"]].merge(
        agg, on="branch_code", how="left"
    )
    merged["orders_count"] = merged["orders_count"].fillna(0).astype(int)
    merged["returns_count"] = merged["returns_count"].fillna(0).astype(int)
    merged["net_revenue"] = merged["net_revenue"].fillna(0.0).round(2)
    return merged.sort_values(by=["net_revenue", "branch_code"], ascending=[False, True]).reset_index(drop=True)


def build_sku_summary(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Сводка по товарам (SKU): количество, чистая выручка, доля выручки."""
    if clean_df.empty:
        return pd.DataFrame(columns=["sku", "product", "total_qty", "net_revenue", "share"])
    sku_df = (
        clean_df.groupby(["sku", "product"], as_index=False)
        .agg(total_qty=("qty", "sum"), net_revenue=("expected_total", "sum"))
        .sort_values("net_revenue", ascending=False)
        .reset_index(drop=True)
    )
    total_rev = sku_df["net_revenue"].sum()
    sku_df["share"] = (sku_df["net_revenue"] / total_rev).round(4) if total_rev else 0.0
    return sku_df


def write_executive_workbook(
    clean_df: pd.DataFrame,
    issues_df: pd.DataFrame,
    status_df: pd.DataFrame,
    exact_dropped: int,
    output_path: Path,
    report_period: str = "W43 (19–25 октября 2026)",
) -> Path:
    """Создаёт чистовую книгу Excel с 4 листами, формулами итогов и графиком."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    branch_summary = build_branch_summary(clean_df, status_df)
    sku_summary = build_sku_summary(clean_df)

    net_revenue = round(float(clean_df["expected_total"].sum()), 2) if not clean_df.empty else 0.0
    returns_count = int(clean_df["is_return"].sum()) if not clean_df.empty else 0
    ok_branches = int((status_df["status"] == "OK").sum())
    empty_branches = int((status_df["status"] == "ПУСТОЙ ФАЙЛ").sum())
    missing_branches = int((status_df["status"] == "ПРОПАЛ ФАЙЛ").sum())

    # ------------------------------------------------------------------
    # ЛИСТ 1: Сводка
    # ------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "Сводка"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum["A1"] = f"ООО «Вектор-Снаб» — Еженедельный отчёт {report_period}"
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color="1F4E78")

    kpi_rows = [
        ("Показатель", "Значение", "Комментарий"),
        ("Чистая выручка (подтверждена)", net_revenue, "По чистым заказам с учётом возвратов"),
        ("Чистых строк в отчёте", len(clean_df), f"Включая {returns_count} возвратов"),
        ("Спорных строк на проверке", len(issues_df), "Вынесены на лист «На проверку»"),
        ("Удалено точных дублей", exact_dropped, "Очищено автоматически"),
        ("Филиалов получено / пустых / пропало", f"{ok_branches} / {empty_branches} / {missing_branches}", "Детализация на листе «Контроль файлов»"),
    ]
    for r_i, row_vals in enumerate(kpi_rows, start=3):
        for c_i, val in enumerate(row_vals, start=1):
            cell = ws_sum.cell(row=r_i, column=c_i, value=val)
            cell.border = THIN_BORDER
            if r_i == 4 and c_i == 2:
                cell.number_format = RUB_FMT
                cell.font = Font(bold=True, size=12, color="1F4E78")
            elif r_i in (5, 6, 7) and c_i == 2:
                cell.number_format = INT_FMT
                cell.font = Font(bold=True)
            if r_i == 6 and c_i == 2 and len(issues_df) > 0:
                cell.fill = ALERT_FILL
    _style_header_row(ws_sum, row_idx=3, col_count=3)

    # Таблица по SKU ниже KPI
    sku_start_row = 11
    ws_sum.cell(row=sku_start_row - 1, column=1, value="Структура выручки по товарам (SKU)").font = Font(bold=True, size=12)
    sku_headers = ["SKU", "Товар", "Количество, шт", "Чистая выручка", "Доля"]
    for c_i, h in enumerate(sku_headers, start=1):
        ws_sum.cell(row=sku_start_row, column=c_i, value=h)
    _style_header_row(ws_sum, row_idx=sku_start_row, col_count=len(sku_headers))

    for offset, r in enumerate(sku_summary.itertuples(index=False), start=1):
        rr = sku_start_row + offset
        ws_sum.cell(row=rr, column=1, value=r.sku).border = THIN_BORDER
        ws_sum.cell(row=rr, column=2, value=r.product).border = THIN_BORDER
        c_qty = ws_sum.cell(row=rr, column=3, value=int(r.total_qty))
        c_qty.number_format = INT_FMT
        c_qty.border = THIN_BORDER
        c_rev = ws_sum.cell(row=rr, column=4, value=float(r.net_revenue))
        c_rev.number_format = RUB_FMT
        c_rev.border = THIN_BORDER
        c_sh = ws_sum.cell(row=rr, column=5, value=float(r.share))
        c_sh.number_format = PCT_FMT
        c_sh.border = THIN_BORDER

    _autofit_columns(ws_sum)

    # ------------------------------------------------------------------
    # ЛИСТ 2: По филиалам + график BarChart
    # ------------------------------------------------------------------
    ws_br = wb.create_sheet("По филиалам")
    br_headers = ["Код", "Филиал", "Регион", "Статус файла", "Заказов", "Возвратов", "Чистая выручка"]
    for c_i, h in enumerate(br_headers, start=1):
        ws_br.cell(row=1, column=c_i, value=h)
    _style_header_row(ws_br, row_idx=1, col_count=len(br_headers))

    for idx, r in enumerate(branch_summary.itertuples(index=False), start=2):
        vals = [r.branch_code, r.branch_name, r.region, r.status, int(r.orders_count), int(r.returns_count), float(r.net_revenue)]
        for c_i, val in enumerate(vals, start=1):
            cell = ws_br.cell(row=idx, column=c_i, value=val)
            cell.border = THIN_BORDER
            if c_i in (5, 6):
                cell.number_format = INT_FMT
            elif c_i == 7:
                cell.number_format = RUB_FMT
            if c_i == 4:
                if val == "OK":
                    cell.fill = OK_FILL
                elif val == "ПУСТОЙ ФАЙЛ":
                    cell.fill = WARN_FILL
                else:
                    cell.fill = ALERT_FILL

    last_data_row = 1 + len(branch_summary)
    tot_row = last_data_row + 1
    ws_br.cell(row=tot_row, column=1, value="ИТОГО").font = Font(bold=True)
    ws_br.cell(row=tot_row, column=5, value=f"=SUM(E2:E{last_data_row})").number_format = INT_FMT
    ws_br.cell(row=tot_row, column=6, value=f"=SUM(F2:F{last_data_row})").number_format = INT_FMT
    ws_br.cell(row=tot_row, column=7, value=f"=SUM(G2:G{last_data_row})").number_format = RUB_FMT
    for c_i in range(1, len(br_headers) + 1):
        c = ws_br.cell(row=tot_row, column=c_i)
        c.fill = TOTAL_FILL
        c.font = Font(bold=True)
        c.border = THIN_BORDER

    ws_br.freeze_panes = "A2"
    ws_br.auto_filter.ref = f"A1:G{last_data_row}"
    _autofit_columns(ws_br)

    # Столбчатый график по филиалам справа от таблицы
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Чистая выручка по филиалам (W43)"
    chart.y_axis.title = "Рубли"
    chart.x_axis.title = "Филиал"
    data_ref = Reference(ws_br, min_col=7, min_row=1, max_row=last_data_row)
    cats_ref = Reference(ws_br, min_col=2, min_row=2, max_row=last_data_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend = None
    chart.width = 18
    chart.height = 11
    ws_br.add_chart(chart, "I2")

    # ------------------------------------------------------------------
    # ЛИСТ 3: На проверку
    # ------------------------------------------------------------------
    ws_iss = wb.create_sheet("На проверку")
    iss_cols = [
        ("branch_code", "Филиал"),
        ("order_id", "Номер заказа"),
        ("order_date", "Дата"),
        ("sku", "SKU"),
        ("product", "Товар"),
        ("qty", "Кол-во"),
        ("price", "Цена"),
        ("reported_discount", "Скидка в файле"),
        ("reported_total", "Сумма в файле"),
        ("expected_total", "Ожидаемая сумма"),
        ("diff_rub", "Расхождение"),
        ("issue_reason", "Причина проверки"),
        ("source_file", "Файл-источник"),
    ]
    for c_i, (_, title) in enumerate(iss_cols, start=1):
        ws_iss.cell(row=1, column=c_i, value=title)
    _style_header_row(ws_iss, row_idx=1, col_count=len(iss_cols))

    if not issues_df.empty:
        for r_idx, row in enumerate(issues_df.itertuples(index=False), start=2):
            for c_i, (attr, _) in enumerate(iss_cols, start=1):
                val = getattr(row, attr, "")
                cell = ws_iss.cell(row=r_idx, column=c_i, value=val)
                cell.border = THIN_BORDER
                if attr in {"price", "reported_total", "expected_total", "diff_rub"}:
                    cell.number_format = RUB_FMT
                elif attr == "reported_discount":
                    cell.number_format = PCT_FMT
                elif attr == "qty":
                    cell.number_format = INT_FMT
                if attr in {"diff_rub", "issue_reason"}:
                    cell.fill = ALERT_FILL

    ws_iss.freeze_panes = "A2"
    ws_iss.auto_filter.ref = f"A1:M{max(2, len(issues_df) + 1)}"
    _autofit_columns(ws_iss)

    # ------------------------------------------------------------------
    # ЛИСТ 4: Контроль файлов
    # ------------------------------------------------------------------
    ws_ctl = wb.create_sheet("Контроль файлов")
    ctl_cols = [
        ("branch_code", "Код"),
        ("branch_name", "Филиал"),
        ("region", "Регион"),
        ("expected_format", "Ожидаемый формат"),
        ("file_name", "Загруженный файл"),
        ("status", "Статус"),
        ("raw_rows", "Строк в файле"),
    ]
    for c_i, (_, title) in enumerate(ctl_cols, start=1):
        ws_ctl.cell(row=1, column=c_i, value=title)
    _style_header_row(ws_ctl, row_idx=1, col_count=len(ctl_cols))

    for r_idx, row in enumerate(status_df.itertuples(index=False), start=2):
        for c_i, (attr, _) in enumerate(ctl_cols, start=1):
            val = getattr(row, attr)
            cell = ws_ctl.cell(row=r_idx, column=c_i, value=val)
            cell.border = THIN_BORDER
            if attr == "raw_rows":
                cell.number_format = INT_FMT
            if attr == "status":
                if val == "OK":
                    cell.fill = OK_FILL
                elif val == "ПУСТОЙ ФАЙЛ":
                    cell.fill = WARN_FILL
                else:
                    cell.fill = ALERT_FILL

    ws_ctl.freeze_panes = "A2"
    _autofit_columns(ws_ctl)

    wb.save(output_path)
    return output_path
