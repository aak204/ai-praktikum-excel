"""Детерминированный генератор учебных датасетов для обоих курсов серии «ИИ-практикум».

Учебный стенд: торговая сеть «Вектор-Снаб» (оптово-розничные поставки комплектующих).
Никаких выдуманных клиентов — это синтетический инженерный стенд с воспроизводимыми бизнес-ловушками.

Запуск:
    python scripts/generate_datasets.py
"""
from __future__ import annotations

import csv
import json
import random
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parent.parent

# ==============================================================================
# Бизнес-правило оптовой скидки (единое для обоих курсов):
#   Если количество товара (qty) >= 100 шт -> скидка 10% (0.10)
#   Если количество товара (qty) < 100 шт  -> скидка 0%  (0.00)
#   Итоговая сумма = round(qty * unit_price * (1 - discount), 2)
# ==============================================================================

WHOLESALE_THRESHOLD = 100
WHOLESALE_DISCOUNT = 0.10


def calc_expected_total(qty: int, price: float) -> tuple[float, float]:
    discount = WHOLESALE_DISCOUNT if qty >= WHOLESALE_THRESHOLD else 0.0
    total = round(qty * price * (1.0 - discount), 2)
    return discount, total


def generate_course1_magnet() -> dict[str, Any]:
    """Генерирует учебный стенд для Курса №1 (Магнит, неделя W42, 4 филиала)."""
    data_dir = ROOT / "course1_magnet" / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    # 1. Реестр ожидаемых филиалов (kzn специально отсутствует среди файлов!)
    registry_path = data_dir / "branches_registry.csv"
    registry_rows = [
        {"branch_code": "msk", "branch_name": "Москва", "manager": "Иванова Е.С.", "expected_file": "filial_msk.xlsx"},
        {"branch_code": "spb", "branch_name": "Санкт-Петербург", "manager": "Петров А.В.", "expected_file": "filial_spb.xlsx"},
        {"branch_code": "ekb", "branch_name": "Екатеринбург", "manager": "Сидорова О.Н.", "expected_file": "filial_ekb.xlsx"},
        {"branch_code": "kzn", "branch_name": "Казань", "manager": "Хабибуллин Р.М.", "expected_file": "filial_kzn.xlsx"},
    ]
    with registry_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["branch_code", "branch_name", "manager", "expected_file"], delimiter=";")
        writer.writeheader()
        writer.writerows(registry_rows)

    # 2. filial_msk.xlsx
    # Ловушки:
    # - Объединённая шапка в строках 1-3, реальные заголовки в строке 4
    # - Лишние пробелы и строковый формат части чисел
    # - Точный дубль заказа MSK-1003
    # - ЛОВУШКА №1 (Порог скидки 99 vs 100):
    #     Заказ MSK-1004: qty = 99, price = 1200 -> скидка 0%, сумма = 118 800.00 (в файле верно)
    #     Заказ MSK-1005: qty = 100, price = 1500 -> по регламенту скидка 10% (135 000.00),
    #     НО в Excel-формуле менеджер написал `>100` вместо `>=100`, поэтому посчиталось 150 000.00!
    #     Переплата/ошибка = +15 000.00 руб!
    wb_msk = openpyxl.Workbook()
    ws = wb_msk.active
    ws.title = "Выгрузка_МСК"

    ws.merge_cells("A1:G1")
    ws["A1"] = "ООО «Вектор-Снаб» — Оперативный реестр отгрузок (Москва, неделя W42)"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True)
    ws.merge_cells("A2:G2")
    ws["A2"] = "Выгружено из учётной базы. Внимание: оптовая скидка 10% действует от 100 шт включительно."
    ws["A2"].font = Font(name="Calibri", size=10, italic=True)
    # Строка 3 пустая — классический сдвиг шапки на строку 4!

    headers = ["  Номер заказа ", "Дата", "Товар", "Кол-во", "Цена, руб", "Скидка", "Сумма к оплате"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")

    msk_orders = [
        # (order_id, date_str, product, qty, price, formula_bug)
        ("MSK-1001", "12.10.2026", "  Кабель ВВГнг 3х2.5  ", 50, 120, False),
        ("MSK-1002", "12.10.2026", "Автомат 16А", 120, 450, False),
        ("MSK-1003", "13.10.2026", "Розетка двойная IP44", 40, "320,50", False),
        ("MSK-1003", "13.10.2026", "Розетка двойная IP44", 40, "320,50", False),  # точный дубль!
        ("MSK-1004", "14.10.2026", "Щит распределительный 24M", 99, 1200, False),  # граница 99 шт -> 0%
        ("MSK-1005", "14.10.2026", "Датчик движения Pro", 100, 1500, True),  # ЛОВУШКА №1: qty=100, в файле 0% вместо 10%!
        ("MSK-1006", "15.10.2026", "Светильник LED 36W", 200, "1 100", False),
        ("MSK-1007", "16.10.2026", "Клеммник WAGO 3-конт (уп.)", 80, 650, False),
    ]

    for idx, (oid, dt, prod, qty, price, is_bug) in enumerate(msk_orders, start=5):
        price_num = float(str(price).replace(" ", "").replace(",", "."))
        if is_bug:
            # Ошибочная логика `qty > 100` вместо `qty >= 100`
            disc = 0.10 if qty > 100 else 0.0
        else:
            disc = 0.10 if qty >= 100 else 0.0
        reported_sum = round(qty * price_num * (1 - disc), 2)

        ws.cell(row=idx, column=1, value=oid)
        ws.cell(row=idx, column=2, value=dt)
        ws.cell(row=idx, column=3, value=prod)
        ws.cell(row=idx, column=4, value=qty)
        ws.cell(row=idx, column=5, value=price)  # специально оставляем строковые числа в 2 строках
        ws.cell(row=idx, column=6, value=disc)
        ws.cell(row=idx, column=7, value=reported_sum)

    # Строка "Итого" внизу файла (частая причина задвоения при наивном чтении!)
    total_row = 5 + len(msk_orders)
    ws.cell(row=total_row, column=1, value="ИТОГО ПО ФИЛИАЛУ:")
    ws.cell(row=total_row, column=4, value=f"=SUM(D5:D{total_row - 1})")
    ws.cell(row=total_row, column=7, value=f"=SUM(G5:G{total_row - 1})")
    ws.cell(row=total_row, column=1).font = Font(bold=True)
    ws.cell(row=total_row, column=7).font = Font(bold=True)

    wb_msk.save(data_dir / "filial_msk.xlsx")

    # 3. filial_spb.xlsx
    # Ловушки:
    # - Другое название листа: "Отгрузки" (первый лист "Справка" вообще без данных!)
    # - Шапка в строке 3
    # - ЛОВУШКА №2 (Ручная правка суммы поверх формулы):
    #     Заказ SPB-2004: qty = 60, price = 2400 -> 144 000.00,
    #     НО менеджер руками вбил 120 000.00 (занижение на 24 000.00 руб!)
    wb_spb = openpyxl.Workbook()
    ws_info = wb_spb.active
    ws_info.title = "Справка"
    ws_info["A1"] = "Филиал: Санкт-Петербург"
    ws_info["A2"] = "Данные находятся на листе «Отгрузки»"

    ws_spb = wb_spb.create_sheet("Отгрузки")
    ws_spb.merge_cells("A1:G1")
    ws_spb["A1"] = "Отгрузки Санкт-Петербург — W42"
    ws_spb["A1"].font = Font(bold=True, size=12)

    spb_headers = ["Номер заказа", "Дата", "Товар", "Кол-во", "Цена, руб", "Скидка", "Сумма к оплате"]
    for col_idx, h in enumerate(spb_headers, start=1):
        c = ws_spb.cell(row=3, column=col_idx, value=h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")

    spb_orders = [
        ("SPB-2001", "2026-10-12", "Автомат 16А", 150, 450, 0.10, 60750.00),
        ("SPB-2002", "2026-10-13", "Кабель ВВГнг 3х2.5", 100, 120, 0.10, 10800.00),
        ("SPB-2003", "2026-10-14", "Светильник LED 36W", 75, "1\u00a0100", 0.00, 82500.00),  # неразрывный пробел!
        ("SPB-2004", "2026-10-15", "Стабилизатор 5кВА", 60, 2400, 0.00, 120000.00),  # ЛОВУШКА №2: должно быть 144 000.00 (-24 000 руб!)
        ("SPB-2005", "2026-10-16", "Розетка двойная IP44", 110, 320, 0.10, 31680.00),
    ]
    for idx, row_vals in enumerate(spb_orders, start=4):
        for col_idx, val in enumerate(row_vals, start=1):
            ws_spb.cell(row=idx, column=col_idx, value=val)

    wb_spb.save(data_dir / "filial_spb.xlsx")

    # 4. filial_ekb.xlsx — пустая выгрузка (шапка есть, строк с данными 0!)
    wb_ekb = openpyxl.Workbook()
    ws_ekb = wb_ekb.active
    ws_ekb.title = "Выгрузка_ЕКБ"
    ws_ekb["A1"] = "Екатеринбург — W42 (отгрузок не было)"
    for col_idx, h in enumerate(spb_headers, start=1):
        ws_ekb.cell(row=2, column=col_idx, value=h).font = Font(bold=True)
    wb_ekb.save(data_dir / "filial_ekb.xlsx")

    # Подсчёт точных эталонных цифр для Курса №1
    msk_clean_rows = [
        ("MSK-1001", 50, 120.0),
        ("MSK-1002", 120, 450.0),
        ("MSK-1003", 40, 320.5),
        ("MSK-1004", 99, 1200.0),
        ("MSK-1005", 100, 1500.0),
        ("MSK-1006", 200, 1100.0),
        ("MSK-1007", 80, 650.0),
    ]
    msk_clean_total = sum(calc_expected_total(q, p)[1] for _, q, p in msk_clean_rows)
    spb_clean_rows = [
        ("SPB-2001", 150, 450.0),
        ("SPB-2002", 100, 120.0),
        ("SPB-2003", 75, 1100.0),
        ("SPB-2004", 60, 2400.0),
        ("SPB-2005", 110, 320.0),
    ]
    spb_clean_total = sum(calc_expected_total(q, p)[1] for _, q, p in spb_clean_rows)

    return {
        "msk_header_row": 4,
        "msk_unique_orders": len(msk_clean_rows),
        "msk_duplicate_order": "MSK-1003",
        "trap1_order": "MSK-1005",
        "trap1_diff_rub": 15000.0,  # 150 000 - 135 000
        "trap2_order": "SPB-2004",
        "trap2_diff_rub": 24000.0,  # 144 000 - 120 000
        "empty_branch": "ekb",
        "missing_branch": "kzn",
        "msk_clean_total": round(msk_clean_total, 2),
        "spb_clean_total": round(spb_clean_total, 2),
        "grand_clean_total": round(msk_clean_total + spb_clean_total, 2),
    }


def generate_course2_flagship() -> dict[str, Any]:
    """Генерирует учебный стенд для Курса №2 (Флагман, неделя W43, 12 филиалов)."""
    data_dir = ROOT / "course2_flagship" / "data"
    raw_dir = data_dir / "exports_w43"
    raw_dir.mkdir(parents=True, exist_ok=True)

    # Очистим старые файлы, чтобы повторный запуск был идемпотентным
    for old_file in raw_dir.glob("*"):
        if old_file.is_file():
            old_file.unlink()

    branches = [
        {"branch_code": "msk", "branch_name": "Москва", "region": "Центр", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},
        {"branch_code": "spb", "branch_name": "Санкт-Петербург", "region": "Северо-Запад", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},
        {"branch_code": "ekb", "branch_name": "Екатеринбург", "region": "Урал", "format": "csv", "encoding": "cp1251", "delim": ";"},
        {"branch_code": "kzn", "branch_name": "Казань", "region": "Поволжье", "format": "csv", "encoding": "utf-8-sig", "delim": ","},
        {"branch_code": "nsk", "branch_name": "Новосибирск", "region": "Сибирь", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},
        {"branch_code": "krd", "branch_name": "Краснодар", "region": "Юг", "format": "csv", "encoding": "cp1251", "delim": ";"},
        {"branch_code": "nnv", "branch_name": "Нижний Новгород", "region": "Поволжье", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},
        {"branch_code": "rst", "branch_name": "Ростов-на-Дону", "region": "Юг", "format": "csv", "encoding": "utf-8-sig", "delim": ";"},
        {"branch_code": "ufa", "branch_name": "Уфа", "region": "Поволжье", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},
        {"branch_code": "prm", "branch_name": "Пермь", "region": "Урал", "format": "csv", "encoding": "cp1251", "delim": ","},
        {"branch_code": "vrn", "branch_name": "Воронеж", "region": "Центр", "format": "xlsx", "encoding": "n/a", "delim": "n/a"},      # ПУСТОЙ ФАЙЛ (0 строк)
        {"branch_code": "smr", "branch_name": "Самара", "region": "Поволжье", "format": "csv", "encoding": "cp1251", "delim": ";"},    # ПРОПАВШИЙ ФАЙЛ (нет в папке)
    ]

    master_path = data_dir / "branches_master.csv"
    with master_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["branch_code", "branch_name", "region", "expected_format"], delimiter=";")
        writer.writeheader()
        for b in branches:
            writer.writerow({
                "branch_code": b["branch_code"],
                "branch_name": b["branch_name"],
                "region": b["region"],
                "expected_format": b["format"],
            })

    sku_catalog = [
        ("SKU-01", "Кабель ВВГнг 3х2.5", "Кабель", 120.0),
        ("SKU-02", "Автомат 16А", "Автоматика", 450.0),
        ("SKU-03", "Розетка двойная IP44", "Фурнитура", 320.0),
        ("SKU-04", "Щит распределительный 24M", "Щиты", 1250.0),
        ("SKU-05", "Датчик движения Pro", "Автоматика", 1500.0),
        ("SKU-06", "Светильник LED 36W", "Свет", 1100.0),
        ("SKU-07", "Клеммник WAGO 3-конт (уп.)", "Расходники", 650.0),
        ("SKU-08", "Стабилизатор 5кВА", "Силовое", 2400.0),
    ]

    rng = random.Random(20261019)  # фиксированный seed для 100% воспроизводимости
    week_start = date(2026, 10, 19)  # W43: 19–25 октября 2026

    # Набор детерминированных ловушек, равномерно встроенных в 10 активных филиалов
    # - exact_duplicate: точная копия заказа (удаляется автоматически)
    # - conflict_duplicate: один order_id, но разные суммы -> идёт на лист «На проверку»
    # - threshold_bug: qty == 100, но скидка посчитана 0% -> идёт на лист «На проверку»
    # - arithmetic_bug: ручная правка суммы -> идёт на лист «На проверку»
    # - bad_price: отрицательная или нулевая цена -> идёт на лист «На проверку»
    # - return_row: валидный возврат (qty < 0, price > 0, sum = qty * price < 0, скидка 0%) -> учитывается в возвратах и чистой выручке!

    stats = {
        "branches_expected": 12,
        "branches_with_data": 10,
        "empty_branch": "vrn",
        "missing_branch": "smr",
        "clean_orders_count": 0,
        "issue_rows_count": 0,
        "exact_duplicates_dropped": 0,
        "returns_count": 0,
        "clean_net_revenue": 0.0,
    }

    def fmt_date(d: date, style: str) -> Any:
        if style == "iso":
            return d.strftime("%Y-%m-%d")
        if style == "ru":
            return d.strftime("%d.%m.%Y")
        if style == "slash":
            return d.strftime("%d/%m/%y")
        if style == "excel_serial":
            # Excel 1900 date serial (Windows): days since 1899-12-30
            return (d - date(1899, 12, 30)).days
        return d.strftime("%Y-%m-%d")

    date_styles = ["ru", "iso", "slash", "excel_serial"]

    for b_idx, b in enumerate(branches):
        code = b["branch_code"]
        if code == "smr":
            # Самара — пропавший файл (намеренно не создаём!)
            continue

        if code == "vrn":
            # Воронеж — пустой Excel-файл (только шапка, 0 строк данных)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Выгрузка"
            ws["A1"] = "Филиал Воронеж — неделя W43 (нет продаж)"
            for c_i, h in enumerate(["Номер заказа", "Дата", "SKU", "Товар", "Кол-во", "Цена", "Скидка", "Сумма"], start=1):
                ws.cell(row=3, column=c_i, value=h).font = Font(bold=True)
            wb.save(raw_dir / "w43_vrn.xlsx")
            continue

        # Генерируем 14 базовых чистых заказов на филиал
        rows_raw: list[dict[str, Any]] = []
        seq = 1
        for _ in range(14):
            oid = f"{code.upper()}-43{seq:03d}"
            seq += 1
            d = week_start + timedelta(days=rng.randint(0, 6))
            sku, name, _cat, base_price = rng.choice(sku_catalog)
            qty = rng.choice([15, 25, 40, 60, 85, 99, 100, 120, 150, 200])
            disc, total = calc_expected_total(qty, base_price)

            # Грязное форматирование имени и чисел (но валидные данные!)
            dirty_name = f"  {name}  " if seq % 3 == 0 else name
            d_style = date_styles[(b_idx + seq) % (4 if b["format"] == "xlsx" else 3)]
            rows_raw.append({
                "order_id": oid,
                "order_date": fmt_date(d, d_style),
                "sku": sku,
                "product": dirty_name,
                "qty": qty,
                "price": base_price,
                "discount": disc,
                "reported_total": total,
                "kind": "clean",
            })
            stats["clean_orders_count"] += 1
            stats["clean_net_revenue"] = round(stats["clean_net_revenue"] + total, 2)

        # Специальные кейсы по филиалам:
        # 1) Точный дубль в msk, ekb, nsk, rst, prm (5 филиалов)
        if code in {"msk", "ekb", "nsk", "rst", "prm"}:
            dup = dict(rows_raw[2])
            dup["kind"] = "exact_dup"
            rows_raw.append(dup)
            stats["exact_duplicates_dropped"] += 1

        # 2) Конфликтный дубль (один ID, разные суммы) в spb и krd (2 случая -> 4 строки на проверку, или 2 конфликта)
        #    При конфликтном дубле ОБЕ строки с этим order_id отправляются на лист «На проверку» и исключаются из чистой сводки!
        if code in {"spb", "krd"}:
            oid = f"{code.upper()}-43901"
            d = week_start + timedelta(days=2)
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "ru"), "sku": "SKU-04",
                "product": "Щит распределительный 24M", "qty": 20, "price": 1250.0,
                "discount": 0.0, "reported_total": 25000.0, "kind": "conflict_dup",
            })
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "ru"), "sku": "SKU-04",
                "product": "Щит распределительный 24M", "qty": 20, "price": 1250.0,
                "discount": 0.0, "reported_total": 27500.0, "kind": "conflict_dup",
            })
            stats["issue_rows_count"] += 2

        # 3) Ошибка порога скидки 99 vs 100 в msk, kzn, nnv (3 случая)
        if code in {"msk", "kzn", "nnv"}:
            oid = f"{code.upper()}-43902"
            d = week_start + timedelta(days=3)
            # qty=100, price=1500 -> должно быть 135 000 (скидка 10%), в файле 150 000 (скидка 0%)
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "iso"), "sku": "SKU-05",
                "product": "Датчик движения Pro", "qty": 100, "price": 1500.0,
                "discount": 0.0, "reported_total": 150000.0, "kind": "threshold_bug",
            })
            stats["issue_rows_count"] += 1

        # 4) Ошибка ручной правки арифметики в spb, ekb, ufa (3 случая)
        if code in {"spb", "ekb", "ufa"}:
            oid = f"{code.upper()}-43903"
            d = week_start + timedelta(days=4)
            # qty=50, price=2400 -> должно быть 120 000, в файле 108 000
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "ru"), "sku": "SKU-08",
                "product": "Стабилизатор 5кВА", "qty": 50, "price": 2400.0,
                "discount": 0.0, "reported_total": 108000.0, "kind": "arithmetic_bug",
            })
            stats["issue_rows_count"] += 1

        # 5) Битая отрицательная цена в nsk и rst (2 случая)
        if code in {"nsk", "rst"}:
            oid = f"{code.upper()}-43904"
            d = week_start + timedelta(days=5)
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "ru"), "sku": "SKU-06",
                "product": "Светильник LED 36W", "qty": 10, "price": -1100.0,
                "discount": 0.0, "reported_total": -11000.0, "kind": "bad_price",
            })
            stats["issue_rows_count"] += 1

        # 6) Легальные возвраты (qty < 0, price > 0, discount == 0, sum == qty * price) в msk, kzn, prm (3 случая)
        if code in {"msk", "kzn", "prm"}:
            oid = f"{code.upper()}-43905"
            d = week_start + timedelta(days=5)
            ret_total = round(-5 * 1100.0, 2)
            rows_raw.append({
                "order_id": oid, "order_date": fmt_date(d, "iso"), "sku": "SKU-06",
                "product": "Светильник LED 36W", "qty": -5, "price": 1100.0,
                "discount": 0.0, "reported_total": ret_total, "kind": "return",
            })
            stats["returns_count"] += 1
            stats["clean_orders_count"] += 1
            stats["clean_net_revenue"] = round(stats["clean_net_revenue"] + ret_total, 2)

        # Записываем в формат конкретного филиала с типичной грязью
        if b["format"] == "xlsx":
            wb = openpyxl.Workbook()
            if code in {"spb", "ufa"}:
                ws0 = wb.active
                ws0.title = "Инструкция"
                ws0["A1"] = f"Служебная вкладка филиала {b['branch_name']}"
                ws = wb.create_sheet("Отгрузки")
            else:
                ws = wb.active
                ws.title = f"Данные_{code.upper()}"

            # Сдвигаем шапку на разную строку (3 или 4) + merged title
            header_row = 4 if code in {"msk", "nsk"} else 3
            ws.merge_cells("A1:H1")
            ws["A1"] = f"Вектор-Снаб | {b['branch_name']} | Неделя W43"
            ws["A1"].font = Font(bold=True, size=12)

            hdrs = [" Номер заказа ", "Дата", "SKU", "Товар", "Кол-во", "Цена, руб", "Скидка", "Сумма"]
            for c_i, h in enumerate(hdrs, start=1):
                cell = ws.cell(row=header_row, column=c_i, value=h)
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")

            for r_offset, r in enumerate(rows_raw, start=1):
                row_num = header_row + r_offset
                price_val: Any = r["price"]
                total_val: Any = r["reported_total"]
                # В части строк пишем числа текстом с пробелом и запятой
                if r_offset % 4 == 0 and r["price"] > 0:
                    price_val = f"{r['price']:,.2f}".replace(",", "\u00a0").replace(".", ",")
                if r_offset % 5 == 0 and r["reported_total"] > 0:
                    total_val = f"{r['reported_total']:,.2f} ₽".replace(",", " ").replace(".", ",")

                ws.cell(row=row_num, column=1, value=r["order_id"])
                ws.cell(row=row_num, column=2, value=r["order_date"])
                ws.cell(row=row_num, column=3, value=r["sku"])
                ws.cell(row=row_num, column=4, value=r["product"])
                ws.cell(row=row_num, column=5, value=r["qty"])
                ws.cell(row=row_num, column=6, value=price_val)
                ws.cell(row=row_num, column=7, value=r["discount"])
                ws.cell(row=row_num, column=8, value=total_val)

            # Добавляем строку ИТОГО внизу для msk и nnv (чтобы пайплайн умел её отсекать!)
            if code in {"msk", "nnv"}:
                tot_r = header_row + len(rows_raw) + 1
                ws.cell(row=tot_r, column=1, value="ИТОГО:")
                ws.cell(row=tot_r, column=8, value=f"=SUM(H{header_row + 1}:H{tot_r - 1})")

            wb.save(raw_dir / f"w43_{code}.xlsx")
        else:
            # CSV с разной кодировкой и разделителями
            csv_path = raw_dir / f"w43_{code}.csv"
            delim = b["delim"]
            enc = b["encoding"]
            hdrs = ["Номер заказа", "Дата", "SKU", "Товар", "Кол-во", "Цена", "Скидка", "Сумма"]
            with csv_path.open("w", encoding=enc, newline="") as f:
                writer = csv.writer(f, delimiter=delim)
                writer.writerow(hdrs)
                for r_offset, r in enumerate(rows_raw, start=1):
                    price_str = f"{r['price']:.2f}".replace(".", ",") if delim == ";" else f"{r['price']:.2f}"
                    total_str = f"{r['reported_total']:.2f}".replace(".", ",") if delim == ";" else f"{r['reported_total']:.2f}"
                    if r_offset % 5 == 0 and r["reported_total"] > 0 and delim == ";":
                        total_str = f"{r['reported_total']:,.2f}".replace(",", " ").replace(".", ",") + " руб."
                    writer.writerow([
                        r["order_id"],
                        r["order_date"],
                        r["sku"],
                        r["product"],
                        r["qty"],
                        price_str,
                        f"{r['discount']:.2f}".replace(".", ",") if delim == ";" else f"{r['discount']:.2f}",
                        total_str,
                    ])

    return stats


def main() -> None:
    c1 = generate_course1_magnet()
    c2 = generate_course2_flagship()
    manifest = {"course1_magnet": c1, "course2_flagship": c2}
    out = ROOT / "scripts" / "ground_truth_manifest.json"
    out.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print("Generated all datasets successfully!")
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
