"""Комплексные автотесты pytest для конвейера Курса №2 (12 филиалов W43)."""
from __future__ import annotations

import sys
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

COURSE2_ROOT = Path(__file__).resolve().parent.parent
SOLUTIONS_DIR = COURSE2_ROOT / "solutions"
if str(SOLUTIONS_DIR) not in sys.path:
    sys.path.insert(0, str(SOLUTIONS_DIR))

from run_weekly_report import run_pipeline
from src.cleaner import clean_and_deduplicate, parse_mixed_date, parse_number
from src.loader import detect_csv_encoding_and_delim, load_all_branches
from src.validator import expected_discount_for_qty, validate_orders


class TestParsersAndBoundaries:
    @pytest.mark.parametrize(
        "raw,expected",
        [
            ("1 500,50 ₽", 1500.5),
            ("14\u00a0500,00 руб.", 14500.0),
            ("-5 500,00", -5500.0),
            (120, 120.0),
        ],
    )
    def test_parse_number(self, raw, expected):
        assert parse_number(raw) == pytest.approx(expected, abs=1e-6)

    @pytest.mark.parametrize(
        "raw,expected",
        [
            ("2026-10-19", "2026-10-19"),
            ("19.10.2026", "2026-10-19"),
            ("19/10/26", "2026-10-19"),
            (46314, "2026-10-19"),  # Excel serial for 2026-10-19
        ],
    )
    def test_parse_mixed_date(self, raw, expected):
        assert parse_mixed_date(raw) == expected

    @pytest.mark.parametrize(
        "qty,expected_disc",
        [
            (99, 0.0),
            (100, 0.10),
            (101, 0.10),
            (-5, 0.0),
            (1, 0.0),
        ],
    )
    def test_wholesale_discount_boundary_99_vs_100(self, qty, expected_disc):
        assert expected_discount_for_qty(qty) == expected_disc


class TestLoaderAndCompleteness:
    def test_csv_encodings_and_delimiters(self):
        exports = COURSE2_ROOT / "data" / "exports_w43"
        assert detect_csv_encoding_and_delim(exports / "w43_ekb.csv") == ("cp1251", ";")
        assert detect_csv_encoding_and_delim(exports / "w43_kzn.csv") == ("utf-8-sig", ",")
        assert detect_csv_encoding_and_delim(exports / "w43_rst.csv") == ("utf-8-sig", ";")

    def test_branch_completeness_distinguishes_empty_vs_missing(self):
        raw_df, status_df = load_all_branches(
            COURSE2_ROOT / "data" / "branches_master.csv",
            COURSE2_ROOT / "data" / "exports_w43",
        )
        assert len(status_df) == 12
        status_map = dict(zip(status_df["branch_code"], status_df["status"]))
        assert status_map["vrn"] == "ПУСТОЙ ФАЙЛ"
        assert status_map["smr"] == "ПРОПАЛ ФАЙЛ"
        assert sum(v == "OK" for v in status_map.values()) == 10
        assert not raw_df.empty


class TestDeduplicationAndValidation:
    def test_conflict_duplicate_never_silently_dropped(self):
        sample = pd.DataFrame(
            [
                {"branch_code": "spb", "order_id": "SPB-1", "order_date": "2026-10-20", "sku": "SKU-01", "product": "Товар", "qty": 10, "price": 100, "reported_discount": 0.0, "reported_total": 1000, "source_file": "f.xlsx"},
                {"branch_code": "spb", "order_id": "SPB-1", "order_date": "2026-10-20", "sku": "SKU-01", "product": "Товар", "qty": 10, "price": 100, "reported_discount": 0.0, "reported_total": 1200, "source_file": "f.xlsx"},
                {"branch_code": "spb", "order_id": "SPB-2", "order_date": "2026-10-20", "sku": "SKU-01", "product": "Товар", "qty": 10, "price": 100, "reported_discount": 0.0, "reported_total": 1000, "source_file": "f.xlsx"},
                {"branch_code": "spb", "order_id": "SPB-2", "order_date": "2026-10-20", "sku": "SKU-01", "product": "Товар", "qty": 10, "price": 100, "reported_discount": 0.0, "reported_total": 1000, "source_file": "f.xlsx"},
            ]
        )
        ready_df, conflict_df, exact_dropped = clean_and_deduplicate(sample)
        assert exact_dropped == 1
        assert len(ready_df) == 1
        assert len(conflict_df) == 2

    def test_valid_return_passes_while_negative_price_fails(self):
        sample = pd.DataFrame(
            [
                {"branch_code": "msk", "order_id": "RET-1", "order_date": "2026-10-20", "sku": "SKU-06", "product": "LED", "qty": -5, "price": 1100.0, "reported_discount": 0.0, "reported_total": -5500.0, "source_file": "a.xlsx"},
                {"branch_code": "nsk", "order_id": "BAD-1", "order_date": "2026-10-20", "sku": "SKU-06", "product": "LED", "qty": 5, "price": -1100.0, "reported_discount": 0.0, "reported_total": -5500.0, "source_file": "b.xlsx"},
            ]
        )
        clean_df, issues_df = validate_orders(sample, pd.DataFrame())
        assert list(clean_df["order_id"]) == ["RET-1"]
        assert list(issues_df["order_id"]) == ["BAD-1"]


class TestEndToEndPipelineW43:
    def test_full_w43_pipeline_and_excel_output(self, tmp_path):
        out_xlsx = tmp_path / "weekly_report_W43.xlsx"
        res = run_pipeline(COURSE2_ROOT / "data", out_xlsx)

        assert res["clean_orders"] == 143
        assert res["returns_count"] == 3
        assert res["issue_rows"] == 12
        assert res["exact_dropped"] == 5
        assert res["empty_branches"] == ["vrn"]
        assert res["missing_branches"] == ["smr"]
        assert res["net_revenue"] == pytest.approx(11595610.0, abs=0.01)

        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        assert wb.sheetnames == ["Сводка", "По филиалам", "На проверку", "Контроль файлов"]

        ws_br = wb["По филиалам"]
        assert ws_br["A14"].value == "ИТОГО"
        assert ws_br["G14"].value == "=SUM(G2:G13)"
        assert len(ws_br._charts) == 1

        ws_iss = wb["На проверку"]
        assert ws_iss.max_row == 13  # 1 шапка + 12 спорных строк
