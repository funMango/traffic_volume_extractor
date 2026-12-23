#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""공공데이터.py 단위 테스트."""

from __future__ import annotations

import csv
import importlib.util
import sys
from datetime import date
from pathlib import Path
from typing import Any

import pytest


MODULE_NAME = "public_data_export_under_test"
MODULE_PATH = Path(__file__).resolve().parent / "공공데이터.py"


def _load_module() -> Any:
    existing = sys.modules.get(MODULE_NAME)
    if existing is not None:
        return existing
    spec = importlib.util.spec_from_file_location(MODULE_NAME, MODULE_PATH)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[MODULE_NAME] = module
    spec.loader.exec_module(module)
    return module


public_data = _load_module()


class _FakeCursor:
    def __init__(self, rows: list[tuple[Any, ...]]) -> None:
        self._rows = list(rows)
        self._index = 0
        self.arraysize = 0
        self.last_sql = ""
        self.last_params: dict[str, Any] = {}

    def execute(self, sql: str, params: dict[str, Any] | None = None) -> None:
        self.last_sql = sql
        self.last_params = params or {}
        self._index = 0

    def fetchmany(self, size: int) -> list[tuple[Any, ...]]:
        chunk = self._rows[self._index : self._index + size]
        self._index += len(chunk)
        return chunk

    def fetchall(self) -> list[tuple[Any, ...]]:
        return list(self._rows)


def test_parse_month_and_bounds_and_output_path(tmp_path: Path) -> None:
    month = public_data.parse_month("202610")
    assert month.year == 2026
    assert month.month == 10
    assert month.text == "202610"
    assert public_data.month_bounds(month) == (date(2026, 10, 1), date(2026, 11, 1))
    assert public_data.month_bounds(public_data.parse_month("202612")) == (
        date(2026, 12, 1),
        date(2027, 1, 1),
    )
    assert public_data.output_path_for_month(month, tmp_path) == tmp_path / "202610_공공데이터.csv"

    with pytest.raises(ValueError):
        public_data.parse_month("2026-10")
    with pytest.raises(ValueError):
        public_data.parse_month("202613")


def test_ensure_select_sql_allows_queries_and_blocks_unsafe_sql() -> None:
    public_data._ensure_select_sql(public_data._traffic_query_sql())
    public_data._ensure_select_sql(public_data._traffic_count_sql())

    for bad_sql in [
        "DELETE FROM S_CRSRD_TRF_1HH",
        "UPDATE S_CRSRD_TRF_1HH SET TRF_QNTY = 0",
        "WITH cte AS (SELECT 1 FROM DUAL) SELECT * FROM cte",
        "SELECT 1 FROM DUAL; SELECT 2 FROM DUAL",
    ]:
        with pytest.raises(RuntimeError):
            public_data._ensure_select_sql(bad_sql)


def test_sql_contains_positive_volume_and_min_intersection_filter() -> None:
    for sql in [public_data._traffic_query_sql(), public_data._traffic_count_sql()]:
        assert sql.lstrip().upper().startswith("SELECT")
        assert "HAVING SUM(t.TRF_QNTY) > 0" in sql
        assert "COUNT(*) OVER (PARTITION BY grouped.TRAFFIC_DT)" in sql
        assert ":min_intersections" in sql


def test_write_and_verify_csv_success(tmp_path: Path) -> None:
    output_path = tmp_path / "202610_공공데이터.csv"
    rows = [
        ("2026-10-13 00:00", "교차로A", 120),
        ("2026-10-13 00:00", "교차로B", 85),
        ("2026-10-13 01:00", "교차로A", 60),
        ("2026-10-13 01:00", "교차로B", 45),
    ]
    cursor = _FakeCursor(rows)
    written = public_data._write_csv(
        cursor,
        output_path,
        {
            "date_start": date(2026, 10, 1),
            "date_end_next": date(2026, 11, 1),
            "min_intersections": 2,
        },
        expected_count=len(rows),
        fetch_size=2,
    )
    assert written == len(rows)
    public_data._verify_csv(output_path, expected_count=len(rows), min_intersections=2)

    raw_bytes = output_path.read_bytes()
    assert raw_bytes.startswith(b"\xef\xbb\xbf")
    with output_path.open("r", newline="", encoding="utf-8-sig") as fp:
        parsed = list(csv.reader(fp))
    assert parsed[0] == ["시간", "교차로명", "교통량"]
    assert parsed[1] == ['="2026-10-13 00:00"', "교차로A", "120"]


def test_verify_csv_rejects_incomplete_hour(tmp_path: Path) -> None:
    output_path = tmp_path / "incomplete.csv"
    rows = [
        ("2026-10-13 00:00", "교차로A", 10),
        ("2026-10-13 00:00", "교차로B", 20),
        ("2026-10-13 01:00", "교차로A", 30),
    ]
    public_data._write_csv(
        _FakeCursor(rows),
        output_path,
        {
            "date_start": date(2026, 10, 1),
            "date_end_next": date(2026, 11, 1),
            "min_intersections": 2,
        },
        expected_count=len(rows),
        fetch_size=10,
    )
    with pytest.raises(RuntimeError, match="최소 교차로 수"):
        public_data._verify_csv(output_path, expected_count=len(rows), min_intersections=2)


@pytest.mark.parametrize("bad_volume", ["0", "", "-5", "abc"])
def test_verify_csv_rejects_non_positive_or_invalid_volume(tmp_path: Path, bad_volume: str) -> None:
    output_path = tmp_path / "bad_vol.csv"
    with output_path.open("w", newline="", encoding="utf-8-sig") as fp:
        writer = csv.writer(fp)
        writer.writerow(["시간", "교차로명", "교통량"])
        writer.writerow(['="2026-10-13 00:00"', "교차로A", bad_volume])

    with pytest.raises(RuntimeError):
        public_data._verify_csv(output_path, expected_count=1, min_intersections=0)


def test_verify_csv_rejects_count_mismatch(tmp_path: Path) -> None:
    output_path = tmp_path / "mismatch.csv"
    rows = [("2026-10-13 00:00", "교차로A", 10)]
    public_data._write_csv(
        _FakeCursor(rows),
        output_path,
        {
            "date_start": date(2026, 10, 1),
            "date_end_next": date(2026, 11, 1),
            "min_intersections": 0,
        },
        expected_count=1,
        fetch_size=10,
    )
    with pytest.raises(RuntimeError, match="COUNT"):
        public_data._verify_csv(output_path, expected_count=2, min_intersections=0)
