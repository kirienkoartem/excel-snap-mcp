"""Integration tests for excel-snap-mcp (requires Windows + Microsoft Excel)."""

from __future__ import annotations

import os
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

from excel_snap_mcp.engine import ExcelSession

pytestmark = pytest.mark.skipif(os.name != "nt", reason="Requires Windows + Microsoft Excel")


@pytest.fixture()
def sample_workbook(tmp_path: Path) -> Path:
    xlsx = tmp_path / "sample.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Double"
    for i in range(1, 5):
        ws.cell(row=i + 1, column=1, value=f"Row {i}")
        ws.cell(row=i + 1, column=2, value=i * 10)
        ws.cell(row=i + 1, column=3, value=f"=B{i + 1}*2")
    ws["A6"] = "Total"
    ws["B6"] = "=SUM(B2:B5)"
    ws["C6"] = "=SUM(C2:C5)"

    chart = BarChart()
    chart.title = "Values"
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ws.add_chart(chart, "E2")

    wb.save(xlsx)
    return xlsx


def test_inspect_and_capture_pdf_and_chart(sample_workbook: Path, tmp_path: Path) -> None:
    out_values = tmp_path / "values.png"
    out_formulas = tmp_path / "formulas.png"
    out_chart = tmp_path / "chart.png"

    with ExcelSession(sample_workbook) as session:
        info = session.inspect()
        assert info["sheet_count"] == 1
        assert info["sheets"][0]["name"] == "Data"
        assert len(info["sheets"][0]["charts"]) == 1

        res_val = session.capture_range(
            sheet="Data",
            cell_range="A1:C6",
            output_path=out_values,
            show_headings=True,
        )
        assert out_values.exists()
        assert res_val.width > 100 and res_val.height > 80

        res_form = session.capture_range(
            sheet="Data",
            cell_range="A1:C6",
            output_path=out_formulas,
            show_formulas=True,
            show_headings=True,
        )
        assert out_formulas.exists()
        assert res_form.show_formulas is True

        res_chart = session.capture_chart(
            sheet="Data",
            chart_index=1,
            output_path=out_chart,
        )
        assert out_chart.exists()
        assert res_chart.width > 100 and res_chart.height > 100
