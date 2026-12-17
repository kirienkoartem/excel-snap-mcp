"""Generate a sample econometrics Excel workbook and capture demo screenshots."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from excel_snap_mcp.engine import ExcelSession


def build_demo_workbook(xlsx_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Regression"

    # Palette
    navy_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    zebra_fill = PatternFill("solid", fgColor="F5F8FC")
    accent_fill = PatternFill("solid", fgColor="E2EFDA")

    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    header_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    bold_font = Font(name="Calibri", size=11, bold=True, color="000000")
    regular_font = Font(name="Calibri", size=11, color="000000")

    thin = Side(border_style="thin", color="BFBFBF")
    med_navy = Side(border_style="medium", color="1F4E78")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_border = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    # Title banner
    ws.merge_cells("A1:F1")
    ws["A1"] = "Linear Regression Analysis — Lab 1 (Econometrics)"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    headers = ["Obs (i)", "Ad Spend X", "Sales Y", "Predicted Y_hat", "Residual e", "e^2"]
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col_idx, value=text)
        cell.font = header_font
        cell.fill = sub_fill
        cell.border = header_border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    data = [
        (1, 10, 26.5),
        (2, 15, 34.0),
        (3, 20, 41.2),
        (4, 25, 48.8),
        (5, 30, 56.1),
        (6, 35, 62.4),
        (7, 40, 71.0),
        (8, 45, 78.3),
    ]

    for idx, (obs, x_val, y_val) in enumerate(data, start=3):
        ws.cell(row=idx, column=1, value=obs)
        ws.cell(row=idx, column=2, value=x_val)
        ws.cell(row=idx, column=3, value=y_val)
        ws.cell(row=idx, column=4, value=f"=$C$14+$C$13*B{idx}")
        ws.cell(row=idx, column=5, value=f"=C{idx}-D{idx}")
        ws.cell(row=idx, column=6, value=f"=E{idx}^2")

        for col_idx in range(1, 7):
            c = ws.cell(row=idx, column=col_idx)
            c.font = regular_font
            c.border = cell_border
            c.alignment = Alignment(horizontal="right" if col_idx > 1 else "center")
            if idx % 2 == 0:
                c.fill = zebra_fill
            if col_idx >= 3:
                c.number_format = "0.00"

    # Summary row
    ws.cell(row=11, column=1, value="Mean / Sum")
    ws.cell(row=11, column=2, value="=AVERAGE(B3:B10)")
    ws.cell(row=11, column=3, value="=AVERAGE(C3:C10)")
    ws.cell(row=11, column=4, value="=AVERAGE(D3:D10)")
    ws.cell(row=11, column=5, value="=SUM(E3:E10)")
    ws.cell(row=11, column=6, value="=SUM(F3:F10)")

    for col_idx in range(1, 7):
        c = ws.cell(row=11, column=col_idx)
        c.font = bold_font
        c.fill = accent_fill
        c.border = header_border
        c.alignment = Alignment(horizontal="right" if col_idx > 1 else "center")
        if col_idx >= 2:
            c.number_format = "0.00"

    # Model statistics block
    stats = [
        (13, "Slope (b1)", "=SLOPE(C3:C10,B3:B10)"),
        (14, "Intercept (b0)", "=INTERCEPT(C3:C10,B3:B10)"),
        (15, "R-squared (R^2)", "=RSQ(C3:C10,B3:B10)"),
        (16, "Correlation (r)", "=CORREL(C3:C10,B3:B10)"),
    ]
    for row_idx, label, formula in stats:
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=2)
        lbl = ws.cell(row=row_idx, column=1, value=label)
        lbl.font = header_font
        lbl.fill = sub_fill
        lbl.border = cell_border
        ws.cell(row=row_idx, column=2).border = cell_border
        ws.cell(row=row_idx, column=2).fill = sub_fill

        val = ws.cell(row=row_idx, column=3, value=formula)
        val.font = bold_font
        val.border = cell_border
        val.alignment = Alignment(horizontal="right")
        val.number_format = "0.0000"

    # Column widths
    widths = {"A": 13, "B": 14, "C": 14, "D": 17, "E": 13, "F": 12}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Embedded chart
    chart = LineChart()
    chart.title = "Actual Sales (Y) vs Predicted (Y_hat)"
    chart.style = 10
    chart.y_axis.title = "Sales"
    chart.x_axis.title = "Observation"
    chart.width = 16
    chart.height = 9

    data_ref = Reference(ws, min_col=3, max_col=4, min_row=2, max_row=10)
    cats_ref = Reference(ws, min_col=2, min_row=3, max_row=10)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws.add_chart(chart, "H2")

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(xlsx_path)


def main() -> None:
    root = Path(__file__).resolve().parent.parent
    xlsx_path = root / "examples" / "econometrics_demo.xlsx"
    assets_dir = root / "docs" / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    build_demo_workbook(xlsx_path)
    print(f"Created demo workbook: {xlsx_path}")

    with ExcelSession(xlsx_path) as session:
        info = session.inspect()
        print("Inspect result:", info)

        r1 = session.capture_range(
            sheet="Regression",
            cell_range="A1:F16",
            output_path=assets_dir / "demo_table_values.png",
            dpi=250,
            show_gridlines=True,
            show_headings=True,
            show_formulas=False,
        )
        print("Values screenshot:", r1)

        r2 = session.capture_range(
            sheet="Regression",
            cell_range="A1:F16",
            output_path=assets_dir / "demo_table_formulas.png",
            dpi=250,
            show_gridlines=True,
            show_headings=True,
            show_formulas=True,
        )
        print("Formulas screenshot:", r2)

        r3 = session.capture_chart(
            sheet="Regression",
            chart_index=1,
            output_path=assets_dir / "demo_chart.png",
        )
        print("Chart screenshot:", r3)


if __name__ == "__main__":
    main()
