"""MCP server exposing headless Microsoft Excel screenshot tools."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Literal

from mcp.server.mcpserver import Image as McpImage, MCPServer

from .engine import CaptureMode, CaptureResult, ExcelSession

mcp = MCPServer(
    "excel-snap-mcp",
    instructions=(
        "Headless Microsoft Excel screenshot server. Use inspect_workbook first to "
        "discover sheets, ranges, tables, and charts, then capture_range, capture_chart, "
        "or capture_batch to render crisp PNG screenshots directly from Excel in the "
        "background without interrupting the user."
    ),
)


def _format_result(result: CaptureResult, return_image: bool) -> list[Any]:
    payload = {
        "output_path": result.output_path,
        "sheet": result.sheet,
        "target": result.target,
        "width": result.width,
        "height": result.height,
        "mode": result.mode,
        "dpi": result.dpi,
        "show_formulas": result.show_formulas,
    }
    response: list[Any] = [json.dumps(payload, ensure_ascii=False, indent=2)]
    if return_image:
        response.append(McpImage(path=result.output_path))
    return response


@mcp.tool()
def inspect_workbook(file_path: str) -> str:
    """Inspect an Excel workbook in the background and return sheets, used ranges, tables, charts, and a preview.

    Always call this first when you don't know the exact sheet names, ranges, or chart indices.
    """
    with ExcelSession(file_path) as session:
        info = session.inspect()
    return json.dumps(info, ensure_ascii=False, indent=2)


@mcp.tool()
def capture_range(
    file_path: str,
    sheet: str | None = None,
    cell_range: str | None = None,
    output_path: str | None = None,
    mode: CaptureMode = "pdf",
    dpi: int = 250,
    show_gridlines: bool = True,
    show_headings: bool = False,
    show_formulas: bool = False,
    autofit: bool | None = None,
    fit_to_page: bool = True,
    padding: int = 16,
    return_image: bool = True,
) -> list[Any]:
    """Capture a cell range (or the sheet's UsedRange) as a crisp PNG using headless Microsoft Excel.

    Args:
        file_path: Absolute or relative path to the .xlsx/.xls/.xlsm workbook.
        sheet: Worksheet name (defaults to the first sheet).
        cell_range: Excel range like 'A1:G20' (defaults to the entire UsedRange).
        output_path: Destination PNG path (defaults to '<workbook_dir>/screenshots/...png').
        mode: 'pdf' (default, zero clipboard interference, 250+ DPI vector render) or 'clipboard' (Excel CopyPicture).
        dpi: Resolution for PDF mode (default 250, great for Word/PDF reports).
        show_gridlines: Render Excel cell gridlines (default True).
        show_headings: Render row/column headers (A, B, C / 1, 2, 3) like a real Excel screenshot.
        show_formulas: Show formulas instead of calculated values (ideal for university lab reports).
        autofit: Auto-fit columns/rows on the temporary copy (defaults to True when show_formulas=True).
        fit_to_page: Fit the range onto a single page width/height (default True).
        padding: White margin in pixels around the cropped table (default 16).
        return_image: Include the PNG image in the tool response so the agent can visually inspect it.
    """
    with ExcelSession(file_path) as session:
        result = session.capture_range(
            sheet=sheet,
            cell_range=cell_range,
            output_path=output_path,
            mode=mode,
            dpi=dpi,
            show_gridlines=show_gridlines,
            show_headings=show_headings,
            show_formulas=show_formulas,
            autofit=autofit,
            fit_to_page=fit_to_page,
            padding=padding,
        )
    return _format_result(result, return_image=return_image)


@mcp.tool()
def capture_chart(
    file_path: str,
    sheet: str | None = None,
    chart_name: str | None = None,
    chart_index: int = 1,
    output_path: str | None = None,
    return_image: bool = True,
) -> list[Any]:
    """Export an embedded Excel chart directly to PNG in the background without touching the clipboard.

    Args:
        file_path: Path to the Excel workbook.
        sheet: Worksheet name (defaults to the first sheet).
        chart_name: Exact ChartObject name from inspect_workbook (optional).
        chart_index: 1-based chart index on the sheet if chart_name is not provided (default 1).
        output_path: Destination PNG path (optional).
        return_image: Include the PNG image in the tool response so the agent can visually inspect it.
    """
    with ExcelSession(file_path) as session:
        result = session.capture_chart(
            sheet=sheet,
            chart_name=chart_name,
            chart_index=chart_index,
            output_path=output_path,
        )
    return _format_result(result, return_image=return_image)


@mcp.tool()
def capture_batch(
    file_path: str,
    items: list[dict[str, Any]],
    output_dir: str | None = None,
    default_dpi: int = 250,
    default_mode: CaptureMode = "pdf",
    return_images: bool = False,
) -> list[Any]:
    """Capture multiple ranges, formula views, and charts in a single headless Excel session (much faster).

    Args:
        file_path: Path to the Excel workbook.
        items: List of capture specs. Each item is a dict with:
            - type: 'range' (default) or 'chart'
            - sheet: Worksheet name (optional)
            - filename: Output PNG filename inside output_dir (optional)
            - output_path: Explicit output path (overrides output_dir + filename)
            For type='range': cell_range, mode, dpi, show_gridlines, show_headings, show_formulas, autofit, fit_to_page, padding.
            For type='chart': chart_name, chart_index.
        output_dir: Folder where screenshots will be saved (defaults to '<workbook_dir>/screenshots').
        default_dpi: Default DPI for range captures (default 250).
        default_mode: Default capture mode ('pdf' or 'clipboard').
        return_images: If True, also attach every captured PNG to the response.
    """
    base_dir = (
        Path(output_dir).expanduser().resolve()
        if output_dir
        else Path(file_path).expanduser().resolve().parent / "screenshots"
    )

    results: list[dict[str, Any]] = []
    images: list[McpImage] = []

    with ExcelSession(file_path) as session:
        for idx, item in enumerate(items, start=1):
            kind: Literal["range", "chart"] = item.get("type", "range")
            out_path: str | Path | None = item.get("output_path")
            if out_path is None and item.get("filename"):
                out_path = base_dir / str(item["filename"])

            if kind == "chart":
                res = session.capture_chart(
                    sheet=item.get("sheet"),
                    chart_name=item.get("chart_name"),
                    chart_index=int(item.get("chart_index", 1)),
                    output_path=out_path,
                )
            else:
                res = session.capture_range(
                    sheet=item.get("sheet"),
                    cell_range=item.get("cell_range") or item.get("range"),
                    output_path=out_path,
                    mode=item.get("mode", default_mode),
                    dpi=int(item.get("dpi", default_dpi)),
                    show_gridlines=bool(item.get("show_gridlines", True)),
                    show_headings=bool(item.get("show_headings", False)),
                    show_formulas=bool(item.get("show_formulas", False)),
                    autofit=item.get("autofit"),
                    fit_to_page=bool(item.get("fit_to_page", True)),
                    padding=int(item.get("padding", 16)),
                )

            results.append(
                {
                    "index": idx,
                    "output_path": res.output_path,
                    "sheet": res.sheet,
                    "target": res.target,
                    "width": res.width,
                    "height": res.height,
                    "mode": res.mode,
                    "dpi": res.dpi,
                    "show_formulas": res.show_formulas,
                }
            )
            if return_images:
                images.append(McpImage(path=res.output_path))

    response: list[Any] = [json.dumps({"count": len(results), "captures": results}, ensure_ascii=False, indent=2)]
    response.extend(images)
    return response


def main() -> None:
    """Run the MCP server over stdio."""
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
