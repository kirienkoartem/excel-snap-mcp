"""Headless Microsoft Excel COM rendering engine for Windows."""

from __future__ import annotations

import gc
import os
import shutil
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

import psutil
import pymupdf
from PIL import Image, ImageChops, ImageGrab, ImageOps

try:
    import pythoncom
    import win32com.client
    import win32process
except ImportError as exc:  # pragma: no cover - non-Windows guard
    pythoncom = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    win32process = None  # type: ignore[assignment]
    _IMPORT_ERROR = exc
else:
    _IMPORT_ERROR = None


# Excel COM constants
XL_TYPE_PDF = 0
XL_QUALITY_STANDARD = 0
XL_PORTRAIT = 1
XL_LANDSCAPE = 2
XL_SCREEN = 1
XL_BITMAP = 2
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


CaptureMode = Literal["pdf", "clipboard"]


@dataclass
class CaptureResult:
    """Metadata returned after capturing a range or chart."""

    output_path: str
    sheet: str
    target: str
    width: int
    height: int
    mode: str
    dpi: int | None = None
    show_formulas: bool = False


def _ensure_windows_com() -> None:
    if os.name != "nt":
        raise RuntimeError(
            "excel-snap-mcp requires Windows with Microsoft Excel installed."
        )
    if pythoncom is None or win32com is None:
        raise RuntimeError(
            f"pywin32 is required to control Microsoft Excel: {_IMPORT_ERROR}"
        )


def _crop_whitespace(img: Image.Image, padding: int = 16, bg_color: tuple[int, int, int] = (255, 255, 255)) -> Image.Image:
    """Trim uniform outer margins and add clean padding."""
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, bg_color)
    diff = ImageChops.difference(rgb, bg)
    bbox = diff.getbbox()
    if bbox is None:
        return rgb
    cropped = rgb.crop(bbox)
    if padding > 0:
        cropped = ImageOps.expand(cropped, border=padding, fill=bg_color)
    return cropped


def _render_pdf_to_png(pdf_path: Path, output_path: Path, dpi: int = 250, padding: int = 16) -> tuple[int, int]:
    """Rasterize a PDF exported by Excel into a tightly cropped PNG."""
    doc = pymupdf.open(str(pdf_path))
    try:
        if len(doc) == 0:
            raise RuntimeError("Excel exported an empty PDF.")

        zoom = dpi / 72.0
        matrix = pymupdf.Matrix(zoom, zoom)
        pages: list[Image.Image] = []
        for page in doc:
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            page_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            pages.append(page_img)

        if len(pages) == 1:
            combined = pages[0]
        else:
            max_w = max(p.width for p in pages)
            total_h = sum(p.height for p in pages)
            combined = Image.new("RGB", (max_w, total_h), (255, 255, 255))
            y = 0
            for p in pages:
                combined.paste(p, (0, y))
                y += p.height

        final_img = _crop_whitespace(combined, padding=padding)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        final_img.save(str(output_path), format="PNG", optimize=True)
        return final_img.width, final_img.height
    finally:
        doc.close()


def _sanitize_filename(name: str) -> str:
    invalid = '<>:"/\\|?*'
    cleaned = "".join("_" if ch in invalid else ch for ch in name).strip()
    return cleaned or "capture"


def _default_output_path(source_file: Path, suffix: str) -> Path:
    stem = _sanitize_filename(source_file.stem)
    safe_suffix = _sanitize_filename(suffix)
    out_dir = source_file.parent / "screenshots"
    return out_dir / f"{stem}_{safe_suffix}.png"


class ExcelSession:
    """Isolated, invisible Microsoft Excel session operating on a safe temp copy."""

    def __init__(self, file_path: str | Path) -> None:
        _ensure_windows_com()
        self.source_path = Path(file_path).expanduser().resolve()
        if not self.source_path.exists():
            raise FileNotFoundError(f"Excel file not found: {self.source_path}")
        if not self.source_path.is_file():
            raise ValueError(f"Path is not a file: {self.source_path}")

        self._temp_dir: tempfile.TemporaryDirectory[str] | None = None
        self._work_copy: Path | None = None
        self._excel: Any = None
        self._excel_pid: int | None = None
        self._wb: Any = None
        self._com_initialized = False

    def __enter__(self) -> "ExcelSession":
        pythoncom.CoInitialize()
        self._com_initialized = True

        self._temp_dir = tempfile.TemporaryDirectory(prefix="excel_snap_")
        temp_root = Path(self._temp_dir.name)
        ext = self.source_path.suffix or ".xlsx"
        self._work_copy = temp_root / f"workbook{ext}"
        shutil.copy2(self.source_path, self._work_copy)

        try:
            # Snapshot existing EXCEL.EXE PIDs so we can reliably identify our
            # brand-new isolated instance without ever touching user windows.
            before_pids = {
                p.pid
                for p in psutil.process_iter(["name"])
                if (p.info.get("name") or "").lower() == "excel.exe"
            }

            # DispatchEx always spawns a brand-new isolated Excel process
            # so we never touch or disturb the user's open Excel windows.
            self._excel = win32com.client.DispatchEx("Excel.Application")
            try:
                hwnd = int(self._excel.Hwnd)
                if hwnd:
                    _, pid = win32process.GetWindowThreadProcessId(hwnd)
                    if pid and pid > 0:
                        self._excel_pid = int(pid)
            except Exception:
                self._excel_pid = None

            if self._excel_pid is None:
                after_pids = {
                    p.pid
                    for p in psutil.process_iter(["name"])
                    if (p.info.get("name") or "").lower() == "excel.exe"
                }
                new_pids = after_pids - before_pids
                if len(new_pids) == 1:
                    self._excel_pid = next(iter(new_pids))

            self._excel.Visible = False
            self._excel.DisplayAlerts = False
            self._excel.ScreenUpdating = False
            self._excel.EnableEvents = False
            self._excel.AskToUpdateLinks = False
            try:
                self._excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass

            self._wb = self._excel.Workbooks.Open(
                str(self._work_copy),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                Notify=False,
            )
            return self
        except Exception:
            self._cleanup()
            raise

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self._cleanup()

    def _cleanup(self) -> None:
        wb_ref = self._wb
        self._wb = None
        excel_ref = self._excel
        self._excel = None
        pid = self._excel_pid
        self._excel_pid = None

        if wb_ref is not None:
            try:
                wb_ref.Close(SaveChanges=False)
            except Exception:
                pass

        if pid is not None:
            # Terminate our isolated hidden Excel PID BEFORE releasing COM proxies:
            # releasing Excel COM objects while Office 365 add-ins are still tearing
            # down triggers a ~60s RPC stall on IUnknown::Release().
            try:
                proc = psutil.Process(pid)
                if proc.is_running() and "excel" in proc.name().lower():
                    proc.terminate()
                    try:
                        proc.wait(timeout=2.0)
                    except psutil.TimeoutExpired:
                        proc.kill()
                        proc.wait(timeout=1.0)
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                pass
        elif excel_ref is not None:
            try:
                excel_ref.Quit()
            except Exception:
                pass

        del wb_ref
        del excel_ref
        gc.collect()

        if self._com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_initialized = False

        if self._temp_dir is not None:
            try:
                self._temp_dir.cleanup()
            except Exception:
                pass
            self._temp_dir = None

    @property
    def temp_dir(self) -> Path:
        assert self._temp_dir is not None
        return Path(self._temp_dir.name)

    def _get_sheet(self, sheet: str | int | None) -> Any:
        if sheet is None:
            return self._wb.Worksheets(1)
        if isinstance(sheet, int):
            return self._wb.Worksheets(sheet)
        try:
            return self._wb.Worksheets(sheet)
        except Exception as exc:
            names = [ws.Name for ws in self._wb.Worksheets]
            raise ValueError(
                f"Worksheet '{sheet}' not found. Available sheets: {names}"
            ) from exc

    def inspect(self) -> dict[str, Any]:
        """Inspect sheets, used ranges, tables, charts, and a compact preview."""
        sheets_info: list[dict[str, Any]] = []
        for ws in self._wb.Worksheets:
            used = ws.UsedRange
            used_addr = str(used.Address).replace("$", "")
            rows = int(used.Rows.Count)
            cols = int(used.Columns.Count)

            tables = []
            for lo in ws.ListObjects:
                tables.append(
                    {
                        "name": lo.Name,
                        "range": str(lo.Range.Address).replace("$", ""),
                    }
                )

            charts = []
            for idx, co in enumerate(ws.ChartObjects(), start=1):
                title = ""
                try:
                    if co.Chart.HasTitle:
                        title = str(co.Chart.ChartTitle.Text)
                except Exception:
                    pass
                charts.append(
                    {
                        "index": idx,
                        "name": co.Name,
                        "title": title,
                        "width": round(float(co.Width), 1),
                        "height": round(float(co.Height), 1),
                    }
                )

            preview_rows = min(rows, 5)
            preview_cols = min(cols, 8)
            preview: list[list[Any]] = []
            for r in range(1, preview_rows + 1):
                row_vals = []
                for c in range(1, preview_cols + 1):
                    val = used.Cells(r, c).Value
                    if val is None:
                        row_vals.append("")
                    else:
                        row_vals.append(str(val)[:60])
                preview.append(row_vals)

            sheets_info.append(
                {
                    "name": ws.Name,
                    "used_range": used_addr,
                    "rows": rows,
                    "cols": cols,
                    "tables": tables,
                    "charts": charts,
                    "preview": preview,
                }
            )

        return {
            "file": str(self.source_path),
            "sheet_count": len(sheets_info),
            "sheets": sheets_info,
        }

    def capture_range(
        self,
        sheet: str | int | None = None,
        cell_range: str | None = None,
        output_path: str | Path | None = None,
        mode: CaptureMode = "pdf",
        dpi: int = 250,
        show_gridlines: bool = True,
        show_headings: bool = False,
        show_formulas: bool = False,
        autofit: bool | None = None,
        fit_to_page: bool = True,
        padding: int = 16,
    ) -> CaptureResult:
        """Capture a worksheet range (or UsedRange) as a crisp PNG."""
        ws = self._get_sheet(sheet)
        sheet_name = str(ws.Name)
        rng = ws.Range(cell_range) if cell_range else ws.UsedRange
        resolved_range = str(rng.Address).replace("$", "")

        if output_path is None:
            tag = f"{sheet_name}_{resolved_range.replace(':', '-')}"
            if show_formulas:
                tag += "_formulas"
            out_path = _default_output_path(self.source_path, tag)
        else:
            out_path = Path(output_path).expanduser().resolve()

        # Activate sheet on the hidden workbook so ActiveWindow settings apply
        ws.Activate()
        try:
            self._excel.ActiveWindow.DisplayFormulas = bool(show_formulas)
            self._excel.ActiveWindow.DisplayGridlines = bool(show_gridlines)
        except Exception:
            pass

        should_autofit = autofit if autofit is not None else bool(show_formulas)
        if should_autofit:
            try:
                rng.Columns.AutoFit()
                rng.Rows.AutoFit()
                if show_formulas:
                    # Give formulas a bit of breathing room so Excel never truncates them
                    for col in rng.Columns:
                        col.ColumnWidth = min(float(col.ColumnWidth) + 2.5, 255.0)
            except Exception:
                pass

        if mode == "clipboard":
            width, height = self._capture_via_clipboard(rng, out_path, padding=padding)
            return CaptureResult(
                output_path=str(out_path),
                sheet=sheet_name,
                target=resolved_range,
                width=width,
                height=height,
                mode="clipboard",
                dpi=None,
                show_formulas=show_formulas,
            )

        if mode != "pdf":
            raise ValueError(f"Unsupported mode '{mode}'. Use 'pdf' or 'clipboard'.")

        width, height = self._capture_via_pdf(
            ws=ws,
            rng=rng,
            resolved_range=resolved_range,
            out_path=out_path,
            dpi=dpi,
            show_gridlines=show_gridlines,
            show_headings=show_headings,
            fit_to_page=fit_to_page,
            padding=padding,
        )
        return CaptureResult(
            output_path=str(out_path),
            sheet=sheet_name,
            target=resolved_range,
            width=width,
            height=height,
            mode="pdf",
            dpi=dpi,
            show_formulas=show_formulas,
        )

    def _capture_via_pdf(
        self,
        ws: Any,
        rng: Any,
        resolved_range: str,
        out_path: Path,
        dpi: int,
        show_gridlines: bool,
        show_headings: bool,
        fit_to_page: bool,
        padding: int,
    ) -> tuple[int, int]:
        ps = ws.PageSetup
        ps.PrintArea = resolved_range
        ps.PrintGridlines = bool(show_gridlines)
        ps.PrintHeadings = bool(show_headings)

        # Strip headers & footers so page numbers / file names never leak into screenshots
        ps.LeftHeader = ""
        ps.CenterHeader = ""
        ps.RightHeader = ""
        ps.LeftFooter = ""
        ps.CenterFooter = ""
        ps.RightFooter = ""

        # Zero margins for clean cropping
        ps.LeftMargin = 0
        ps.RightMargin = 0
        ps.TopMargin = 0
        ps.BottomMargin = 0
        ps.HeaderMargin = 0
        ps.FooterMargin = 0

        # Auto-pick orientation based on range aspect ratio
        try:
            ps.Orientation = XL_LANDSCAPE if float(rng.Width) > float(rng.Height) else XL_PORTRAIT
        except Exception:
            ps.Orientation = XL_LANDSCAPE

        if fit_to_page:
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        else:
            ps.Zoom = 100

        pdf_path = self.temp_dir / f"export_{time.time_ns()}.pdf"
        ws.ExportAsFixedFormat(
            Type=XL_TYPE_PDF,
            Filename=str(pdf_path),
            Quality=XL_QUALITY_STANDARD,
            IncludeDocProperties=False,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
        return _render_pdf_to_png(pdf_path, out_path, dpi=dpi, padding=padding)

    def _capture_via_clipboard(
        self,
        rng: Any,
        out_path: Path,
        padding: int,
    ) -> tuple[int, int]:
        """Native CopyPicture -> clipboard -> PNG (matches 'Copy as Picture' 1:1)."""
        rng.CopyPicture(Appearance=XL_SCREEN, Format=XL_BITMAP)
        img: Image.Image | None = None
        for _ in range(15):
            time.sleep(0.05)
            grabbed = ImageGrab.grabclipboard()
            if isinstance(grabbed, Image.Image):
                img = grabbed
                break
        if img is None:
            raise RuntimeError(
                "Excel CopyPicture did not produce an image on the clipboard. "
                "Try mode='pdf' for guaranteed headless rendering."
            )
        final_img = _crop_whitespace(img, padding=padding)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        final_img.save(str(out_path), format="PNG", optimize=True)
        return final_img.width, final_img.height

    def capture_chart(
        self,
        sheet: str | int | None = None,
        chart_name: str | None = None,
        chart_index: int = 1,
        output_path: str | Path | None = None,
    ) -> CaptureResult:
        """Export an embedded Excel chart directly to PNG without using the clipboard."""
        ws = self._get_sheet(sheet)
        sheet_name = str(ws.Name)
        charts = ws.ChartObjects()
        if charts.Count == 0:
            raise ValueError(f"No charts found on worksheet '{sheet_name}'.")

        chart_obj: Any = None
        if chart_name:
            for co in charts:
                if co.Name == chart_name:
                    chart_obj = co
                    break
            if chart_obj is None:
                available = [co.Name for co in charts]
                raise ValueError(
                    f"Chart '{chart_name}' not found on '{sheet_name}'. Available: {available}"
                )
        else:
            if chart_index < 1 or chart_index > charts.Count:
                raise ValueError(
                    f"chart_index {chart_index} out of range (1..{charts.Count})."
                )
            chart_obj = charts.Item(chart_index)

        resolved_name = str(chart_obj.Name)
        if output_path is None:
            out_path = _default_output_path(self.source_path, f"{sheet_name}_{resolved_name}")
        else:
            out_path = Path(output_path).expanduser().resolve()

        out_path.parent.mkdir(parents=True, exist_ok=True)
        chart_obj.Chart.Export(str(out_path), "PNG")

        with Image.open(out_path) as exported:
            width, height = exported.size

        return CaptureResult(
            output_path=str(out_path),
            sheet=sheet_name,
            target=resolved_name,
            width=width,
            height=height,
            mode="chart_export",
            dpi=None,
            show_formulas=False,
        )
