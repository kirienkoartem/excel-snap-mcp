<div align="center">

# excel-snap-mcp

**Headless Microsoft Excel Screenshot MCP Server for AI Agents**

Capture pixel-crisp Excel tables, formula views, and charts completely in the background — zero pop-ups, zero focus stealing, zero clipboard interference.

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg?logo=python&logoColor=white)](https://www.python.org/)
[![Platform: Windows](https://img.shields.io/badge/Platform-Windows%20%2B%20Excel-0078D6.svg?logo=microsoftexcel&logoColor=white)](#requirements)
[![MCP Compatible](https://img.shields.io/badge/MCP-Compatible-10B981.svg)](https://modelcontextprotocol.io/)

</div>

---

## Why `excel-snap-mcp`?

When AI agents generate spreadsheets for university labs, analytics reports, or client deliverables, you often need **real Microsoft Excel screenshots** — with native fonts, borders, conditional formatting, row/column headings (`A, B, C / 1, 2, 3`), formula views, and embedded charts.

Instead of fragile UI-clicking wrappers that hijack your mouse and screen, `excel-snap-mcp` talks directly to Microsoft Excel's native **Windows COM API** in an isolated, invisible background instance (`DispatchEx` + `Visible = False`):

- **100% Silent & Non-Intrusive** — Runs in a separate hidden Excel process. Never steals window focus, never flashes on screen, never touches your open Excel windows.
- **Zero Clipboard Interference (PDF Vector Engine)** — Default `pdf` mode exports the exact `PrintArea` via Excel's `ExportAsFixedFormat` and rasterizes it at 250+ DPI with automatic whitespace trimming. Your Windows clipboard stays untouched.
- **Native Formula View (`show_formulas=True`)** — Toggle Excel's formula display mode with automatic column auto-fitting so formulas never truncate into `#####`. Essential for university lab reports.
- **Direct Chart Export** — Export embedded Excel charts directly via `Chart.Export("PNG")` without touching the clipboard.
- **Safe on Open Files** — Always operates on an isolated temporary copy of your workbook, so it works even while the file is open in Excel and never modifies your original `.xlsx`.
- **Batch Mode** — Spin up hidden Excel once and capture 5+ tables, formula views, and charts in a single fast pass.
- **Visual Verification for Agents** — Optionally returns the rendered PNG directly in the MCP response so the AI agent can inspect the screenshot with its own eyes before delivering it.

---

## Real Output Examples

All screenshots below were captured headlessly by `excel-snap-mcp` from [`examples/econometrics_demo.xlsx`](examples/econometrics_demo.xlsx):

### 1. Table with Values & Excel Headings (`show_headings=True`)
<p align="center">
  <img src="docs/assets/demo_table_values.png" alt="Excel table values screenshot" width="760">
</p>

### 2. Formula View (`show_formulas=True, show_headings=True`)
<p align="center">
  <img src="docs/assets/demo_table_formulas.png" alt="Excel formulas screenshot" width="760">
</p>

### 3. Embedded Chart (`capture_chart`)
<p align="center">
  <img src="docs/assets/demo_chart.png" alt="Excel chart screenshot" width="680">
</p>

---

## How It Works

```mermaid
flowchart LR
    A[AI Agent] -->|MCP stdio| B[excel-snap-mcp]
    B -->|Safe temp copy| C[Hidden Excel COM<br/>DispatchEx / Visible=False]
    C -->|mode=pdf<br/>ExportAsFixedFormat| D[PyMuPDF + Pillow<br/>250 DPI + Auto-Crop]
    C -->|mode=clipboard<br/>CopyPicture| E[Clipboard -> PNG]
    C -->|Chart.Export| F[Direct Chart PNG]
    D --> G[Crisp PNG + MCP Image]
    E --> G
    F --> G
```

---

## Requirements

- **Windows 10 / 11**
- **Microsoft Excel** installed locally (Office 2016 / 2019 / 2021 / 2024 / Microsoft 365)
- **Python 3.10+** (or [`uv`](https://docs.astral.sh/uv/))

---

## Installation

### Clone & install with `uv` (recommended)

```bash
git clone https://github.com/kirienkoartem/excel-snap-mcp.git
cd excel-snap-mcp
uv venv --python 3.12
uv pip install -e .
```

### Or with standard `pip`

```bash
git clone https://github.com/kirienkoartem/excel-snap-mcp.git
cd excel-snap-mcp
python -m venv .venv
.venv\Scripts\activate
pip install -e .
```

---

## MCP Client Configuration

### Antigravity (`~/.gemini/config/mcp_config.json`)

```json
{
  "mcpServers": {
    "excel-snap": {
      "command": "C:/path/to/excel-snap-mcp/.venv/Scripts/excel-snap-mcp.exe"
    }
  }
}
```

### Claude Desktop (`%APPDATA%\Claude\claude_desktop_config.json`) & Cursor

```json
{
  "mcpServers": {
    "excel-snap": {
      "command": "C:/path/to/excel-snap-mcp/.venv/Scripts/python.exe",
      "args": ["-m", "excel_snap_mcp.server"]
    }
  }
}
```

---

## Available MCP Tools

| Tool | Description |
| :--- | :--- |
| `inspect_workbook` | Returns sheets, `UsedRange`, Excel Tables (`ListObjects`), embedded charts (`ChartObjects`), and a compact cell preview. |
| `capture_range` | Captures any cell range (or `UsedRange`) as a crisp PNG. Supports `mode="pdf"` (default) and `mode="clipboard"`, `dpi`, `show_gridlines`, `show_headings`, `show_formulas`, `autofit`, `padding`, and `return_image`. |
| `capture_chart` | Exports an embedded Excel chart directly to PNG by `chart_name` or 1-based `chart_index`. |
| `capture_batch` | Captures multiple ranges, formula views, and charts in one hidden Excel session (much faster for multi-screenshot reports). |

---

## Example Prompt for Your AI Agent

> When creating reports or university labs that require Excel screenshots:
> 1. Build the `.xlsx` workbook with real Excel formulas and charts.
> 2. Call `inspect_workbook` to verify sheet names, ranges, and chart indices.
> 3. Call `capture_batch` (or `capture_range` / `capture_chart`) with `show_headings=True` for tables and `show_formulas=True` for formula views.
> 4. Visually check the returned images for truncation or `###` errors, then embed the PNGs into the final `.docx`/`.md` report.

---

## Development & Tests

```bash
uv pip install -e ".[dev]"
pytest
python examples/generate_demo.py
```

---

## License

MIT — see [LICENSE](LICENSE).
