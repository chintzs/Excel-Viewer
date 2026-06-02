# Excel Viewer

A fully local, read-only web-based Excel file viewer. All parsing happens in the browser — no file ever leaves your device.

![Excel Viewer Screenshot](https://img.shields.io/badge/status-active-brightgreen) ![License](https://img.shields.io/badge/license-MIT-blue)

---

## Features

- **Zero cloud dependency** — files are parsed entirely in-browser using [SheetJS](https://sheetjs.com/)
- **Formatting preservation** — fonts, colors, fills, borders, merged cells, alignment
- **Image rendering** — embedded images extracted directly from the xlsx ZIP
- **Multi-sheet navigation** — tabbed sheet switching
- **AutoFilter support** — Excel filter dropdowns detected and rendered on the correct header cells; filter by column values with search
- **Column & row resize** — drag to resize, double-click to auto-fit content
- **Formula bar** — shows raw formula or cell value for selected cell
- **Cell selection** — click or arrow-key navigation
- **Search** — Ctrl+F to search within the active sheet, with match cycling
- **Zoom** — Ctrl+= / Ctrl+- / Ctrl+0, plus Fit-to-window
- **Supported formats** — `.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.ods`, `.csv`

---

## Project Structure

```
Excel Viewer/
├── index.html          # Main UI — topbar, toolbar, sheet viewer, tab bar
├── server.py           # Minimal Python HTTP server (port 8080)
├── setup.ps1           # One-time setup: downloads SheetJS, starts server
├── css/
│   └── style.css       # All styling
└── js/
    ├── viewer.js       # Core logic — ZIP parsing, style resolution, rendering
    └── xlsx.full.min.js  # SheetJS v0.20.3 (downloaded by setup.ps1)
```

---

## Quick Start

### Prerequisites
- Python 3.x (for the local server)
- PowerShell (for the setup script)

### First-time setup

Run once to download SheetJS and launch the viewer:

```powershell
powershell -ExecutionPolicy Bypass -File setup.ps1
```

This downloads `xlsx.full.min.js` into the `js/` folder and starts the server.

### Subsequent runs

```bash
python server.py
```

Then open [http://localhost:8080](http://localhost:8080) in your browser.

---

## Usage

| Action | How |
|--------|-----|
| Open file | Click **Open File** or drag & drop onto the splash screen |
| Switch sheet | Click a tab at the bottom |
| Select cell | Click any cell |
| Navigate cells | Arrow keys |
| Formula bar | Shows formula / value of selected cell |
| Search | Ctrl+F, then Enter / Shift+Enter to cycle matches |
| Zoom in / out | Ctrl+= / Ctrl+- |
| Reset zoom | Ctrl+0 |
| Fit to window | Click **Fit** |
| Resize column | Drag right edge of column header; double-click to auto-fit |
| Resize row | Drag bottom edge of row number; double-click to auto-fit |
| Filter data | Click ▾ on AutoFilter header cells (if the sheet has filters defined) |

---

## How It Works

### File Parsing
The viewer reads the uploaded file as an `ArrayBuffer` and uses two parallel approaches:

1. **SheetJS** (`XLSX.read`) — parses cell values, formulas, number formats, merges, and sheet structure
2. **Native ZIP parser** — reads the raw `.xlsx` ZIP entries directly using the browser's `DecompressionStream` API to extract:
   - `xl/styles.xml` — full style resolution (fonts, fills, borders, alignment) with proper `cellStyleXfs` inheritance
   - `xl/theme/theme1.xml` — theme color palette with tint application
   - `xl/worksheets/sheet*.xml` — per-cell and per-row style indices
   - `xl/drawings/` + `xl/media/` — embedded images with EMU-to-pixel positioning

### Style Resolution
SheetJS returns `cell.s` as a numeric index, not a resolved object. The viewer parses `xl/styles.xml` directly to build:
- `cellXfs[]` — indexed style table with font, fill, border, and alignment
- `cellStyleXfs[]` — named base styles; used as fallback when a cell XF has no `<alignment>` child (`applyAlignment` inheritance)
- OOXML indexed color palette (indices 8–15 repeat 0–7 per spec)
- Theme color resolution with HSL tint application

### Image Rendering
Images are extracted by walking:
```
sheet rels → drawing rel → drawing XML (twoCellAnchor) → media files
```
Each image is decoded from the ZIP as a Blob URL and positioned absolutely over the sheet using EMU → pixel conversion (9525 EMU = 1 px at 96 DPI).

---

## Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| `Ctrl+O` | Open file |
| `Ctrl+F` | Focus search |
| `Ctrl+=` | Zoom in |
| `Ctrl+-` | Zoom out |
| `Ctrl+0` | Reset zoom |
| `↑ ↓ ← →` | Navigate cells |
| `Escape` | Close filter dropdown |

---

## Limitations

- **Read-only** — no editing, saving, or formula evaluation
- **EMF/WMF images** — not browser-renderable; skipped silently
- **Very large files** — parsing is done synchronously in the browser; very large sheets (100k+ rows) may be slow
- **Complex Excel features** — charts, pivot tables, sparklines, and conditional formatting are not rendered

---

## License

MIT
