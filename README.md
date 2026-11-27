<div align="center">

# Excel 3D

**Microsoft Excel reimagined in interactive 3D — built for financial modeling.**

[![Live Demo](https://img.shields.io/badge/Live%20Demo-Launch%20Excel%203D-107C41?style=for-the-badge)](https://azimkhan20002-cmd.github.io/excel-3d/)
[![Zero Dependencies](https://img.shields.io/badge/Dependencies-Zero-0ea5e9?style=for-the-badge)](#architecture)
[![Windows Shortcuts](https://img.shields.io/badge/Excel%20Shortcuts-Windows%20Native-f59e0b?style=for-the-badge)](#windows-excel-shortcuts)
[![License: MIT](https://img.shields.io/badge/License-MIT-6366f1?style=for-the-badge)](LICENSE)

</div>

---

## Why Excel 3D?

Complex financial models—linked 3-statement forecasts, LBO debt sweeps, DCF valuation sensitivity tables, and volatility surfaces—live across flat tabs that hide how assumptions cascade through a workbook.

**Excel 3D** preserves a familiar spreadsheet workflow alongside a real-time, grounded 3D workspace: every cell is a real editable spreadsheet cell with live formulas, cross-sheet links, and Windows Excel keyboard muscle memory, rendered in interactive 3D space so you can *see* the structure of a model at a glance.

---

## Key Features

### 5 Interactive 3D View Modes
| Mode | Best For |
| :--- | :--- |
| **3D Pillars** | P&L models, quarterly performance, and portfolio returns (positive towers rise above a grounded base plinth; negative values plunge beneath the glass floor with elevation scale walls) |
| **3D Surface** | Continuous topographical terrain for **DCF Sensitivity (WACC × g)** and **Implied Volatility Surfaces** |
| **3D Sheets** | Stack every workbook tab vertically in 3D space with corner glass support columns and **glowing cross-sheet formula beams** |
| **3D Data Cube** | Volumetric glass voxel matrix across Columns (X), Rows (Z), and Sheets (Y) |
| **Flat 2D** | Overhead heatmap grid for rapid scanning and editing |

### Built-In Wall Street Financial Models
- **3-Sheet Linked P&L Model** (`Revenue` → `Expenses` → `Net Income`)
- **LBO 3-Statement & Returns Model** (`Operating` → `Debt Schedule` → `Returns`, computing live **MOIC** & **IRR** across 86 formulas and 22 cross-sheet links)
- **DCF Valuation Sensitivity Matrix** (Enterprise Value & Equity Value across WACC × Terminal Growth Rate)
- **Portfolio Performance Matrix** (Monthly asset-class returns & P&L)
- **Implied Volatility Surface** (Strike × Expiry options vol surface)
- **CSV Drag-and-Drop Import / Export** & direct copy/paste from Microsoft Excel or Google Sheets

### Live Modeling & Analysis Tools
- **Two-Way 3D Formula Cascades:** Select any formula cell to trace glowing precedent beams *into* it, or select an assumption cell to watch beams shoot *out* to every downstream cell and sheet it drives.
- **What-If Sensitivity Scrub Slider:** Select any numeric input and drag from `-50%` to `+100%` to watch linked 3D sheets morph live.
- **Resizable Split-Pane 2D Grid:** Drag the divider left or right (up to 75% width) to work across wide spreadsheets while keeping 3D synced in real time.
- **27-Function Formula Engine:** `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `MEDIAN`, `STDEV`, `IF`, `AND`, `OR`, `IFERROR`, `ABS`, `ROUND`, `SQRT`, `POWER`, `NPV`, `IRR`, `PMT`, `FV`, `PV`, `SUMIF`, `COUNTIF`, `VLOOKUP`, `INDEX`, `MATCH`, plus `$A$1` absolute locks and `'Sheet Name'!A1:C3` cross-sheet ranges.
- **7 Curated Color Themes:** Executive Dark, Excel Classic, Neon Floor, **Bloomberg Terminal**, **Wall Street Ivory**, **Obsidian Gold**, and **Arctic Blueprint**.

---

## Windows Excel Shortcuts

Built around native Windows Excel financial-modeling muscle memory (press `F1` or `Ctrl + /` inside the app for the full interactive cheat sheet):

| Category | Shortcut | Action |
| :--- | :--- | :--- |
| **3D Formula Auditing** | `Ctrl + [` / `Ctrl + ]` | Jump to Direct Precedent / Dependent & focus in 3D |
| **Audit Jump-Back** | `F5` → `Enter` | Jump right back to origin cell (or Go To any ref) |
| **Show Formulas** | ``Ctrl + ` `` | Toggle raw formula view across the 2D grid |
| **Fill Right / Down** | `Ctrl + R` / `Ctrl + D` | Fill across/down with smart relative formula shifting |
| **Reference Locking** | `F4` *(while editing)* | Cycle `B2` → `$B$2` → `B$2` → `$B2` |
| **AutoSum** | `Alt + =` | Auto-insert `=SUM(...)` for adjacent numeric range |
| **Navigation** | `Ctrl + Arrows` / `Ctrl + Shift + Arrows` | Jump or select to edge of data region |
| **Sheet Switching** | `Ctrl + PgUp` / `Ctrl + PgDn` | Previous / Next sheet tab |
| **Number Formatting** | `Ctrl + Shift + 4 / 5 / 1 / ~` | Currency (`$`), Percent (`%`), Number (`,`), General |
| **Ribbon KeyTips** | `Alt` → `H` / `M` / `I` … | Windows Excel ribbon chord sequences (`Alt H P`, `Alt H 0/9`, `Alt M P`, `Alt I R/C`) |

---

## Architecture

100% self-contained, zero external runtime dependencies—runs instantly in any modern browser with no build step:

```text
excel-3d/
├── index.html         # Multi-tab Excel Ribbon, Formula Bar, 3D Stage & Split 2D Grid
├── styles.css         # 7 curated themes, split-pane resizer, KeyTips & modals
├── formulaEngine.js   # Recursive-descent Excel formula engine + dependency graph
├── presets.js         # Linked LBO, P&L, DCF Sensitivity, Portfolio & Vol Surface workbooks
├── renderer3d.js      # High-DPI custom 3D perspective engine (Pillars, Surface, Sheets, Cube)
└── app.js             # Workbook controller, Windows shortcut engine, What-If slider & CSV I/O
```

### Run Locally
```bash
git clone https://github.com/azimkhan20002-cmd/excel-3d.git
cd excel-3d
python3 -m http.server 8000
# Open http://localhost:8000
```

---

## License

MIT — see [LICENSE](LICENSE).
