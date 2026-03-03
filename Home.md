# modern-xlsx Wiki

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v0.5.0

## Quick Links

- [Getting Started](Getting-Started) — Installation, setup, and your first spreadsheet
- [Browser & CDN](Getting-Started#browser--cdn-usage) — Use directly in browsers via jsDelivr or unpkg
- [API Reference](API-Reference) — Complete API documentation
- [Styling Guide](Styling-Guide) — Fonts, fills, borders, alignment, number formats
- [Examples](Examples) — Common patterns and recipes
- [Feature Comparison](Feature-Comparison) — modern-xlsx vs SheetJS (250 features compared)
- [Performance](Performance) — Benchmarks, optimization tips, and architecture
- [FAQ](FAQ) — Common questions and troubleshooting

## Migration Guides

- [Migration from SheetJS](Migration-from-SheetJS) — Side-by-side API comparison
- [Migration from ExcelJS](Migration-from-ExcelJS) — ExcelJS → modern-xlsx patterns

## Project

- [Architecture](Architecture) — Rust WASM + TypeScript hybrid design
- [Changelog](Changelog) — Release history

## External Links

- [GitHub Repository](https://github.com/ABCrimson/modern-xlsx)
- [npm Package](https://www.npmjs.com/package/modern-xlsx)
- [Documentation Site](https://abcrimson.github.io/modern-xlsx)
- [Interactive Playground](https://abcrimson.github.io/modern-xlsx/playground.html)
- [Issue Tracker](https://github.com/ABCrimson/modern-xlsx/issues)

## New in v0.5.0

- **Excel Tables (ListObjects)** — full OOXML table read/write with 60 built-in styles, CRUD API
- **Headers & Footers** — `HeaderFooterBuilder` fluent API with formatting codes
- **Row/Column Grouping** — outline levels 0-7 with collapse/expand support
- **Print Titles & Areas** — repeating rows/columns and print area configuration
- **Parity Sprint** — closed 7 categories where SheetJS previously beat or tied modern-xlsx
  - `encodeRow()`, `decodeRow()`, `splitCellRef()` — full cell reference utility parity
  - `ws.usedRange`, `ws.tabColor` — worksheet computed range and tab color
  - `cell.numberFormat`, `cell.dateValue` — cell format resolution and date detection
  - `formatCellRich()`, `loadFormat()`, conditional sections, color codes — advanced number formatting
  - `sheetToTxt()`, `sheetToFormulae()` — sheet conversion utilities
  - `dynamicArray` flag, stub cell type, 6 new document properties
- **[Full Changelog](Changelog#v050--tables-print-layout--parity-sprint-2026-03-03)**