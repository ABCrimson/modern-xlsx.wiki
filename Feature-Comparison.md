# Feature Comparison: modern-xlsx vs SheetJS

> **Exhaustive capability matrix** — every feature either library supports, compared side-by-side.

| Legend | Meaning |
|--------|---------|
| :white_check_mark: | Fully supported |
| :star: | Supported + superior implementation |
| :lock: | SheetJS Pro only (paid license) |
| :x: | Not supported |
| :construction: | Partial / limited support |

---

## Scorecard

Counted from the [exhaustive 363-row matrix](https://github.com/ABCrimson/modern-xlsx/blob/master/docs/FEATURE-COMPARISON.md) in the main repository (this page is the condensed version):

| | modern-xlsx | SheetJS CE |
|---|:-:|:-:|
| **Features supported** | **307** of 363 | 205 of 363 |
| **Of which partial** | 5 | 42 |
| **Additional paid (Pro) features** | — everything is free | 55 |

**modern-xlsx wins:** Workbook ops, worksheet ops, cell ops, formulas, merge cells, styling (free), frozen panes, data validation, conditional formatting, hyperlinks, comments, named ranges, page setup, sheet protection, document properties, date utilities, number formatting, rich text, images, barcodes, charts, table layout, tables, print layout, validation/repair, web workers, performance, API design, pivot tables, threaded comments, slicers, timelines, CLI tool, feature-gated WASM

**SheetJS wins:** Read formats (18 vs 1), write formats (20 vs 1), I/O ops, sheet conversion, streaming

**Ties:** Cell reference utilities, shared strings

---

## 1. Read Format Support

| Format | modern-xlsx | SheetJS | Notes |
|--------|:-----------:|:-------:|-------|
| XLSX (Office Open XML) | :white_check_mark: | :white_check_mark: | Both full support |
| XLSM (Macro-enabled) | :x: | :white_check_mark: | Data only, no macros |
| XLSB (Binary) | :x: | :white_check_mark: | |
| XLS (BIFF8/5/4/3/2) | :x: | :white_check_mark: | Legacy Excel 97-2003 |
| XLML (SpreadsheetML 2003) | :x: | :white_check_mark: | |
| ODS (OpenDocument) | :x: | :white_check_mark: | |
| FODS (Flat ODS) | :x: | :white_check_mark: | |
| CSV | :x: | :white_check_mark: | |
| TSV / TXT | :x: | :white_check_mark: | |
| HTML tables | :x: | :white_check_mark: | |
| SYLK | :x: | :white_check_mark: | |
| DIF | :x: | :white_check_mark: | |
| PRN | :x: | :white_check_mark: | |
| ETH (EtherCalc) | :x: | :white_check_mark: | |
| DBF (dBASE) | :x: | :white_check_mark: | |
| WK1/WK3/WKS (Lotus) | :x: | :white_check_mark: | |
| QPW (Quattro Pro) | :x: | :white_check_mark: | |
| Numbers (Apple) | :x: | :white_check_mark: | Requires numbers option |

## 2. Write Format Support

| Format | modern-xlsx | SheetJS | Notes |
|--------|:-----------:|:-------:|-------|
| XLSX | :star: | :white_check_mark: | modern-xlsx: 8x smaller output |
| XLSM | :x: | :white_check_mark: | |
| XLSB | :x: | :white_check_mark: | |
| XLS (BIFF8/5) | :x: | :white_check_mark: | |
| XLS (BIFF4/3/2) | :x: | :white_check_mark: | |
| XLML | :x: | :white_check_mark: | |
| ODS / FODS | :x: | :white_check_mark: | |
| CSV | :x: | :white_check_mark: | modern-xlsx: string only via `sheetToCsv` |
| HTML | :x: | :white_check_mark: | modern-xlsx: string only via `sheetToHtml` |
| Others (SYLK, DIF, RTF, etc.) | :x: | :white_check_mark: | 10+ additional legacy formats |

## 3. I/O Operations

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Read from buffer | :white_check_mark: | :white_check_mark: | |
| Read from file | :white_check_mark: | :white_check_mark: | |
| Read sync | :x: | :white_check_mark: | modern-xlsx: async-only (WASM) |
| Write to buffer | :white_check_mark: | :white_check_mark: | |
| Write to file | :white_check_mark: | :white_check_mark: | |
| Write sync | :x: | :white_check_mark: | |
| Write to Blob (browser) | :star: | :white_check_mark: | Native WASM Blob |
| Parse CFB / ZIP | :x: | :white_check_mark: | |
| Custom FS / codepage | :x: | :white_check_mark: | |
| WASM init | :star: | :x: | |
| Encrypted XLSX read/write | :star: | :x: | Agile + Standard encryption |

## 4. Workbook Operations

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| Create / get / add / remove sheets | :white_check_mark: | :white_check_mark: (no remove) |
| Sheet visibility (`ws.state`) | :white_check_mark: | :white_check_mark: |
| Date system | :white_check_mark: | :white_check_mark: |
| Workbook views | :star: | :construction: |
| Document properties (15 fields) | :star: | :construction: |
| Serialize to JSON | :white_check_mark: | :x: |
| Validate workbook | :star: | :x: |
| Repair workbook | :star: | :x: |

## 5. Cell Operations

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Strings, numbers, booleans | :white_check_mark: | :white_check_mark: | |
| Error values | :white_check_mark: | :white_check_mark: | |
| Date values (native type) | :construction: | :white_check_mark: | Read via `cell.dateValue` getter; write via `dateToSerial()` |
| Stub/empty cells | :white_check_mark: | :white_check_mark: | Type `"stub"` / `"z"` |
| Inline strings | :white_check_mark: | :x: | |
| Formula strings (type) | :white_check_mark: | :x: | |
| Style index | :star: | :lock: | modern-xlsx free |
| Number format getter | :white_check_mark: | :white_check_mark: | `cell.numberFormat` |

## 6. Styling

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Style builder (fluent API) | :star: | :x: | |
| Font (name, size, bold, italic, color, underline, strike) | :star: | :lock: | **Free vs paid** |
| Fill (solid, 18 patterns, gradient) | :star: | :lock: | |
| Border (4 sides + diagonal, 13 styles, colors) | :star: | :lock: | |
| Alignment (H/V, wrap, rotation, indent, shrink) | :star: | :lock: | |
| Cell protection (locked/hidden) | :star: | :lock: | |
| Number format (custom/built-in) | :star: | :white_check_mark: | Community has per-cell .z |
| DXF / Cell styles / CellXf / Theme colors | :star: | :x: | |

## 7. Data Validation & Conditional Formatting

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| All validation types (list, whole, decimal, date, time, textLength, custom) | :star: | :lock: |
| Input prompts and error alerts | :star: | :lock: |
| Color scales / data bars / icon sets | :star: | :lock: |
| DXF style references / CFVO | :star: | :lock: |

## 8. Hyperlinks, Comments, Named Ranges

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| Add/remove hyperlinks with tooltip | :white_check_mark: | :white_check_mark: (no tooltip, no remove) |
| Add/remove comments | :white_check_mark: | :white_check_mark: (no remove) |
| Full CRUD named ranges | :white_check_mark: | :construction: (read-only) |

## 9. Page Setup, Protection, Frozen Panes

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Orientation, paper size, fit-to, scale | :white_check_mark: | :x: | |
| Page margins | :white_check_mark: | :white_check_mark: | |
| Sheet protection (12 granular flags + password) | :star: | :construction: | |
| Frozen panes | :white_check_mark: | :white_check_mark: | |
| Auto filter + filter columns | :star: | :white_check_mark: | |
| Headers & footers (odd/even/first) | :star: | :x: | HeaderFooterBuilder API |
| Print titles (repeating rows/cols) | :white_check_mark: | :lock: | |
| Print areas | :white_check_mark: | :lock: | |
| Row/column grouping (outline 0-7) | :star: | :lock: | Collapse/expand API |

## 10. Cell Reference & Date Utilities

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| Column ↔ letter, cell encode/decode, range encode/decode | :white_check_mark: | :white_check_mark: |
| Encode/decode row, split cell ref | :white_check_mark: | :white_check_mark: |
| Date ↔ serial, Temporal-like input | :star: | :x: |
| Parse date code | :x: | :white_check_mark: |

## 11. Number Formatting

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| Format cell value | :white_check_mark: | :white_check_mark: |
| Rich format result (text + color) | :star: | :x: |
| Load custom format / bulk table | :white_check_mark: | :white_check_mark: |
| Conditional sections | :white_check_mark: | :white_check_mark: |
| Color codes ([Red], [Color3]) | :white_check_mark: | :white_check_mark: |
| Locale codes ([$-409]) | :construction: | :white_check_mark: |

## 12. Sheet Conversion Utilities

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| AoA/JSON → sheet, sheet → JSON/CSV/HTML | :white_check_mark: | :white_check_mark: |
| Add AoA/JSON to existing sheet | :white_check_mark: | :white_check_mark: |
| Sheet → TXT | :white_check_mark: | :white_check_mark: |
| Sheet → formulae | :white_check_mark: | :white_check_mark: |
| Sheet → row objects (alias) | :x: | :white_check_mark: |
| DOM table → sheet/book | :x: | :white_check_mark: |

## 13. Streaming

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| Stream to JSON/CSV/HTML/XLML | :x: | :white_check_mark: |
| Streaming XLSX writer (`StreamingXlsxWriter`) | :star: | :x: |
| WASM streaming reader (SAX) | :star: | :x: |
| Parallel sheet parsing (rayon) | :star: | :x: |

## 14. Rich Text & Images

| Feature | modern-xlsx | SheetJS |
|---------|:-----------:|:-------:|
| RichTextBuilder (bold, italic, colored, styled) | :star: | :x: |
| Image embedding (PNG/JPEG/GIF) | :star: | :lock: |
| Charts (create) | :star: 10 types, ChartBuilder API, trendlines, error bars, 3D, combo | :lock: |

## 15. Barcode, Table Layout, Validation

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| 9 barcode types + PNG renderer + XLSX embed | :star: | :x: | |
| Table layout engine (drawTable/drawTableFromData) | :star: | :x: | |
| Native Excel Tables (ListObjects) | :star: | :lock: | Full CRUD + 60 built-in styles |
| Workbook validation & repair | :star: | :x: | |
| Web Worker support | :star: | :x: | |

## 16. Worksheet Operations

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Used range (`ws.usedRange`) | :white_check_mark: | :white_check_mark: | |
| Tab color (`ws.tabColor`) | :white_check_mark: | :construction: | |
| Dynamic array formulas (SPILL) | :white_check_mark: | :white_check_mark: | `cm="1"` attribute |

## 17. Performance

| Benchmark | modern-xlsx | SheetJS | Ratio |
|-----------|:-----------:|:-------:|:-----:|
| Read 100K rows | **faster** | baseline | ~4.2x |
| Build 100K batch (aoaToSheet vs build+write) | **faster** | baseline | ~5.8x |
| Write 10K cell-by-cell | tied | tied | ~0.9x |
| Output file size | **smaller** | baseline | ~8x |
| aoaToSheet 50K rows | **faster** | baseline | ~1.7x |
| sheetToJson 10K rows | tied | tied | ~1.0x |
| sheetToCsv 10K rows | tied | tied | ~1.0x |
| Bundle size (gzipped) | ~24 KB JS + ~650 KB WASM | ~200 KB JS | larger, fixed WASM overhead |
| Zero runtime deps | :white_check_mark: | :x: | |
| TypeScript types | 120+ types | basic | |
| Multi-threading | rayon flag | :x: | |

## 18. Advanced Features

| Feature | modern-xlsx | SheetJS | Notes |
|---------|:-----------:|:-------:|-------|
| Pivot tables (read + write) | :star: | :lock: | PivotTableBuilder + OOXML parsing |
| Threaded comments (read + write) | :star: | :x: | Modern Excel threads |
| Slicers (read + write) | :star: | :x: | Pivot table filtering, addSlicer/removeSlicer |
| Timelines (read + write) | :star: | :x: | Date-based filtering, addTimeline/removeTimeline |
| CLI tool (info/convert) | :star: | :x: | `npx modern-xlsx` |
| Feature-gated WASM | :star: | :x: | Cargo features |
| Structured error handling | :star: | :x: | `ModernXlsxError` with `.code` |

---

*See also the executable comparison suite — 117 tests covering 307 features side-by-side against SheetJS — in [`__tests__/feature-comparison.test.ts`](https://github.com/ABCrimson/modern-xlsx/blob/master/packages/modern-xlsx/__tests__/feature-comparison.test.ts), and the [exhaustive 363-row matrix](https://github.com/ABCrimson/modern-xlsx/blob/master/docs/FEATURE-COMPARISON.md) in the main repository.*
