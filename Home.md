# modern-xlsx Wiki

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v0.9.1

## Quick Links

- [Getting Started](Getting-Started) — Installation, setup, and your first spreadsheet
- [Browser & CDN](Getting-Started#browser--cdn-usage) — Use directly in browsers via jsDelivr or unpkg
- [API Reference](API-Reference) — Complete API documentation
- [Styling Guide](Styling-Guide) — Fonts, fills, borders, alignment, number formats
- [Examples](Examples) — Common patterns and recipes
- [Feature Comparison](Feature-Comparison) — modern-xlsx vs SheetJS (250 features compared)
- [Performance](Performance) — Benchmarks, optimization tips, and architecture
- [Encryption Guide](Getting-Started#encryption--password-protected-files) — Read and write encrypted XLSX files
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

## New in v0.9.1

- **35-Point Performance & Maintainability Overhaul** — `ryu` float formatting, byte-level JSON escaping, zero-alloc relationship constants, module splits for `worksheet.rs` (7K lines → 4 files) and `charts.rs` (5K lines → 4 files), O(1) sheet name cache, discriminated union Worker messages, `cargo-audit` + `npm audit` CI scanning, matrix testing (Node 24+25 × ubuntu+windows)
- **[Full Changelog](Changelog#v091--performance-quality--maintainability-overhaul)**

## New in v0.9.0

- **Pivot Tables (read-only)** — full OOXML pivot table, cache definition, and cache records parsing
  - `ws.pivotTables` read-only API
- **Threaded Comments (read + write)** — modern threaded comment threads with person management
  - `ws.addThreadedComment()` and `ws.replyToComment()` APIs
- **Slicers (read-only)** — slicer definitions and caches for pivot table filtering
- **Timelines (read-only)** — timeline definitions and caches for date-based pivot filtering
- **CLI Tool** — `modern-xlsx info` and `modern-xlsx convert` commands
- **Feature-Gated WASM** — `encryption` and `charts` Cargo features for smaller bundles
- **`ModernXlsxError`** — structured error handling with `.code` property
- **Performance** — 4-8x faster bulk read/write, XML buffer pre-allocation
- **[Full Changelog](Changelog#v090--pivot-tables-threaded-comments-slicers--timelines-2026-03-06)**