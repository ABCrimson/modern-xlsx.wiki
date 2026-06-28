# modern-xlsx Wiki

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v1.1.1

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

## What's in v1.1.0

Bleeding-edge modernization release on the stable, API-frozen 1.0 feature set — fully upgraded toolchain and dependencies, same production-ready API.

- **Charts** — 10 chart types with fluent ChartBuilder API
- **Formula Engine** — 54 built-in Excel functions, tokenizer, parser, evaluator
- **Encryption** — Read/write password-protected files (ECMA-376 Standard & Agile)
- **Pivot Tables** — Full read/write with PivotTableBuilder API
- **Threaded Comments** — Modern Excel comment threads with reply support
- **Slicers & Timelines** — Interactive filtering controls (read/write)
- **Streaming Writer** — 100K+ row output with O(unique strings) memory
- **Rich Text** — RichTextBuilder for inline cell formatting
- **CLI Tool** — `modern-xlsx info` and `modern-xlsx convert`
- **1,711 tests** (424 Rust + 1,287 TypeScript), clippy clean, typecheck clean
- **[Full Changelog](Changelog)**