# modern-xlsx Wiki

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v0.7.0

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

## New in v0.7.0

- **Formula Engine** — complete formula tokenizer, parser, evaluator, and 54 built-in Excel functions
  - `evaluateFormula(formula, context)` — evaluate any formula without Excel
  - `createDefaultFunctions()` — 54 built-in functions (SUM, VLOOKUP, IF, etc.)
  - `parseFormula()` → AST → `serializeFormula()` — full roundtrip fidelity
  - `rewriteFormula()` — adjust references on row/column insert/delete
  - `expandSharedFormula()` — derive child formulas from master + offset
  - `resolveRef()` / `resolveRange()` — resolve cell references to values
- **[Full Changelog](Changelog#v070--formula-engine-2026-03-04)**