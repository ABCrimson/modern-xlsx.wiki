# modern-xlsx Wiki

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v0.6.1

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

## New in v0.6.0

- **File Encryption (read/write)** — full ECMA-376 Agile & Standard encryption support
  - Read password-protected XLSX files created by Excel, LibreOffice, Google Sheets
  - Write encrypted XLSX files with AES-256-CBC + SHA-512 (Agile Encryption)
  - `readBuffer(data, { password })` and `wb.toBuffer({ password })` — simple API
  - Standard Encryption (legacy) — SHA-1 / AES-128-ECB for older Excel formats
  - OLE2 compound document detection, parsing, and writing
  - SensitiveKey RAII — automatic zeroization of key material in memory
  - Constant-time password verification — timing-safe comparisons
  - HMAC-SHA-512 integrity verification for tamper detection
- **[Full Changelog](Changelog#v060--security--encryption-2026-03-04)**