# modern-xlsx Wiki

<p>
  <a href="https://www.npmjs.com/package/modern-xlsx"><img alt="npm" src="https://img.shields.io/npm/v/modern-xlsx?style=flat-square&color=cb0000&label=npm&logo=npm"></a>
  <a href="https://github.com/ABCrimson/modern-xlsx/actions/workflows/ci.yml"><img alt="CI" src="https://img.shields.io/github/actions/workflow/status/ABCrimson/modern-xlsx/ci.yml?style=flat-square&branch=master&label=CI&logo=githubactions&logoColor=white"></a>
  <img alt="License" src="https://img.shields.io/badge/license-MIT-blue?style=flat-square">
  <img alt="Zero deps" src="https://img.shields.io/badge/dependencies-0-brightgreen?style=flat-square">
</p>

Welcome to the modern-xlsx wiki — comprehensive knowledge base for the library.

**Current version:** v1.2.0

## Quick Links

- [Getting Started](Getting-Started) — Installation, setup, and your first spreadsheet
- [Browser & CDN](Getting-Started#browser--cdn-usage) — Use directly in browsers via jsDelivr or unpkg
- [API Reference](API-Reference) — Complete API documentation
- [Styling Guide](Styling-Guide) — Fonts, fills, borders, alignment, number formats
- [Examples](Examples) — Common patterns and recipes
- [Feature Comparison](Feature-Comparison) — modern-xlsx vs SheetJS (274 features compared)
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

## What's in v1.2.0

Read-fidelity verification and XML-robustness release on the stable 1.x feature set — same production-ready API.

- **Read fidelity** — end-to-end write → read → assert suite for hyperlinks, merged cells, autofilter, tab color, comments, defined names, sheet visibility, and outline grouping
- **Corruption-proof writers** — both the default and streaming writers drop XML-1.0-illegal characters (C0 controls plus U+FFFE/U+FFFF) from all user text, so a stray control char can never produce a file Excel rejects
- **Charts** — 10 chart types with fluent ChartBuilder API
- **Formula Engine** — 54 built-in Excel functions, tokenizer, parser, evaluator
- **Encryption** — Read/write password-protected files (ECMA-376 Standard & Agile)
- **Pivot Tables** — Full read/write with PivotTableBuilder API
- **Threaded Comments** — Modern Excel comment threads with reply support
- **Slicers & Timelines** — Interactive filtering controls (read/write)
- **Streaming Writer** — 100K+ row output with O(unique strings) memory
- **Rich Text** — RichTextBuilder for inline cell formatting
- **CLI Tool** — `modern-xlsx info` and `modern-xlsx convert`
- **1,731 tests** (441 Rust + 1,290 TypeScript), clippy clean, typecheck clean
- **[Full Changelog](Changelog)**