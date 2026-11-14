# modern-xlsx wiki

<p>
  <a href="https://www.npmjs.com/package/modern-xlsx"><img alt="npm" src="https://img.shields.io/npm/v/modern-xlsx?style=flat-square&color=cb0000&label=npm&logo=npm"></a>
  <a href="https://github.com/ABCrimson/modern-xlsx/actions/workflows/ci.yml"><img alt="CI" src="https://img.shields.io/github/actions/workflow/status/ABCrimson/modern-xlsx/ci.yml?style=flat-square&branch=master&label=CI&logo=githubactions&logoColor=white"></a>
  <img alt="License" src="https://img.shields.io/badge/license-MIT-blue?style=flat-square">
  <img alt="Zero deps" src="https://img.shields.io/badge/dependencies-0-brightgreen?style=flat-square">
</p>

Guides, recipes and answers for modern-xlsx, the Rust and WebAssembly XLSX library for JavaScript and TypeScript.

**Current version:** v1.3.0

## Start here

- [Getting Started](Getting-Started): install, requirements, WASM initialization, entry points and a first workbook
- [Browser and CDN](Getting-Started#browser--cdn-usage): a classic `<script>` tag from jsDelivr or unpkg
- [Encryption](Getting-Started#encryption--password-protected-files): reading and writing password-protected files
- [FAQ](FAQ): common questions, troubleshooting and every error code
- [Examples](Examples): recipes for common tasks, from styling and formulas to browser, framework and edge setups; the maintained set is [docs/examples.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/examples.md), which the READMEs link as Recipes

## Guides

- [Styling Guide](Styling-Guide): fonts, fills, borders, alignment and number formats
- [Charts](Charts): creating, reading and writing Excel charts
- [Formula Engine](Formula-Engine): tokenizing, parsing, evaluating and rewriting formulas in TypeScript
- [Table Layout Engine](Table-Layout-Engine): styled tables from declarative options; the reference is the repository guide [docs/guide/tables.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/tables.md)
- [Barcodes and QR codes](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/barcodes.md) (repository guide)
- [Limits in detail](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/limits.md) (repository guide): what the read limits count
- [Validation issue categories](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/validation.md) (repository guide): what `validate` and `repair` report
- [Exported types](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/types.md) (repository guide): the main types, grouped by feature

## Reference

- [API Reference](API-Reference): links to the TypeDoc site and the package README's API overview
- [Feature Comparison](Feature-Comparison): links to the comparison with SheetJS, ExcelJS and other libraries
- [Performance](Performance): links to the benchmark and the WASM sizes

## Migration guides

- [Migration from SheetJS](Migration-from-SheetJS)
- [Migration from ExcelJS](Migration-from-ExcelJS)

## Project

- [Architecture](Architecture): the TypeScript API, the WASM boundary and the Rust core
- [Changelog](Changelog): links to the CHANGELOG and the release notes
- [Roadmap](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/ROADMAP.md)
- [Security policy](https://github.com/ABCrimson/modern-xlsx/security/policy): how to report a vulnerability privately

## External links

- [Documentation site](https://abcrimson.github.io/modern-xlsx/)
- [API reference (TypeDoc)](https://abcrimson.github.io/modern-xlsx/api/)
- [Playground](https://abcrimson.github.io/modern-xlsx/playground.html)
- [GitHub repository](https://github.com/ABCrimson/modern-xlsx)
- [npm package](https://www.npmjs.com/package/modern-xlsx)
- [Issue tracker](https://github.com/ABCrimson/modern-xlsx/issues)

## Latest release

v1.3.0: see the [release notes](https://github.com/ABCrimson/modern-xlsx/releases/tag/v1.3.0) for the highlights and the upgrade steps, and the [Changelog](Changelog) for every change.
