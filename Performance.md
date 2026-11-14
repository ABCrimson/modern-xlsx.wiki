# Performance

The read, write and file-size benchmark against SheetJS is in the package README, with the machine and date it was measured on; in that run modern-xlsx reads faster and SheetJS writes faster. The WebAssembly sizes and how they are measured are in `docs/perf-size.md`.

- [Package README: Performance at v1.3.0](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#performance)
- [docs/perf-size.md: final figures and budgets](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/perf-size.md#final-figures-and-budgets)

To reproduce it, run `pnpm build` once from the repository root (it needs wasm-pack and builds both WebAssembly builds and `dist/`), then `pnpm -C packages/modern-xlsx bench`, which rebuilds `dist/` and runs `vitest bench`.

Last synced: 1.3.0
