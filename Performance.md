# Performance

## Benchmarks

Benchmarks run on Node 26, single thread, against SheetJS (`xlsx` 0.20.3). Figures are **indicative and hardware-dependent** — measure your own workload.

| Operation | modern-xlsx | SheetJS CE | Factor |
|-----------|------------:|-----------:|-------:|
| **Read 100K rows** | 494 ms | 2,072 ms | **4.2x faster** |
| **Read 10K rows** | 52 ms | 177 ms | **3.4x faster** |
| **Build 100K** (`aoaToSheet`) | 260 ms | 1,504 ms¹ | **5.8x faster** |
| **Build 50K** (`aoaToSheet`) | 57 ms | 96 ms | **1.7x faster** |
| **Write 10K** (cell-by-cell) | 180 ms | 159 ms | ~parity |
| sheetToCsv / sheetToJson (10K) | — | — | ~parity |

¹ modern-xlsx figure is the `aoaToSheet` build only; the SheetJS figure is build + write.

### Output File Size

modern-xlsx writes far smaller files thanks to shared-string deduplication and DEFLATE compression:

| Rows | modern-xlsx | SheetJS | Factor |
|------|------------:|--------:|-------:|
| 10K | 0.49 MB | 4.1 MB | **~8x smaller** |
| 100K | ~5 MB | ~40 MB | **~8x smaller** |

**Summary:** the biggest wins are **read speed** (3–4x faster) and **output file size** (~8x smaller). Bulk builds via `aoaToSheet` are also meaningfully faster. Cell-by-cell writes and CSV/JSON conversions land roughly at parity with SheetJS. modern-xlsx is not faster at *everything* — it is optimized for reading large workbooks quickly and producing compact files.

## Why It's Fast

### Rust WASM Core

The heavy lifting — ZIP decompression, XML parsing, shared string table lookup, and style resolution — runs in compiled WASM at near-native speed. The WASM sandbox also provides memory safety guarantees.

### JSON Bridge

Data crosses the WASM boundary as a JSON string (serialized with `serde_json` in Rust, parsed with `JSON.parse` in JS). This is **8-13x faster** than `serde_wasm_bindgen` for large workbooks because:

1. JSON serialization in Rust is heavily optimized (itoa, ryu)
2. `JSON.parse` is one of the fastest built-in JS operations
3. Avoids thousands of individual WASM boundary crossings

### SAX-Style XML Parsing

The Rust core uses `quick-xml` in SAX (streaming) mode rather than building a DOM tree. This keeps memory usage proportional to the current element being processed, not the entire document.

### Inline SST Remapping

When writing, the shared string table is built and indices are remapped inline during XML generation — avoiding a full worksheet clone that earlier versions required.

## Optimization Tips

### Batch APIs

Use `aoaToSheet` / `jsonToSheet` instead of setting cells one by one:

```typescript
// Fast — batch API
const ws = aoaToSheet(data);

// Slower — individual cell access
for (const [r, row] of data.entries()) {
  for (const [c, val] of row.entries()) {
    ws.cell(encodeCellRef(r, c)).value = val;
  }
}
```

### Limit Rows on Read

Use `sheetRows` to limit how many rows are parsed:

```typescript
const first100 = sheetToJson(ws, { sheetRows: 100 });
```

### Initialize Once

Call `initWasm()` once at startup, not before every operation:

```typescript
// Good
await initWasm();
// ...later, many operations...

// Bad — redundant (safe but wasteful)
await initWasm();
const wb1 = await readFile('a.xlsx');
await initWasm(); // unnecessary
const wb2 = await readFile('b.xlsx');
```

## Bundle Size

| Component | Size |
|-----------|------|
| WASM binary | ~1.9 MB (~650 KB gzipped) |
| JS (minified IIFE) | ~78 KB (~24 KB gzipped) |
| **Total** | **~2.0 MB (~675 KB gzipped)** |

The WASM binary is loaded asynchronously and can be cached by the browser/runtime. The JS code is tree-shakable — unused utilities are eliminated by bundlers.

## v0.9.1 Optimizations

The v0.9.1 release focused on eliminating unnecessary allocations in hot paths:

### `ryu` Float Formatting

All f64-to-string conversions in worksheet JSON serialization and chart value output now use the `ryu` crate, which provides 2-6x faster formatting than `format!("{}", f)` by using the Ryu algorithm (Ulf Adams, PLDI 2018).

### Byte-Level JSON Escaping

The custom JSON string escaper was rewritten to batch-copy safe byte spans via `memcpy` instead of iterating character-by-character. This significantly reduces overhead when serializing large string values (shared strings, cell formulas).

### Zero-Alloc Relationship Constants

Relationship fields now use `Cow<'static, str>`, allowing well-known OOXML namespace URIs and relationship types to be borrowed as static string references with zero heap allocation.

### `itoa`-Based rId Generation

A new `make_rid()` helper uses `itoa::Buffer` for stack-based integer formatting, eliminating 21 `format!("rId{}", n)` heap allocations across the writer pipeline.
