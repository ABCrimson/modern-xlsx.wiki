# Architecture

modern-xlsx has three layers: the TypeScript API (the `modern-xlsx` npm package), the WASM boundary built with wasm-bindgen (the `modern-xlsx-wasm` crate), and the Rust core (the `modern-xlsx-core` crate), which does the ZIP, XML, shared string and style work.

![Architecture of modern-xlsx in three layers: the TypeScript API (the modern-xlsx package), the WASM boundary built with wasm-bindgen, and the Rust core (the modern-xlsx-core crate). Read path: readBuffer, or readFile which loads the bytes and calls readBuffer, passes the bytes to the WASM read(data, limits). The Rust core detects whether the file is ZIP or OLE2, unzips it within the ZIP limits, SAX-parses each part with quick-xml and streams a JSON string of at most maxJsonLength bytes back across the boundary, where JSON.parse turns it into a Workbook. Write path: Workbook.toBuffer() passes JSON.stringify output to the WASM write(json); the Rust core decodes it with serde_json into WorkbookData, writes the parts with the shared string table built inline, zips them with Deflate at level 6 and returns a Uint8Array. Encryption is a Cargo feature in the full build only, not in /lite: it gates the WASM exports readWithPassword and writeWithPassword, which decrypt and encrypt as listed.](https://raw.githubusercontent.com/ABCrimson/modern-xlsx/v1.3.0/docs/assets/readme/architecture-light.svg)

## Read path

1. `readBuffer(bytes)`, or `readFile(path)`, which loads the bytes and calls `readBuffer`, passes the bytes and the optional `ReadOptions.limits` to the WASM export `read(data, limits)`.
2. The core detects the format (`crates/modern-xlsx-core/src/ole2/detect.rs`): a ZIP package is read; an OLE2 file is an encrypted package (read with a password) or a legacy `.xls` file, which fails with `LEGACY_FORMAT`; another OLE2 file, and anything that is neither ZIP nor OLE2, fails with `UNRECOGNIZED_FORMAT`.
3. `read_zip_entries` (`crates/modern-xlsx-core/src/zip/reader.rs`) unzips every entry under `ZipSecurityLimits`.
4. Each part is SAX-parsed with quick-xml by its module in `crates/modern-xlsx-core/src/ooxml/`. Worksheet rows are written straight to JSON while each sheet is parsed; the other fields go through `serde_json` (`read_xlsx_json` in `crates/modern-xlsx-core/src/reader.rs`). Parts the core does not model, and optional parts that fail to parse, are kept verbatim in `preservedEntries` and written back.
5. The JSON string, at most `maxJsonLength` bytes, crosses the boundary, and `JSON.parse` turns it into a `Workbook`.

## Write path

1. `Workbook.toBuffer()` passes the output of `JSON.stringify` to the WASM export `write(json)`.
2. The core decodes it with `serde_json` into `WorkbookData`.
3. `write_xlsx` (`crates/modern-xlsx-core/src/writer.rs`) builds the shared string table from the text of the shared-string cells and fills in each cell's string index while it writes the worksheet XML.
4. `write_zip` (`crates/modern-xlsx-core/src/zip/writer.rs`) compresses every entry with Deflate at level 6 and returns the package as a `Uint8Array`.

`StreamingXlsxWriter` takes another route: the WASM `StreamingWriter` class wraps `StreamingWriterCore` (`crates/modern-xlsx-core/src/streaming_writer.rs`), which renders each row into one reused buffer and deflates it straight into a ZIP held in memory, so the uncompressed worksheet XML is never held whole. The compressed archive stays in memory until `finish()` returns it.

## The JSON bridge

Workbook data crosses the boundary as one JSON string or one byte array: `read` takes the file's bytes (and the limits as a small JSON string) and returns the whole workbook as one JSON string, and `write` takes one JSON string and returns the package bytes. The cells are not handed over one by one, so one call crosses the boundary once whatever the size of the workbook. The streaming writer is the exception: it crosses once per row. The core formats integers with `itoa` and floats with `zmij`, the formatter `serde_json` uses. Errors cross as a `JsError` whose message is `[CODE] message`, and the TypeScript side turns it into a `ModernXlsxError` with that `code`.

## Encryption feature gate

The `encryption` Cargo feature, on by default in both crates, compiles the crypto dependencies (`digest`, `sha2`, `sha1`, `hmac`, `aes`, `cbc`, `constant_time_eq`, `getrandom`, `zeroize`), the module `ole2::crypto` and the WASM exports `readWithPassword` and `writeWithPassword`. Format detection, the MS-CFB reader and writer and the `EncryptionInfo` parser are built in every build, so a build without the feature still names encrypted and `.xls` files precisely.

The package ships two WebAssembly builds: `wasm/` with encryption, used by `modern-xlsx`, and `wasm-lite/`, built with `--no-default-features`, used by `modern-xlsx/lite`. The lite entry rejects a password.

A second feature, `parallel`, parses the worksheets of the Rust model readers (`read_xlsx`, `read_xlsx_with_options`) on rayon's thread pool. The JSON readers parse sheets one after another, and the WASM crate does not enable it.

## Limits and the expansion budget

A read builds the whole workbook as one JSON string before JavaScript parses it, so `ReadOptions.limits` bounds the work:

| Limit | Default | Ceiling | Error |
|---|---|---|---|
| `maxDecompressedSize` | 2 GiB (2,147,483,648 bytes) | 2 GiB | `SECURITY` |
| `maxCompressionRatio` | 100 (per ZIP entry) | none | `SECURITY` |
| `maxEntries` | 100,000 | 1,048,576 | `SECURITY` |
| `maxJsonLength` | 536,870,888 bytes | 536,870,888 bytes (V8's maximum string length) | `SIZE_LIMIT` |

A value above a ceiling is lowered to it. A value that is not a finite number above zero, or not a safe integer for the three counts, throws `INVALID_ARGUMENT`.

```ts
import { initWasm, readBuffer, Workbook } from 'modern-xlsx';

await initWasm();
const source = new Workbook();
source.addSheet('Data').cell('A1').value = 'Hello';
const bytes = await source.toBuffer();

// Tighter limits for files from strangers
const MiB = 1024 * 1024;
const wb = await readBuffer(bytes, { limits: { maxEntries: 10_000, maxJsonLength: 128 * MiB } });
console.log(wb.sheetNames); // [ 'Data' ]
```

The ZIP limits do not stop a small file whose parts name one string from many places (a shared string from many cells, a comment author from many notes). Each read keeps one `ExpansionBudget` (in `crates/modern-xlsx-core/src/ooxml/shared_strings.rs`) with two counts, each held to `maxJsonLength` on its own: the bytes of text it copies this way, and the memory of the records it keeps (defined names, shared string entries and rich text runs, style records, chart series and axes, threaded comments, worksheet lists). The read fails with `SIZE_LIMIT` as soon as either count passes the limit. The [threat model](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/security/threat-model.md) describes every check, the parts that are bounded only by their size, and the tests for each; [Limits in detail](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/limits.md) explains what `maxJsonLength` counts.

## Rust core modules

In `crates/modern-xlsx-core/src/`:

| Module | Purpose |
|---|---|
| `lib.rs` | `WorkbookData`, `SheetData` and the crate's public entry points |
| `reader.rs` | Read orchestrator (ZIP -> parts -> `WorkbookData` or JSON) |
| `writer.rs` | Write orchestrator (`WorkbookData` -> XML parts -> ZIP); builds the shared string table inline |
| `streaming_writer.rs` | `StreamingWriterCore`: deflates rows into ZIP entries as they arrive |
| `zip.rs`, `zip/` | The ZIP container of the package and the read limits (`ZipSecurityLimits`) |
| `ooxml.rs`, `ooxml/` | One module per OOXML part |
| `dates.rs` | Excel date serials in the 1900 and 1904 date systems |
| `errors.rs` | `ModernXlsxError` and its stable `code()` |
| `validate.rs` | Workbook validation and repair |
| `ole2.rs`, `ole2/` | OLE2 compound files (MS-CFB) and MS-OFFCRYPTO encryption; detection is always built, the crypto sits behind the `encryption` feature |

### OOXML parts

In `crates/modern-xlsx-core/src/ooxml/`:

| Module | OOXML part |
|---|---|
| `workbook.rs` | `xl/workbook.xml` |
| `worksheet.rs`, `worksheet/` | `xl/worksheets/sheet*.xml`: SAX driver (`driver.rs`), shared SAX helpers and read entry points (`parser.rs`), struct and JSON row sinks (`sink_struct.rs`, `sink_json.rs`), JSON escaping and number helpers (`json.rs`), XML writer (`writer.rs`) |
| `shared_strings.rs` | `xl/sharedStrings.xml` |
| `styles.rs` | `xl/styles.xml` |
| `theme.rs` | `xl/theme/theme1.xml` |
| `relationships.rs` | `*.rels` files |
| `content_types.rs` | `[Content_Types].xml` |
| `doc_props.rs` | `docProps/core.xml`, `docProps/app.xml` |
| `comments.rs` | `xl/comments*.xml` |
| `vml.rs` | `xl/drawings/vmlDrawing*.vml` (note drawings) |
| `threaded_comments.rs` | `xl/threadedComments/`, `xl/persons/person.xml` |
| `tables.rs` | `xl/tables/table*.xml` |
| `charts.rs`, `charts/` | `xl/charts/chart*.xml`: parser, writer and types |
| `pivot_table.rs` | Pivot tables, pivot cache definitions and records |
| `slicers.rs` | `xl/slicers/`, `xl/slicerCaches/` |
| `timelines.rs` | `xl/timelines/`, `xl/timelineCaches/` |
| `calc_chain.rs` | `xl/calcChain.xml` |

The `reader/`, `writer/`, `validate/`, `ooxml/styles/` and `ooxml/pivot_table/` directories hold only the module's tests (`tests.rs`).

`cell.rs` (A1 references and sheet limits), `color.rs` (the SpreadsheetML colour type) and `xml.rs` (XML decoding and formatting helpers) are shared building blocks.

## TypeScript package

In `packages/modern-xlsx/src/`: `model/` holds `Workbook`, `Worksheet`, `Cell`, the public types and `ModernXlsxError`; `format/` number formats, dates and cell references; `authoring/` the chart, pivot, style, rich text, header and footer and table builders; `io/` the sheet conversion helpers and `StreamingXlsxWriter`; `formula/` the formula engine; `barcode/` the barcode encoders.

tsdown builds `dist/`, which the package exports as:

| Export | File | Use |
|---|---|---|
| `modern-xlsx` | `dist/index.mjs` | ESM for Node.js, Deno, Bun and bundlers |
| `modern-xlsx/lite` | `dist/index-lite.mjs` | The same API without encryption, on the lite WebAssembly build |
| `modern-xlsx/browser` | `dist/modern-xlsx.min.js` | IIFE for a script tag; exposes `window.ModernXlsx` and finds `modern-xlsx.wasm` next to the script |
| `modern-xlsx/worker` | `dist/modern-xlsx.worker.js` | Web worker that loads its own WebAssembly instance on its first request |
| `modern-xlsx/wasm` | `wasm/modern_xlsx_wasm_bg.wasm` | The WebAssembly binary |

The [repository layout in AGENTS.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/AGENTS.md) maps the whole repository, including the tests, fuzz targets, examples and scripts.
