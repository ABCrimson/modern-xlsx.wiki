# FAQ

## General

### What runtimes are supported?

modern-xlsx needs a runtime with WebAssembly:
- **Node.js** 24 or newer (file operations come from the package's `node` import condition)
- **Bun** and **Deno** (file operations supported)
- **Browsers** (current versions; use `readBuffer`, `toBuffer` and `writeBlob` instead of the file functions)

CI tests Node.js 24 and 26, Bun, Deno, Chromium and a Cloudflare Worker.

### Does it run on Node.js 22 or older?

No. The package declares `"engines": { "node": ">=24.0.0" }`, and CI tests Node.js 24 and 26 only.

### Does it support `.xls` files?

No. modern-xlsx reads and writes only the OOXML `.xlsx` format (Office 2007 and later). Reading a legacy `.xls` (BIFF/OLE2) file rejects with a `ModernXlsxError` whose code is [`LEGACY_FORMAT`](#legacy_format); convert the file to `.xlsx` first.

### Is it production-ready?

It is released as 1.x and follows [Semantic Versioning](https://semver.org/). The test suites include write, read and compare round-trip tests (hyperlinks, merged cells, comments, defined names, protection and more) and hostile-input tests (malformed ZIP, OLE2, XML and encrypted files). See the [Changelog](Changelog) for what changed in each release.

## Reading files

### How do I read a file in the browser?

```typescript
import { initWasm, readBuffer } from 'modern-xlsx';

await initWasm();

const input = document.querySelector<HTMLInputElement>('input[type="file"]');
input?.addEventListener('change', async () => {
  const file = input.files?.[0];
  if (!file) return;
  const buffer = new Uint8Array(await file.arrayBuffer());
  const wb = await readBuffer(buffer);
  console.log(wb.sheetNames);
});
```

`readFile` works in Node.js, Bun and Deno only; in a browser it rejects with [`IO_ERROR`](#io_error).

### How do I access shared strings?

The reader resolves shared strings: a cell's value is its text, so you never look up shared string indices yourself.

### Can modern-xlsx read password-protected Excel files?

Yes. Pass the password in the read options; writing an encrypted file takes the same option:

```typescript
import { initWasm, readFile, Workbook } from 'modern-xlsx';

await initWasm();

// Write an encrypted file
const wb = new Workbook();
wb.addSheet('Sheet1').cell('A1').value = 'Confidential';
await wb.toFile('protected.xlsx', { password: 'mypassword' });

// Read it back
const back = await readFile('protected.xlsx', { password: 'mypassword' });
console.log(back.getSheet('Sheet1')?.cell('A1').value); // Confidential
```

Reading supports Agile and Standard encryption with AES-128, AES-192 or AES-256 keys; writing uses Agile encryption (AES-256-CBC, SHA-512). An empty string password means no encryption. `modern-xlsx/lite` has no encryption: a `password` option throws [`INVALID_ARGUMENT`](#invalid_argument). Without the right password a read rejects with [`PASSWORD_PROTECTED`](#password_protected).

## Writing files

### How do I download a file in the browser?

```typescript
import { initWasm, Workbook, writeBlob } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
wb.addSheet('Sheet1').cell('A1').value = 'Hello';

const blob = writeBlob(wb);
const url = URL.createObjectURL(blob);
const a = document.createElement('a');
a.href = url;
a.download = 'output.xlsx';
a.click();
URL.revokeObjectURL(url);
```

### Can I write formulas?

Yes. Set the `formula` property of a cell:

```typescript
import { Workbook } from 'modern-xlsx';

const ws = new Workbook().addSheet('Sheet1');
ws.cell('A1').value = 1;
ws.cell('B1').value = 2;
ws.cell('C1').formula = 'SUM(A1:B1)';
```

The file stores the formula, and Excel computes its result. To compute a result in JavaScript, use the [Formula Engine](Formula-Engine).

### Can I set date values?

Convert the date to an Excel serial number with `dateToSerial`, then apply a date number format:

```typescript
import { dateToSerial, Workbook } from 'modern-xlsx';

const wb = new Workbook();
const ws = wb.addSheet('Sheet1');

// dateToSerial counts a Date in UTC
ws.cell('A1').value = dateToSerial(new Date(Date.UTC(2024, 0, 15))); // 45306

const dateStyle = wb.createStyle().numberFormat('yyyy-mm-dd').build(wb.styles);
ws.cell('A1').styleIndex = dateStyle;
```

## Styling

### Why do I need `wb.styles`?

Styles in XLSX are shared across the workbook, not stored per cell. `build(wb.styles)` adds the style to the workbook's style table and returns its index, which you assign to any number of cells. Equal fonts, fills, borders and cell formats are reused, so building the same style twice returns the same index.

### Can I apply a style to a range?

There is no range styling call; loop over the cells:

```typescript
import { encodeCellRef, Workbook } from 'modern-xlsx';

const wb = new Workbook();
const ws = wb.addSheet('Sheet1');

const bold = wb.createStyle().font({ bold: true }).build(wb.styles);
for (let col = 0; col < 10; col++) {
  ws.cell(encodeCellRef(0, col)).styleIndex = bold; // row 0, columns A to J
}
```

## Troubleshooting

### "WASM not initialized" error

No modern-xlsx API initializes WASM on its own. Reading, writing, `validate`, `repair` or `StreamingXlsxWriter` before WASM is ready throws a `ModernXlsxError` with code `WASM_INIT_FAILED` and the message "WASM not initialized. Call initWasm() first." Await `initWasm()` once first, or await `ensureReady()` at the start of a lazily loaded feature (it initializes once and is a no-op afterwards):

```typescript
import { ensureReady, initWasm } from 'modern-xlsx';

await initWasm(); // once, at startup
await ensureReady(); // or: guard each lazily loaded entry point with this instead
```

If `initWasm()` itself fails (the binary could not be read, fetched or instantiated), it rejects with `WASM_INIT_FAILED` and the original error as `cause`; a later call retries. The web worker initializes its own WASM, so `createXlsxWorker` needs no `initWasm()` call.

### File opens but looks wrong in Excel

Check the number formats of date cells. A date serial number shows as a plain number unless the cell has a date format style.

### Large files are slow to write

In the [benchmark](Performance), cell-by-cell writes are slower than SheetJS's. For a large file, consider `StreamingXlsxWriter`: it deflates rows into a ZIP as they arrive, so memory grows with the compressed output (plus the shared string table) rather than with the sheet XML (it holds that output in memory until `finish()` returns it). Its cell values are strings, as in [Write a large file row by row](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#write-a-large-file-row-by-row) in the package README.

### Large files fail to read

A read builds the whole workbook as one JSON string before JavaScript parses it, and `ReadOptions.limits` bounds that work: `maxDecompressedSize` (default and ceiling 2 GiB), `maxCompressionRatio` (default 100, per ZIP entry), `maxEntries` (default 100,000, ceiling 1,048,576) and `maxJsonLength` (default and ceiling 536,870,888 UTF-8 bytes, V8's maximum string length). Exceeding one of the first three rejects with [`SECURITY`](#security); a read whose JSON exceeds `maxJsonLength` rejects with [`SIZE_LIMIT`](#size_limit). Raise a limit only for files you trust:

```typescript
import { initWasm, readBuffer } from 'modern-xlsx';

await initWasm();
// bytes: a Uint8Array holding the .xlsx file
declare const bytes: Uint8Array;
const wb = await readBuffer(bytes, { limits: { maxCompressionRatio: 200 } });
```

A workbook whose JSON is above the `maxJsonLength` ceiling cannot be read yet: split it into smaller workbooks. A streaming read is planned ([#31](https://github.com/ABCrimson/modern-xlsx/issues/31)). `XlsxWorker.readBuffer` takes no `limits` and reads with the defaults. The full rules are in [Limits](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#limits) in the package README and in [Limits in detail](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/limits.md).

## Browser & CDN

### How do I use modern-xlsx in the browser without a bundler?

Load the IIFE bundle `https://cdn.jsdelivr.net/npm/modern-xlsx@1.3.0/dist/modern-xlsx.min.js` (or the same path on unpkg) with a classic `<script>` tag, then use the global `ModernXlsx`, which holds every runtime export of `modern-xlsx`, from a module script. With no argument, `ModernXlsx.initWasm()` fetches `modern-xlsx.wasm` from beside the script. The full snippet and the Subresource Integrity value are in [Browser & CDN usage](Getting-Started#browser--cdn-usage).

### Can I specify a custom WASM URL?

Yes: pass a URL, or a fetch `Response`, to `initWasm()`, for example `await ModernXlsx.initWasm('https://my-cdn.example.com/modern-xlsx.wasm')`. In Node.js, `fetch` cannot load a file path or `file:` URL: there, omit the argument, or pass the bytes to `initWasmSync()`.

### What does the web worker do?

`createXlsxWorker({ workerUrl })` runs reads and writes in a module worker, off the main thread, so the page stays responsive. Serve `dist/modern-xlsx.worker.js` from your own origin and pass its URL as `workerUrl`; the worker loads `modern-xlsx.wasm` from beside itself unless you pass `wasmUrl`. `worker.readBuffer` resolves to `WorkbookData` (plain JSON; wrap it with `new Workbook(data)`), and `terminate()` rejects pending calls with [`WORKER_ERROR`](#worker_error). Setup and details: [Web workers](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#web-workers) in the package README.

### Does modern-xlsx work in Cloudflare Workers or Deno Deploy?

Yes. Cloudflare Workers import a `.wasm` file as a compiled module, so import the `modern-xlsx/wasm` subpath and pass it to `initWasmSync()`: see [examples/edge/cloudflare-worker](https://github.com/ABCrimson/modern-xlsx/tree/v1.3.0/examples/edge/cloudflare-worker). On Deno Deploy, `await initWasm()` as in Node.js: see [examples/edge/deno-deploy/main.ts](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/examples/edge/deno-deploy/main.ts).

### What's the browser bundle size?

The raw and gzip sizes of `dist/modern-xlsx.min.js` and of the full and lite WASM binaries are in [Performance](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#performance) in the package README, with the date and the commands of the measurement. The WASM binary is the larger part, and it is fetched when you call `initWasm()`.

## Error codes

Every `ModernXlsxError` carries a stable, machine-readable code in `error.code`, and `modern-xlsx` exports a constant for each (for example `SIZE_LIMIT`, and `JSON_ERROR` for the code `JSON`). The first list holds the 17 codes the Rust core produces (`ModernXlsxError::code()` in the `modern-xlsx-core` crate); an error from the core reaches JavaScript as `[CODE] message` and becomes `error.code`. The TypeScript layer adds the codes listed after them, and raises a few core codes itself, as noted. Codes are stable across minor versions.

```typescript
import { initWasm, ModernXlsxError, readBuffer, SECURITY, SIZE_LIMIT } from 'modern-xlsx';

await initWasm();

try {
  await readBuffer(new Uint8Array([1, 2, 3, 4]));
} catch (e) {
  if (e instanceof ModernXlsxError) {
    console.log(e.code); // 'UNRECOGNIZED_FORMAT'
    if (e.code === SECURITY || e.code === SIZE_LIMIT) {
      // a read limit was hit: see "Large files fail to read"
    }
  }
}
```

### Codes from the Rust core

#### ZIP_READ
The bytes could not be read or decompressed as a ZIP archive: they are not a ZIP, or the archive is truncated or damaged. Check that you passed the complete `.xlsx` file.

#### ZIP_WRITE
The archive could not be written, by `toBuffer` and the other writers or by `StreamingXlsxWriter`. This is not expected for any input: please report it with a reproducer.

#### ZIP_ENTRY
A ZIP entry could not be opened while reading, or its name is not valid. Check that the file is complete and undamaged.

#### ZIP_FINALIZE
The archive could not be finished after its entries were written. This is not expected for any input: please report it with a reproducer.

#### XML_PARSE
An OOXML part the read needs (the workbook, a worksheet, the styles, the shared strings and the like) could not be parsed: the file is malformed. A malformed optional part (comments, tables, charts and their drawings, pivot tables, threaded comments, slicers, timelines and others) does not fail the read: it is kept verbatim in `preservedEntries` and survives a write.

#### XML_WRITE
XML for a part could not be generated. `StreamingXlsxWriter.writeRow` throws it when no sheet is open: call `startSheet` first. In any other case, please report it with a reproducer.

#### INVALID_CELL_REF
A cell reference is malformed or outside `A1:XFD1048576` (16,384 columns, 1,048,576 rows). The TypeScript cell-reference helpers (`decodeCellRef`, `encodeCellRef`, `decodeRange` and the rest, and so `ws.cell()`) throw it themselves, except `decodeRow`, which throws `INVALID_ARGUMENT` for a row string outside 1 to 1,048,576; the Rust core raises it when a written cell reference is invalid, and when `StreamingXlsxWriter.writeRow` would pass row 1,048,576 or column XFD.

#### INVALID_CELL_VALUE
A cell value is invalid or missing:
- setting `cell.value` to a number that is not finite (`NaN`, `Infinity`);
- a `StreamingXlsxWriter.writeRow` cell that is not valid for its type: a `'number'` (the default type) that is not a finite number, an unrecognised boolean, an error value without a leading `#`, or a `formulaStr` cell;
- a `StreamingXlsxWriter.startSheet` name that is not a string (a `String` object included, also after `finish()`), empty, longer than 31 characters, contains `\ / * ? : [ ]` or a control character, starts or ends with an apostrophe, is `History` in any case, or repeats an earlier name as `addSheet` compares (ignoring case and canonical equivalence); `startSheet` also refuses a name that differs from an earlier one only in one of 20 letters whose case pairs are new in Unicode 18, which `addSheet` accepts;
- on write, a `sharedString` cell with no value, or a cell whose `cellMetadata` is not 1 in a workbook with no metadata part.

The message names the cell or the sheet.

#### INVALID_DATE
A date or time component is out of range when the Rust function `modern_xlsx_core::dates::date_to_serial` converts it. Only Rust callers of that function see this code: the JavaScript `dateToSerial` does not throw.

#### MISSING_PART
A part the read needs is missing: `xl/workbook.xml` is absent or empty, a sheet's relationship is not in `xl/_rels/workbook.xml.rels`, a sheet's part is not in the archive, or an encrypted file lacks an OLE2 stream decryption needs. The file is damaged or is not a real `.xlsx`.

#### SECURITY
A read refused hostile or oversized input: a ZIP entry count, total decompressed size or per-entry compression ratio above `ReadOptions.limits`, a path-traversal or duplicate entry name, an entry with zero compressed size but data, entry data that overlaps another entry or the central directory (a forged compressed size), two sheets naming one worksheet part, an OLE2 sector chain that loops or declares more bytes than it holds, an OLE2 DIFAT that lists a FAT sector twice, an encrypted package that declares more bytes than it holds, or an encryption spin count above the MS-OFFCRYPTO maximum. If the file is trusted and a limit is the cause, raise it with `ReadOptions.limits` (`ZipSecurityLimits` with `read_xlsx_with_options` in Rust); see [Large files fail to read](#large-files-fail-to-read).

#### SIZE_LIMIT
The data exceeds a hard size limit; the message names it. It is raised:
- on read, when the workbook JSON would exceed `ReadOptions.limits.maxJsonLength` (ceiling 536,870,888, V8's maximum string length). The same limit bounds the text a read copies into cells, comments, hyperlinks and kept extensions, and the memory of the records it keeps;
- on an encrypted write above 2 GiB, the most an MS-CFB version 3 stream can hold;
- when the writer completes pivot tables built in code and would add more than 1,048,576 items to one field, or more than 4,194,304 items and pivot fields in one workbook;
- when one write would generate more than 131,072 notes (VML note shapes for legacy comments and placeholders for threaded comments);
- by `sheetToCsv`, `sheetToTxt` and `sheetToHtml`, in the TypeScript layer, for a grid whose text would exceed V8's maximum string length.

A workbook above the read ceiling needs a streaming read, which is not available yet ([#31](https://github.com/ABCrimson/modern-xlsx/issues/31)); until then split the file into smaller workbooks. Details: [Limits in detail](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/limits.md).

#### PASSWORD_PROTECTED
The file is encrypted and cannot be handled: it was read without a password, or with `modern-xlsx/lite`, which cannot decrypt; the password is wrong; the integrity check fails; the encryption is unsupported or malformed; or a cipher step failed. Pass the password, as in `readBuffer(data, { password })`, and use the full `modern-xlsx` build.

#### LEGACY_FORMAT
The file is a legacy `.xls` (BIFF/OLE2) workbook, which modern-xlsx does not read. Convert it to `.xlsx` first.

#### UNRECOGNIZED_FORMAT
The bytes are not a readable workbook: neither a ZIP nor an encrypted or legacy `.xls` OLE2 file. Another OLE2 document, or a malformed OLE2 header, lands here too.

#### JSON
JSON crossing the WASM bridge (workbook data passed to a write, `validate` or `repair`, or a streaming row) is malformed or does not match the expected shape, for example a streaming cell whose `cellType` is not a known cell type. A parse error's message ends with the line and column of the problem. The exported constant is `JSON_ERROR`, so it never shadows the global `JSON`.

#### INVALID_WORKBOOK
The workbook cannot be written as given; the message names the problem. The causes:
- it has no sheets (add one with `addSheet`), or a streaming writer finished before any `startSheet`;
- two pivot caches share a `cacheId`, or a pivot table's `cacheId` names no cache;
- a theme colour of a generated theme is not 6 hex digits, or a colour string (font, fill, border, tab, conditional-format, sparkline or rich-text colour) is not 6 or 8 hex digits (`RRGGBB` or `AARRGGBB`, optional leading `#`);
- a conditional-formatting rule has more than three formulas (`formula` plus `additionalFormulas`);
- two series of a chart share an `order`, within one chart-type element or across its primary and secondary chart;
- a sheet's `sheetProtection.password` is not a 1 to 4 hex digit legacy hash (set `plainPassword` instead), or, in `modern-xlsx/lite`, which writes the legacy hash, a `plainPassword` holds a non-ASCII character (use an ASCII password or the full build).

### Codes from the TypeScript layer

These are not returned by the core's `code()`. The TypeScript layer raises them, except two cases from the WASM bridge noted below.

#### WASM_INIT_FAILED
WASM failed to initialize, or was not initialized before use; see ["WASM not initialized" error](#wasm-not-initialized-error).

#### SHEET_NOT_FOUND
`renameSheet`, `hideSheet`, `unhideSheet` or `addImage` was given a sheet name or index that matches no sheet. Check the name against `wb.sheetNames`.

#### COMMENT_NOT_FOUND
`replyToComment` was given a comment ID that matches no threaded comment on the sheet. Use the ID that `addThreadedComment` returned.

#### INVALID_ARGUMENT
An argument has the wrong type or is out of range; the message names it. Examples: a `password` option in `modern-xlsx/lite`, a `ReadOptions.limits` value that is not a finite number greater than zero (or not a safe integer for the integer fields), a sheet name that is invalid or already used, a sheet index out of range, hiding the last visible sheet, an invalid defined name or table name, and a call on a `StreamingXlsxWriter` that was disposed, or that has finished (this last case is raised by the WASM bridge). After `finish()`, an argument that is refused first keeps its own code: a sheet name that is not a string gets [`INVALID_CELL_VALUE`](#invalid_cell_value), and a row the bridge cannot deserialize gets [`JSON`](#json).

#### WASM_ERROR
An error from the WASM boundary whose message carried no recognized code, or WASM or the worker returned data of the wrong shape. Please report it with a reproducer.

#### IO_ERROR
`readFile` or `Workbook#toFile` ran outside a Node.js-compatible runtime: in browsers, workers and the IIFE bundle they have no file access, so use `readBuffer`, `toBuffer` or `writeBlob`. `writeBlob` also raises it, from the WASM bridge, when the `Blob` cannot be constructed.

#### WORKER_ERROR
A web worker transport failure: the worker crashed or was terminated (`terminate()` rejects pending calls with it), a message could not be deserialised, or a reply carried no data.

### Other exported codes

Exported for compatibility; modern-xlsx 1.3.0 raises neither.

#### INVALID_STYLE
Not raised. Build styles with `Workbook.createStyle()` and apply the returned index.

#### INVALID_FORMAT
Not raised. See the [Styling Guide](Styling-Guide) for number-format codes.

The constants come from [`packages/modern-xlsx/src/model/errors.ts`](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/src/model/errors.ts), and the core's codes from [`crates/modern-xlsx-core/src/errors.rs`](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/crates/modern-xlsx-core/src/errors.rs).
