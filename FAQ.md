# FAQ

## General

### What runtimes are supported?

modern-xlsx works in any environment with WASM support:
- **Node.js** 24+ (uses `node:fs` for file operations)
- **Bun** (full support)
- **Deno** (full support)
- **Browsers** (Chrome, Firefox, Safari, Edge — all modern versions)

### Why Node.js 24+?

The TypeScript source uses modern features available in Node.js 24+. If you need older Node.js support, you can try building from source with appropriate transpilation, but this is not officially supported.

### Does it support `.xls` files?

No. modern-xlsx only supports the OOXML `.xlsx` format (Office 2007+). The legacy `.xls` binary format is not supported.

### Is it production-ready?

Yes. The library has been stable and API-frozen since v1.0.0, and now ships **1,731 tests** (441 Rust + 1,290 TypeScript) covering reading, writing, styling, encryption, charts, pivot tables, formula evaluation, and round-trip fidelity — including a dedicated read-fidelity suite and writer hardening against malformed input.

## Reading Files

### How do I read a file in the browser?

```typescript
const input = document.querySelector('input[type="file"]');
input.addEventListener('change', async (e) => {
  const file = e.target.files[0];
  const buffer = new Uint8Array(await file.arrayBuffer());
  const wb = await readBuffer(buffer);
  console.log(wb.sheetNames);
});
```

### How do I access shared strings?

The reader resolves shared strings automatically. Cell values are returned as their actual text content — you don't need to look up SST indices manually.

### Can modern-xlsx read password-protected Excel files?

Yes! As of v0.6.0, modern-xlsx supports both reading and writing encrypted XLSX files:

```typescript
// Read encrypted file
const wb = await readFile('protected.xlsx', { password: 'mypassword' });

// Write encrypted file
await wb.toFile('output.xlsx', { password: 'newpassword' });
```

Supports Agile Encryption (Excel 2010+) and Standard Encryption (Excel 2007). Key material is automatically zeroized from memory.

## Writing Files

### How do I download a file in the browser?

```typescript
import { writeBlob } from 'modern-xlsx';

const blob = writeBlob(wb);
const url = URL.createObjectURL(blob);
const a = document.createElement('a');
a.href = url;
a.download = 'output.xlsx';
a.click();
URL.revokeObjectURL(url);
```

### Can I write formulas?

Yes! Set the `formula` property on a cell:

```typescript
ws.cell('C1').formula = 'SUM(A1:B1)';
```

The formula will be preserved in the file. Excel will calculate the result when the file is opened.

### Can I set date values?

Use `dateToSerial` to convert a Date to an Excel serial number, then apply a date number format:

```typescript
import { dateToSerial } from 'modern-xlsx';

ws.cell('A1').value = dateToSerial(new Date(2024, 0, 15));

const dateStyle = wb.createStyle()
  .numberFormat('yyyy-mm-dd')
  .build(wb.styles);
ws.cell('A1').styleIndex = dateStyle;
```

## Styling

### Why do I need `wb.styles`?

Styles in XLSX are shared across the workbook, not stored per-cell. The `build(wb.styles)` call adds the style definition to the workbook's shared style table and returns an index. Assigning that index to a cell is very efficient — it's just setting a number.

### Can I apply a style to a range?

There's no built-in range styling, but you can loop:

```typescript
const bold = wb.createStyle().font({ bold: true }).build(wb.styles);
for (let col = 0; col < 10; col++) {
  ws.cell(encodeCellRef(0, col)).styleIndex = bold;
}
```

## Troubleshooting

### "WASM not initialized" error

You forgot to call `initWasm()` before using the library:

```typescript
import { initWasm } from 'modern-xlsx';
await initWasm(); // must be called first
```

### File opens but looks wrong in Excel

Check that you're using the correct number format for dates. Raw serial numbers display as plain numbers unless you apply a date format style.

### Large files are slow to write

Writing performance scales with cell count. For very large files (500K+ cells), consider:
- Using `aoaToSheet` for batch cell creation
- Splitting data across multiple sheets
- Reducing the number of unique styles (each unique combination creates a new style entry)

## Browser & CDN

### How do I use modern-xlsx in the browser without a bundler?

Use the IIFE bundle from jsDelivr or unpkg:

```html
<script src="https://cdn.jsdelivr.net/npm/modern-xlsx@1.2.0/dist/modern-xlsx.min.js"></script>
```

The full API is available on `window.ModernXlsx`. The WASM binary is auto-fetched from the same CDN.

### Can I specify a custom WASM URL?

Yes — pass a URL to `initWasm()`:

```typescript
await ModernXlsx.initWasm('https://my-cdn.com/modern-xlsx.wasm');
```

### How do Web Workers help with performance?

Web Workers run XLSX parsing/writing in a separate thread, keeping the main thread responsive for UI interactions. Use `createXlsxWorker()` to set this up:

```typescript
const worker = createXlsxWorker({ workerUrl: '/modern-xlsx.worker.js' });
const data = await worker.readBuffer(xlsxBytes);
worker.terminate();
```

### Does modern-xlsx work in Cloudflare Workers / Deno Deploy?

Yes. See the examples in `examples/cloudflare-worker/` and `examples/deno-deploy/`. Both support WASM modules natively.

### What's the browser bundle size?

The IIFE bundle is ~78 KB (24 KB gzipped) plus the ~1.9 MB WASM binary. The WASM binary is fetched lazily on `initWasm()`.

## Error Codes

Every `ModernXlsxError` carries a stable, machine-readable code (Rust: `error.code()`; TypeScript: `error.code`). The Rust error type additionally exposes actionable `help()` text and a `docs_url()` deep link to the matching entry below. Codes are guaranteed stable across minor versions.

The TypeScript layer also raises five codes of its own that never originate in the Rust core: `COMMENT_NOT_FOUND`, `SHEET_NOT_FOUND`, `INVALID_ARGUMENT`, `WASM_ERROR` (unrecognized error from the WASM boundary), and `WASM_INIT_FAILED`.

### ZIP_READ
The bytes are not a valid ZIP/XLSX archive or are truncated. Verify you passed a complete `.xlsx` file.

### ZIP_WRITE
Failed while assembling the workbook archive — usually an internal bug; please report it with a reproducer.

### ZIP_ENTRY
Failed while writing an entry into the workbook archive — usually an internal bug; please report it.

### ZIP_FINALIZE
Failed while finalizing the workbook archive — usually an internal bug; please report it.

### XML_PARSE
An OOXML part could not be parsed. The file may be malformed or use a feature modern-xlsx does not yet read.

### XML_WRITE
Failed while generating XML — usually an internal bug; please report it.

### INVALID_CELL_REF
Use A1-style references (e.g. `"B2"`): columns A–XFD, rows 1–1048576.

### INVALID_CELL_VALUE
The value is out of range or does not match its cell type.

### INVALID_STYLE
Build styles via `Workbook.createStyle()` / `StyleBuilder` and apply the returned index.

### INVALID_DATE
Excel date serials must be valid; convert dates with `dateToSerial()`.

### INVALID_FORMAT
The number-format code is invalid; see the [Styling Guide](Styling-Guide) for supported tokens.

### MISSING_PART
The workbook is missing a required OOXML part and is likely corrupted or not a real `.xlsx`.

### SECURITY
A security limit (e.g. zip-bomb / entry-count) was exceeded. If the file is trusted, raise the limits via `ZipSecurityLimits`.

### PASSWORD_PROTECTED
The file is encrypted — read it with the password-enabled API (e.g. `readWithPassword`).

### LEGACY_FORMAT
Legacy `.xls` (BIFF/OLE2) files are not supported; convert to `.xlsx` first.

### UNRECOGNIZED_FORMAT
The bytes are not a recognized XLSX/OOXML file.

### IO_ERROR
An underlying I/O operation failed; check the path/permissions or the provided reader.
