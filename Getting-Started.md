# Getting started

Read, write, style and encrypt Excel .xlsx files in JavaScript and TypeScript, with a Rust core compiled to WebAssembly.

## Installation

```bash
npm install modern-xlsx
# or
pnpm add modern-xlsx
# or
yarn add modern-xlsx
```

### Requirements

- A runtime with WebAssembly: Node.js 24 or newer, Bun, Deno or a current browser.
- TypeScript 5.7 or newer to type-check against the bundled declarations. A project that type-checks library declarations (`skipLibCheck: false`) also needs the `esnext` and `dom` libs: see [TypeScript setup](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#typescript-setup) in the package README.

## Quick start

```typescript
import * as xlsx from 'modern-xlsx';

await xlsx.initWasm();

// Build a workbook
const wb = new xlsx.Workbook();
const ws = wb.addSheet('Scores');
ws.cell('A1').value = 'Name';
ws.cell('B1').value = 'Score';
ws.cell('A2').value = 'Alice';
ws.cell('B2').value = 95;

// Style the header row
const header = wb.createStyle();
header.font({ bold: true });
const bold = header.build(wb.styles);
ws.cell('A1').styleIndex = bold;
ws.cell('B1').styleIndex = bold;

// Write it and read it back (Node.js,
// Bun, Deno; in a browser, use
// writeBlob(wb) and readBuffer(bytes))
const file = 'scores.xlsx';
await wb.toFile(file);
const back = await xlsx.readFile(file);
const sheet = back.getSheet('Scores');
console.log(sheet?.cell('B2').value); // 95
```

## Initialize WASM

No API initializes WASM on its own. Before any read, write, `validate`, `repair` or `StreamingXlsxWriter` call, await `initWasm()` once; a call made before it throws a `ModernXlsxError` with code `WASM_INIT_FAILED`.

```typescript
import { initWasm } from 'modern-xlsx';

await initWasm();
```

With no argument, Node.js, Bun and Deno read the package's own binary from disk, the IIFE bundle fetches `modern-xlsx.wasm` from beside its script, and with a bundler the wasm-bindgen glue resolves the binary next to itself. Pass a URL or a fetch `Response` when the binary is elsewhere, or call `initWasmSync()` with a `WebAssembly.Module` or the bytes. To guard a lazily loaded feature, await `ensureReady()`, which initializes on its first call and is a no-op afterwards. Details: [Initialization](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#initialization) in the package README.

## Entry points

| Import                | Use it for                                                                                                     |
| --------------------- | -------------------------------------------------------------------------------------------------------------- |
| `modern-xlsx`         | The full API (ESM).                                                                                            |
| `modern-xlsx/lite`    | The same API on the smaller lite WASM build, which has no encryption.                                          |
| `modern-xlsx/browser` | A classic `<script>` tag: the IIFE bundle `dist/modern-xlsx.min.js` defines the global `ModernXlsx`.           |
| `modern-xlsx/worker`  | The module-worker script `dist/modern-xlsx.worker.js` that `createXlsxWorker({ workerUrl })` loads.            |
| `modern-xlsx/wasm`    | The raw full WASM binary for `initWasmSync`, in runtimes that import `.wasm` as a module (Cloudflare Workers). |

`modern-xlsx/lite` has no standalone barcode exports and no `createXlsxWorker`; the package README's [Runtimes and entry points](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#runtimes-and-entry-points) has the details.

## Write a file

```typescript
import { initWasm, Workbook, writeBlob } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
wb.addSheet('Sheet1').cell('A1').value = 'Hello';

await wb.toFile('output.xlsx'); // Node.js, Bun, Deno
const bytes = await wb.toBuffer(); // Uint8Array, any environment
const blob = writeBlob(wb); // Blob, for a browser download
```

`toFile` and `readFile` need file access, which only Node.js, Bun and Deno have. In browsers, in workers and in the IIFE bundle they reject with a `ModernXlsxError` whose code is `IO_ERROR`; use `readBuffer`, `toBuffer` or `writeBlob` there.

## Read a file

```typescript
import { initWasm, readBuffer, readFile } from 'modern-xlsx';

await initWasm();

// From a file path (Node.js, Bun, Deno)
const fromDisk = await readFile('output.xlsx');
console.log(fromDisk.sheetNames); // [ 'Sheet1' ]

// From bytes (any environment)
const bytes = await fromDisk.toBuffer(); // a Uint8Array of a .xlsx file
const fromBytes = await readBuffer(bytes);
console.log(fromBytes.getSheet('Sheet1')?.cell('A1').value);
```

---

## Browser & CDN usage

The IIFE bundle `dist/modern-xlsx.min.js` (the `modern-xlsx/browser` entry) defines the global `ModernXlsx` with every runtime export of `modern-xlsx`; no bundler is needed. Load it with a classic `<script>` tag and use the global from a module script, since top-level `await` needs one:

```html
<script src="https://cdn.jsdelivr.net/npm/modern-xlsx@1.3.0/dist/modern-xlsx.min.js"></script>
<script type="module">
  // With no argument, initWasm() fetches modern-xlsx.wasm from beside modern-xlsx.min.js
  await ModernXlsx.initWasm();

  const wb = new ModernXlsx.Workbook();
  wb.addSheet('Sheet1').cell('A1').value = 'Hello from the CDN';

  const blob = ModernXlsx.writeBlob(wb);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'hello.xlsx';
  a.click();
  URL.revokeObjectURL(url);
</script>
```

The same file is on unpkg: `https://unpkg.com/modern-xlsx@1.3.0/dist/modern-xlsx.min.js`. If you host the files yourself, put `modern-xlsx.wasm` beside `modern-xlsx.min.js` (both are in the package's `dist/`), or pass its URL to `initWasm()`.

Pin the exact version, as above. For Subresource Integrity, add an `integrity="sha384-..."` attribute with `crossorigin="anonymous"`: the [v1.3.0 release](https://github.com/ABCrimson/modern-xlsx/releases/tag/v1.3.0) lists the SHA-384 value of its `dist/modern-xlsx.min.js` under "CDN integrity". To compute it from the file itself, run `openssl dgst -sha384 -binary modern-xlsx.min.js | openssl base64 -A`.

Bundlers and import maps, web workers (`createXlsxWorker`, which initializes its own WASM) and Cloudflare Workers are covered in the package README: [Runtimes and entry points](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#runtimes-and-entry-points).

---

## Encryption — password-protected files

modern-xlsx reads Agile and Standard encrypted workbooks and writes Agile encryption (AES-256, SHA-512) in the full build; `modern-xlsx/lite` has no encryption. Usage, options and limits: [Package README: Encrypt a workbook](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#encrypt-a-workbook) and [docs/examples.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/examples.md#encryption--password-protected-files).

---

## Command line

The package installs a `modern-xlsx` command:

```bash
# Show sheet names, row counts and dimensions
npx modern-xlsx info report.xlsx

# Convert every sheet to JSON (the default format)
npx modern-xlsx convert report.xlsx output.json

# Export one sheet (0-based index) as CSV
npx modern-xlsx convert report.xlsx sheet1.csv --sheet 0 --format csv
```

The output format comes from `--format`, not from the file name. Usage and exit codes: [Command line](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#command-line) in the package README.

## Next steps

- [Styling Guide](Styling-Guide): fonts, fills, borders, alignment and number formats
- [Table Layout Engine](Table-Layout-Engine): styled tables from declarative options
- [FAQ](FAQ): common questions and every error code
- [API Reference](API-Reference): the TypeDoc site and the package README's API overview
- [Examples](Examples): recipes for common tasks, from styling and formulas to browser, framework and edge setups
