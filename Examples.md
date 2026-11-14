# Examples

The maintained reference is [docs/examples.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/examples.md) in the repository (the READMEs link it as Recipes), where the examples are reviewed with the code they call; this wiki page overlaps with it but is not a copy, and the repository page also covers encryption and image embedding.

Common patterns and recipes for modern-xlsx. The snippets after the first two assume `wb` is a `Workbook` and `ws` one of its worksheets.

## Quick start

```typescript
import { initWasm, Workbook } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
const ws = wb.addSheet('Hello');
ws.cell('A1').value = 'Hello, World!';
ws.cell('A2').value = 42;

await wb.toFile('hello.xlsx'); // Node.js, Bun and Deno
```

`toFile` and `readFile` use the file system, so they run in Node.js, Bun and Deno; in browsers and workers they reject with `IO_ERROR`. In a browser, produce bytes with `toBuffer()` (or a `Blob` with `writeBlob`, see [Browser download](#browser-download)) and read with `readBuffer`.

## Reading and modifying

```typescript
import { readFile } from 'modern-xlsx';

const wb = await readFile('input.xlsx');
const ws = wb.getSheet('Sheet1');

if (ws) {
  console.log(ws.cell('A1').value);
  ws.cell('A1').value = 'Updated!';
  await wb.toFile('output.xlsx');
}
```

## Styling cells

```typescript
const headerStyle = wb.createStyle()
  .font({ name: 'Arial', size: 14, bold: true, color: 'FFFFFF' })
  .fill({ pattern: 'solid', fgColor: '4472C4' })
  .alignment({ horizontal: 'center', vertical: 'center' })
  .border({ bottom: { style: 'medium', color: '000000' } })
  .build(wb.styles);

const headers = ['Name', 'Age', 'City'];
headers.forEach((h, i) => {
  const cell = ws.cell(`${String.fromCharCode(65 + i)}1`);
  cell.value = h;
  cell.styleIndex = headerStyle;
});
```

See the [Styling guide](Styling-Guide) for every style option.

## Formulas

```typescript
ws.cell('A1').value = 100;
ws.cell('A2').value = 200;
ws.cell('A3').value = 300;
ws.cell('A4').formula = 'SUM(A1:A3)';
ws.cell('B1').formula = 'AVERAGE(A1:A3)';
```

To compute a formula in JavaScript, see the [Formula engine](Formula-Engine).

## Merged cells

```typescript
ws.cell('A1').value = 'Spans three columns';
ws.addMergeCell('A1:C1');
```

## Column widths and row heights

```typescript
ws.setColumnWidth(1, 30); // column A (1-based)
ws.setRowHeight(1, 40);   // row 1
ws.setRowHidden(5, true); // hide row 5
```

## Frozen panes

```typescript
// Freeze the top row
ws.frozenPane = { rows: 1, cols: 0 };

// Freeze the first column
ws.frozenPane = { rows: 0, cols: 1 };

// Freeze both
ws.frozenPane = { rows: 1, cols: 1 };
```

## Data validation

```typescript
// Dropdown list
ws.addValidation('B2', {
  validationType: 'list',
  operator: null,
  formula1: '"Yes,No,Maybe"',
  formula2: null,
  allowBlank: true,
  showErrorMessage: null,
  errorTitle: null,
  errorMessage: null,
  showInputMessage: true,
  prompt: 'Select an option',
  promptTitle: 'Choice',
});

// Number range
ws.addValidation('C2', {
  validationType: 'whole',
  operator: 'between',
  formula1: '1',
  formula2: '100',
  allowBlank: true,
  showErrorMessage: true,
  errorTitle: 'Invalid',
  errorMessage: 'Enter a number between 1 and 100',
});
```

## Hyperlinks

```typescript
ws.cell('A1').value = 'Visit Example';
ws.addHyperlink('A1', 'https://example.com', {
  display: 'Visit Example',
  tooltip: 'Opens example.com',
});

// A link to another place in the workbook: no '#' prefix
ws.cell('A2').value = 'Go to Sheet2';
ws.addHyperlink('A2', 'Sheet2!A1', { display: 'Go to Sheet2' });
```

A value that starts with a URI scheme (`https:`, `mailto:`, `file:`, ...) is stored as the external `target`; anything else is stored as an in-workbook `location` such as `Sheet2!A1` or a defined name.

## Comments

```typescript
ws.cell('A1').value = 'Hover for comment';
ws.addComment('A1', 'Author Name', 'This is a comment on A1');
```

Threaded comments create the author's person entry on first use, and a reply points at its parent:

```typescript
ws.cell('B1').value = 'Please review';
const id = ws.addThreadedComment('B1', 'Looks good?', 'Alice');
ws.replyToComment(id, 'Yes, thanks!', 'Bob');

for (const c of ws.threadedComments) {
  console.log(c.refCell, c.text, c.parentId ?? '(root)');
}
// B1 Looks good? (root)
// B1 Yes, thanks! {<GUID of the first comment>}
```

Each threaded comment has a `refCell` (the cell it is on) and a `personId` that names its author's entry in the workbook's list of persons; a reply has the same `refCell` as its parent and the parent's id in `parentId`. Ids are upper-case GUIDs in braces. A cell holds one thread: `addThreadedComment` on a cell that already has one throws `INVALID_ARGUMENT`, so add to it with `replyToComment`.

## Named ranges

```typescript
wb.addNamedRange('SalesTotal', 'Data!$A$1:$A$2');
const range = wb.getNamedRange('SalesTotal');
```

## Document properties

```typescript
wb.docProperties = {
  title: 'Sales Report Q4',
  creator: 'Finance Team',
  description: 'Quarterly sales data',
  created: '2026-01-01T00:00:00Z',
};
```

## Rich text

```typescript
import { RichTextBuilder } from 'modern-xlsx';

const richText = new RichTextBuilder()
  .bold('Important: ')
  .text('Normal text. ')
  .colored('Red text', 'FF0000')
  .styled('Custom', { bold: true, italic: true, fontSize: 14 })
  .build();
```

`build()` returns a frozen array of runs.

## Sheet conversions

```typescript
import { aoaToSheet, jsonToSheet, sheetToJson, sheetToCsv } from 'modern-xlsx';

// Array of arrays to worksheet
const ws1 = aoaToSheet([['Name', 'Age'], ['Alice', 30]]);

// JSON to worksheet
const ws2 = jsonToSheet([{ name: 'Alice', age: 30 }]);

// Worksheet to JSON
const data = sheetToJson(ws);

// Worksheet to CSV
const csv = sheetToCsv(ws);
```

`sheetToCsv`, `sheetToTxt` and `sheetToHtml` write a boolean cell as `TRUE` or `FALSE`.

## Auto filter

```typescript
ws.autoFilter = 'A1:B3';
```

## Page setup

```typescript
ws.pageSetup = {
  orientation: 'landscape',
  paperSize: 1,
  fitToWidth: 1,
  fitToHeight: 0,
};
```

## Sheet protection

```typescript
// true locks an action in Excel, false allows it
ws.sheetProtection = {
  sheet: true,           // protect the sheet
  objects: true,         // lock shapes and charts
  scenarios: true,       // lock scenarios
  formatCells: true,     // locked: formatting cells
  formatColumns: false,  // allowed: formatting columns
  formatRows: false,     // allowed: formatting rows
  insertColumns: true,
  insertRows: true,
  deleteColumns: true,
  deleteRows: true,
  sort: false,           // allowed: sorting
  autoFilter: false,     // allowed: using the filter
  plainPassword: 's3cret', // optional: require a password to unprotect
};
```

With `sheet: true`, a flag set to `false` allows that action and `true` locks it; `insertHyperlinks` and `pivotTables` lock when omitted, and `selectLockedCells` and `selectUnlockedCells` allow selection when omitted. With `sheet: false` the sheet is not protected. `plainPassword` is write-only: the writer stores a salted SHA-512 hash (`modern-xlsx/lite` writes the legacy 16-bit hash and accepts ASCII passwords only), and a workbook read back carries the hash, never the password.

## Date handling

```typescript
import { dateToSerial, serialToDate, isDateFormatCode } from 'modern-xlsx';

dateToSerial({ year: 2026, month: 3, day: 1 }); // 46082
serialToDate(46082); // a Date: 2026-03-01T00:00:00.000Z
isDateFormatCode('yyyy-mm-dd'); // true
```

## Cell reference utilities

```typescript
import { columnToLetter, letterToColumn, decodeCellRef, encodeCellRef } from 'modern-xlsx';

columnToLetter(0);   // 'A'
letterToColumn('A');  // 0
decodeCellRef('B3');  // { col: 1, row: 2 }
encodeCellRef(2, 1); // 'B3'
```

## Browser download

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

## Barcodes and QR codes

```typescript
import { Workbook, generateBarcode, encodeQR, renderBarcodePNG, initWasm } from 'modern-xlsx';

await initWasm();
const wb = new Workbook();
const ws = wb.addSheet('Barcodes');

// Generate a QR code as PNG bytes, then embed it in the worksheet
ws.cell('A1').value = 'Product QR';
const qrPng = generateBarcode('https://example.com/product/123', { type: 'qr' });
wb.addImage('Barcodes', { fromCol: 1, fromRow: 1, toCol: 4, toRow: 8 }, qrPng);

// Standalone PNG rendering
const matrix = encodeQR('Hello World');
const pngBytes = renderBarcodePNG(matrix, { moduleSize: 4, quietZone: 2 });
```

Supported formats: QR Code, Code 128, EAN-13, UPC-A, Code 39, ITF-14, GS1-128, and, as experimental formats whose symbols may not scan, PDF417 and Data Matrix. The barcode guide is [docs/guide/barcodes.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/barcodes.md).

## Table layout engine

Generate styled tables without computing cell references by hand.

### Basic table

```typescript
import { initWasm, Workbook, drawTable } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
const ws = wb.addSheet('Sales');

drawTable(wb, ws, {
  headers: ['Product', 'Region', 'Q1', 'Q2', 'Total'],
  rows: [
    ['Widget', 'North', 45000, 52000, 97000],
    ['Widget', 'South', 38000, 41000, 79000],
    ['Gadget', 'North', 62000, 68000, 130000],
    ['Gadget', 'South', 55000, 59000, 114000],
  ],
  headerColor: '2F5496',
  alternateRowColor: 'D6E4F0',
  freezeHeader: true,
  autoFilter: true,
  columns: [
    { align: 'left', width: 14 },
    { align: 'center', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 14 },
  ],
});

await wb.toFile('sales-report.xlsx');
```

### JSON data to table

```typescript
import { drawTableFromData } from 'modern-xlsx';

const employees = [
  { name: 'Alice', department: 'Engineering', salary: 95000 },
  { name: 'Bob', department: 'Marketing', salary: 72000 },
  { name: 'Carol', department: 'Design', salary: 88000 },
];

drawTableFromData(wb, ws, employees, {
  headerMap: { name: 'Employee', department: 'Dept', salary: 'Salary' },
  autoWidth: true,
  alternateRowColor: 'F5F5F5',
});
```

### Stacked tables

```typescript
const q1 = drawTable(wb, ws, {
  headers: ['Q1 Revenue'],
  rows: [['North: $120K'], ['South: $95K']],
  origin: 'A1',
});

const nextRow = q1.lastDataRow + 2;
drawTable(wb, ws, {
  headers: ['Q2 Revenue'],
  rows: [['North: $135K'], ['South: $102K']],
  origin: `A${nextRow + 1}`,
});
```

See the [Table layout engine](Table-Layout-Engine) page for merged cells, per-cell overrides, side-by-side tables and more.

## Excel tables (ListObjects)

### Create a table

```typescript
import { initWasm, Workbook } from 'modern-xlsx';

await initWasm();
const wb = new Workbook();
const ws = wb.addSheet('Data');

// Add data
ws.cell('A1').value = 'Product';
ws.cell('B1').value = 'Revenue';
ws.cell('C1').value = 'Units';
ws.cell('A2').value = 'Widget';
ws.cell('B2').value = 45000;
ws.cell('C2').value = 120;
ws.cell('A3').value = 'Gadget';
ws.cell('B3').value = 62000;
ws.cell('C3').value = 85;

// Create a native Excel table
ws.addTable({
  id: 1,
  name: 'SalesData',
  displayName: 'SalesData',
  ref: 'A1:C3',
  headerRowCount: 1,
  totalsRowCount: 0,
  totalsRowShown: false,
  columns: [
    { id: 1, name: 'Product' },
    { id: 2, name: 'Revenue' },
    { id: 3, name: 'Units' },
  ],
  styleInfo: {
    name: 'TableStyleMedium9',
    showFirstColumn: false,
    showLastColumn: false,
    showRowStripes: true,
    showColumnStripes: false,
  },
});

await wb.toFile('table.xlsx');
```

`ws.tables` is a read-only list of the sheet's tables; add, look up and remove tables with `addTable`, `getTable` and `removeTable`.

### Table with a totals row

A table must not overlap another table, so this one goes on its own sheet. With a totals row, `addTable` writes into each empty totals cell what Excel writes there: the `totalsRowLabel` text, or the `SUBTOTAL` formula of the column's `totalsRowFunction`:

```typescript
const totals = wb.addSheet('Totals');
totals.cell('A1').value = 'Product';
totals.cell('B1').value = 'Revenue';
totals.cell('C1').value = 'Units';
totals.cell('A2').value = 'Widget';
totals.cell('B2').value = 45000;
totals.cell('C2').value = 120;
totals.cell('A3').value = 'Gadget';
totals.cell('B3').value = 62000;
totals.cell('C3').value = 85;

totals.addTable({
  id: 2,
  name: 'RevenueTable',
  displayName: 'RevenueTable',
  ref: 'A1:C4',  // includes the totals row
  headerRowCount: 1,
  totalsRowCount: 1,
  totalsRowShown: true,
  columns: [
    { id: 1, name: 'Product', totalsRowLabel: 'Total' },
    { id: 2, name: 'Revenue', totalsRowFunction: 'sum' },
    { id: 3, name: 'Units', totalsRowFunction: 'count' },
  ],
  styleInfo: {
    name: 'TableStyleDark2',
    showFirstColumn: true,
    showLastColumn: false,
    showRowStripes: true,
    showColumnStripes: false,
  },
});

console.log(totals.cell('B4').formula); // 'SUBTOTAL(109,RevenueTable[Revenue])'
console.log(totals.cell('C4').formula); // 'SUBTOTAL(103,RevenueTable[Units])'
```

## Headers and footers

```typescript
import { HeaderFooterBuilder } from 'modern-xlsx';

ws.headerFooter = {
  oddHeader: new HeaderFooterBuilder()
    .left(HeaderFooterBuilder.date())
    .center(HeaderFooterBuilder.bold('Quarterly Report'))
    .right(`Page ${HeaderFooterBuilder.pageNumber()} of ${HeaderFooterBuilder.totalPages()}`)
    .build(),
  oddFooter: new HeaderFooterBuilder()
    .center(HeaderFooterBuilder.italic(HeaderFooterBuilder.fileName()))
    .build(),
};
```

## Row and column grouping

```typescript
// Group rows (1-based rows; outline levels 1-7, 0 clears)
ws.groupRows(2, 10);       // level 1 (default)
ws.groupRows(3, 5, 2);     // nested level 2

// Collapse and expand
ws.collapseRows(2, 10);
ws.expandRows(2, 10);

// Group columns (1-based columns)
ws.groupColumns(1, 3);     // columns A-C
ws.ungroupColumns(1, 3);

// Summary position
ws.outlineProperties = { summaryBelow: true, summaryRight: true };
```

## Print titles and areas

```typescript
import { Workbook } from 'modern-xlsx';

const wb = new Workbook();
wb.addSheet('Sheet1');

// Repeat row 1 and columns A-B on every printed page (0-based sheet index).
// A second call replaces the titles, so pass rows and columns together.
wb.setPrintTitles(0, '$1:$1,$A:$B');

// Set the area to print
wb.setPrintArea(0, 'Sheet1!$A$1:$G$50');

// Read back: areas without a sheet name are stored qualified with it
console.log(wb.getPrintTitles(0)); // 'Sheet1!$1:$1,Sheet1!$A:$B'
console.log(wb.getPrintArea(0)); // 'Sheet1!$A$1:$G$50'
```

A sheet index that names no sheet throws `INVALID_ARGUMENT`.

## Browser and CDN

### Script tag (IIFE)

```html
<script src="https://cdn.jsdelivr.net/npm/modern-xlsx@1.3.0/dist/modern-xlsx.min.js"></script>
<script>
  (async () => {
    // With no argument, initWasm() fetches modern-xlsx.wasm from beside modern-xlsx.min.js
    await ModernXlsx.initWasm();
    const wb = new ModernXlsx.Workbook();
    const ws = wb.addSheet('Sheet1');
    ws.cell('A1').value = 'Hello from CDN!';
    ws.cell('B1').value = 42;
    const blob = ModernXlsx.writeBlob(wb);
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'output.xlsx';
    a.click();
  })();
</script>
```

Pin the exact version. For Subresource Integrity, add `integrity="sha384-..."` and `crossorigin="anonymous"` to the script tag: from 1.3.0 on, each [GitHub release](https://github.com/ABCrimson/modern-xlsx/releases) lists the SHA-384 value of its `dist/modern-xlsx.min.js` under "CDN integrity" (see the README's [Browsers with a script tag](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#browsers-with-a-script-tag) section).

### Web worker

```typescript
import { createXlsxWorker } from 'modern-xlsx';

const worker = createXlsxWorker({
  workerUrl: '/modern-xlsx.worker.js', // dist/modern-xlsx.worker.js, served by you
});

// Read a file in the worker
const xlsxBytes = new Uint8Array(await (await fetch('/input.xlsx')).arrayBuffer());
const data = await worker.readBuffer(xlsxBytes); // WorkbookData (plain JSON); xlsxBytes is transferred
console.log(data.sheets[0]?.name);

// Write in the worker
const output = await worker.writeBuffer(data);
worker.terminate();
```

The package README's [Web workers](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/README.md#web-workers) section covers `wasmUrl`, buffer transfer and `using`.

## Framework integration

Framework examples are in [`examples/frameworks/`](https://github.com/ABCrimson/modern-xlsx/tree/v1.3.0/examples/frameworks):

| Framework | Directory | Files | Pattern |
|-----------|-----------|-------|---------|
| React | `examples/frameworks/react/` | `useXlsx.ts`, `ExcelExport.tsx` | Hook and component |
| Vue 3 | `examples/frameworks/vue/` | `useXlsx.ts`, `ExcelExport.vue` | Composable and SFC |
| Svelte 5 | `examples/frameworks/svelte/` | `xlsx.svelte.ts`, `ExcelExport.svelte` | Rune and component |
| Angular | `examples/frameworks/angular/` | `xlsx.service.ts`, `excel-export.component.ts` | Service and component |

## Edge runtimes

| Runtime | Example | Directory |
|---------|---------|-----------|
| Cloudflare Workers | WASM import, JSON to XLSX API | [`examples/edge/cloudflare-worker/`](https://github.com/ABCrimson/modern-xlsx/tree/v1.3.0/examples/edge/cloudflare-worker) |
| Deno Deploy | npm specifier, `Deno.serve` | [`examples/edge/deno-deploy/`](https://github.com/ABCrimson/modern-xlsx/tree/v1.3.0/examples/edge/deno-deploy) |
| Service Worker | Intercept fetch, generate XLSX | [`examples/edge/service-worker/`](https://github.com/ABCrimson/modern-xlsx/tree/v1.3.0/examples/edge/service-worker) |
