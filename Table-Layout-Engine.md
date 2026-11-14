# Table layout engine

The guide in the repository, [docs/guide/tables.md](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/docs/guide/tables.md), is the maintained reference; this wiki page covers the same API at greater length.

Write styled tables from headers and rows, without computing cell references by hand.

`drawTable` and `drawTableFromData` compose existing primitives (`Worksheet.cell`, `StyleBuilder`, `addMergeCell`, `setColumnWidth`, `frozenPane`, `autoFilter`) into one call that handles header styling, zebra striping, column widths, merged cells, per-cell overrides and placing several tables on one sheet. The snippets without imports assume `wb` is a `Workbook` and `ws` one of its worksheets.

## Quick start

```typescript
import { initWasm, Workbook, drawTable } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
const ws = wb.addSheet('Report');

const result = drawTable(wb, ws, {
  headers: ['Name', 'Department', 'Salary'],
  rows: [
    ['Alice', 'Engineering', 95000],
    ['Bob', 'Marketing', 72000],
    ['Carol', 'Engineering', 105000],
  ],
  columnWidths: [20, 18, 12],
});

console.log(result.range); // "A1:C4"

await wb.toFile('report.xlsx'); // Node.js, Bun and Deno; in browsers use toBuffer()
```


## API

### `drawTable(wb, ws, opts): TableResult`

Draw a styled table on a worksheet.

| Parameter | Type | Description |
|-----------|------|-------------|
| `wb` | `Workbook` | Workbook instance (needed for style registration) |
| `ws` | `Worksheet` | Target worksheet |
| `opts` | [`DrawTableOptions`](#drawtableoptions) | Table configuration |

**Returns** a [`TableResult`](#tableresult) with layout metadata for composing multiple tables.

**Throws** a `RangeError` when `headers` is empty. A header label comes from `columns[c].header` when that is set, and from `headers[c]` otherwise.

### `drawTableFromData(wb, ws, data, opts?): TableResult`

Create a table from a JSON array, auto-extracting headers from object keys. Cell values may be strings, numbers, booleans, `Date`, `bigint` or `null`; a missing key or `undefined` leaves the cell empty, and any other value is converted with `String(value)`. With no data and no explicit `headers` nothing is drawn: the worksheet is left untouched and the result has `rowCount` 0 and `range` `''`. With explicit `headers` and no data, only the header row is drawn.

| Parameter | Type | Description |
|-----------|------|-------------|
| `wb` | `Workbook` | Workbook instance |
| `ws` | `Worksheet` | Target worksheet |
| `data` | `Record<string, unknown>[]` | Array of row objects |
| `opts` | [`DrawTableFromDataOptions`](#drawtablefromdataoptions) | Optional configuration |

```typescript
const data = [
  { name: 'Alice', age: 30, city: 'NYC' },
  { name: 'Bob', age: 25, city: 'LA' },
];

drawTableFromData(wb, ws, data, {
  headerMap: { name: 'Full Name', age: 'Age', city: 'City' },
  autoWidth: true,
});
```


## Types

### `TableResult`

Returned by both `drawTable` and `drawTableFromData` with layout metadata.

```typescript
interface TableResult {
  range: string;        // "A1:D10" full table range (A1-style), '' when nothing was drawn
  rowCount: number;     // Total rows (header + data); 0 when nothing was drawn
  colCount: number;     // Number of columns
  firstDataRow: number; // 0-based row index of first data row
  lastDataRow: number;  // 0-based row index of last data row
}
```

### `TableCellValue`

The values a data row accepts. The type is the element type of `rows` (`DrawTableOptions['rows'][number][number]`); the package does not export it by name. Its definition is shown with `DrawTableOptions` below.

A `Date` is written as the serial number of its UTC instant in the workbook's date system (an invalid `Date` leaves the cell empty), and a column that holds a `Date` gets the number format `yyyy-mm-dd` unless `columns[c].numberFormat` is set. A `bigint` is written as a number when it is a safe integer and as a string otherwise. `null` leaves the cell empty.

### `DrawTableOptions`

Full configuration for `drawTable`.

```typescript
type TableCellValue = string | number | boolean | Date | bigint | null;

interface DrawTableOptions {
  // --- Layout (required) ---
  headers: string[];
  rows: TableCellValue[][];

  // --- Layout (optional) ---
  origin?: string;           // A1-style origin cell (default: "A1")
  columns?: TableColumn[];   // Per-column config
  columnWidths?: number[];   // Fixed widths shorthand; a width above 0 wins over columns[].width and autoWidth
  autoWidth?: boolean;       // Auto-calculate widths (default: false)
  freezeHeader?: boolean;    // Freeze the rows down to and including the header row (default: false)
  autoFilter?: boolean;      // Filter dropdowns over the header row through the last data row (default: false)
  wrapText?: boolean;        // Enable text wrapping (default: false)

  // --- Header styling ---
  headerFont?: Partial<FontData>;                // Default: bold white
  headerColor?: string;                          // Hex, no # (default: '4472C4')
  headerAlign?: 'left' | 'center' | 'right';    // Default: 'center'

  // --- Body styling ---
  bodyFont?: Partial<FontData>;
  bodyAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'center' | 'bottom';
  borderStyle?: BorderStyle | null;              // Default: 'thin', null = none
  borderColor?: string;                          // Hex (default: '000000')
  alternateRowColor?: string | null;             // Hex for zebra stripes

  // --- Advanced ---
  merges?: { row: number; col: number; rowSpan?: number; colSpan?: number }[];
  cellStyles?: Record<string, CellStyle>;
}
```

### `DrawTableFromDataOptions`

Extends `DrawTableOptions` (minus `headers` and `rows`) with JSON-specific options.

```typescript
interface DrawTableFromDataOptions extends Omit<DrawTableOptions, 'headers' | 'rows'> {
  headers?: string[];                     // Explicit column order (default: Object.keys of first item)
  headerMap?: Record<string, string>;     // Map object keys to display headers
}
```

### `TableColumn`

Per-column configuration for width, alignment, and number format.

```typescript
interface TableColumn {
  header?: string;                         // Header label; wins over headers[c]
  width?: number;                          // Fixed width (character units); wins over autoWidth
  align?: 'left' | 'center' | 'right';    // Horizontal alignment for data cells
  numberFormat?: string;                   // e.g. '#,##0.00', '$#,##0.00'
}
```

### `CellStyle`

Per-cell style override applied on top of the base table style.

```typescript
interface CellStyle {
  font?: Partial<FontData>;
  fill?: { pattern?: PatternType | (string & {}); fgColor?: string }; // an unknown pattern name is drawn as 'none'
  border?: Partial<{
    left: { style: BorderStyle; color?: string | null };
    right: { style: BorderStyle; color?: string | null };
    top: { style: BorderStyle; color?: string | null };
    bottom: { style: BorderStyle; color?: string | null };
  }>;
  alignment?: Partial<AlignmentData>;
  numberFormat?: string;
}
```


## Options reference

### Layout options

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `headers` | `string[]` | **required** | Header labels |
| `rows` | `TableCellValue[][]` | **required** | Data rows |
| `origin` | `string` | `"A1"` | A1-style origin cell |
| `columns` | `TableColumn[]` | none | Per-column config (header, width, align, numberFormat); `columns[c].header` overrides `headers[c]` |
| `columnWidths` | `number[]` | none | Fixed column widths (shorthand for `columns[].width`); a width above 0 wins over `columns[].width` and over `autoWidth` for that column, and 0 or less counts as unset |
| `autoWidth` | `boolean` | `false` | Auto-calculate widths from content, for columns with no explicit width |
| `freezeHeader` | `boolean` | `false` | Freeze the rows down to and including the header row, wherever `origin` is |
| `autoFilter` | `boolean` | `false` | Add filter dropdown arrows to the headers; the filter spans the header row and every data row |
| `wrapText` | `boolean` | `false` | Enable text wrapping in body cells |

### Styling options

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `headerFont` | `Partial<FontData>` | bold white | Header font |
| `headerColor` | `string` | `'4472C4'` | Header background color (hex) |
| `bodyFont` | `Partial<FontData>` | none | Body font override |
| `borderStyle` | `BorderStyle\|null` | `'thin'` | Border style for all cells (`null` to disable) |
| `borderColor` | `string` | `'000000'` | Border color (hex) |
| `alternateRowColor` | `string\|null` | none | Fill of every second data row (the 2nd, 4th, ...), as hex |
| `headerAlign` | `'left'\|'center'\|'right'` | `'center'` | Header horizontal alignment |
| `bodyAlign` | `'left'\|'center'\|'right'` | none | Body horizontal alignment |
| `verticalAlign` | `'top'\|'center'\|'bottom'` | none | Vertical alignment for all cells |


## Recipes

### Invoice table

A financial table with currency formatting, frozen header, and zebra stripes.

```typescript
drawTable(wb, ws, {
  headers: ['Item', 'Qty', 'Unit Price', 'Total'],
  rows: [
    ['Widget', 10, 25.5, 255],
    ['Gadget', 5, 42.0, 210],
    ['Doohickey', 2, 99.99, 199.98],
  ],
  columnWidths: [20, 8, 12, 12],
  headerColor: '2F5496',
  alternateRowColor: 'D6E4F0',
  freezeHeader: true,
  columns: [
    { align: 'left' },
    { align: 'center' },
    { align: 'right', numberFormat: '$#,##0.00' },
    { align: 'right', numberFormat: '$#,##0.00' },
  ],
});
```

### Zebra striping

Add alternating row colors for readability.

```typescript
drawTable(wb, ws, {
  headers: ['ID', 'Name', 'Status'],
  rows: [
    [1, 'Alice', 'Active'],
    [2, 'Bob', 'Away'],
    [3, 'Carol', 'Active'],
  ],
  alternateRowColor: 'F2F2F2',
});
```

### Per-cell style overrides

Override individual cell styles using `"row,col"` keys (0-based, relative to the data area).

```typescript
drawTable(wb, ws, {
  headers: ['Name', 'Score', 'Grade'],
  rows: [
    ['Alice', 95, 'A'],
    ['Bob', 42, 'F'],
  ],
  cellStyles: {
    '1,1': { font: { color: 'FF0000', bold: true } },
    '1,2': { fill: { pattern: 'solid', fgColor: 'FFCCCC' } },
  },
});
```

The `cellStyles` map uses `"dataRow,col"` keys where `dataRow` 0 is the first data row (row after headers). Overrides are merged on top of the base style for that cell (including zebra stripe and column styles).

### Dates, bigint and header overrides

```typescript
import { drawTable, Workbook } from 'modern-xlsx';

const wb = new Workbook();
const ws = wb.addSheet('Orders');

const result = drawTable(wb, ws, {
  headers: ['id', 'placed', 'total'],
  rows: [
    [1n, new Date(Date.UTC(2026, 2, 1)), 25.5],
    [2n, new Date(Date.UTC(2026, 2, 2)), 40],
  ],
  columns: [{ header: 'Order' }, { header: 'Placed' }],
  origin: 'B3',
  freezeHeader: true,
  autoFilter: true,
});

console.log(result.range); // "B3:D5"
console.log(ws.cell('B3').value); // "Order"
console.log(ws.cell('C4').value); // 46082
console.log(ws.cell('B4').value); // 1
console.log(ws.frozenPane); // { rows: 3, cols: 0 }
console.log(ws.autoFilter?.range); // "B3:D5"
```

The dates are stored as serial numbers (46082 is 2026-03-01) with the number format `yyyy-mm-dd`, and the `bigint` ids are stored as numbers. `freezeHeader` freezes the rows down to the header row, so with `origin: 'B3'` the first three rows stay put.

### Empty input

```typescript
import { drawTable, drawTableFromData, Workbook } from 'modern-xlsx';

const wb = new Workbook();
const ws = wb.addSheet('Empty');

const result = drawTableFromData(wb, ws, []);
console.log(result.rowCount, JSON.stringify(result.range)); // 0 ""

try {
  drawTable(wb, ws, { headers: [], rows: [] });
} catch (e) {
  console.log(e instanceof RangeError, (e as Error).message); // true drawTable: headers must not be empty
}
```

### Merged cells

Merge cells in the data area using 0-based row/col indices relative to the first data row.

```typescript
drawTable(wb, ws, {
  headers: ['Category', 'Product', 'Price'],
  rows: [
    ['Electronics', 'Phone', 999],
    ['', 'Laptop', 1299],
    ['Clothing', 'Shirt', 49],
  ],
  merges: [
    { row: 0, col: 0, rowSpan: 2 }, // Merge "Electronics" across 2 rows
  ],
});
```

| Property | Type | Default | Description |
|----------|------|---------|-------------|
| `row` | `number` | **required** | 0-based data row index |
| `col` | `number` | **required** | 0-based column index |
| `rowSpan` | `number` | `1` | Number of rows to span |
| `colSpan` | `number` | `1` | Number of columns to span |

### Tables one below another

Use the returned `TableResult` metadata to position sequential tables.

```typescript
const result1 = drawTable(wb, ws, {
  headers: ['Q1 Summary'],
  rows: [['Revenue: $1M'], ['Profit: $200K']],
});

// Place second table below the first, with a gap row
const nextRow = result1.lastDataRow + 2;
drawTable(wb, ws, {
  headers: ['Q2 Summary'],
  rows: [['Revenue: $1.2M'], ['Profit: $250K']],
  origin: `A${nextRow + 1}`,
});
```

### Tables side by side

Place multiple tables on the same row using column offsets.

```typescript
drawTable(wb, ws, {
  headers: ['Team A'],
  rows: [['Alice'], ['Bob']],
  origin: 'A1',
});

drawTable(wb, ws, {
  headers: ['Team B'],
  rows: [['Carol'], ['Dave']],
  origin: 'D1', // Start 3 columns over
});
```

### Auto width with CJK text

Auto width counts every character above U+2E7F (CJK and other wide scripts) as two characters. A column gets the width of its longest value, as `ceil(length * 1.2) + 2` and at least 8; a `Date` counts as `yyyy-mm-dd`.

```typescript
drawTable(wb, ws, {
  headers: ['Name', 'Description'],
  rows: [
    ['Widget', 'Standard component'],
    ['部品', '日本語の説明'],
  ],
  autoWidth: true,
});
```

### JSON array to table

Use `drawTableFromData` to skip manual header/row extraction.

```typescript
const employees = [
  { name: 'Alice', department: 'Engineering', salary: 95000 },
  { name: 'Bob', department: 'Marketing', salary: 72000 },
  { name: 'Carol', department: 'Design', salary: 88000 },
];

drawTableFromData(wb, ws, employees, {
  headerMap: {
    name: 'Employee Name',
    department: 'Department',
    salary: 'Annual Salary',
  },
  columns: [
    { align: 'left' },
    { align: 'center' },
    { align: 'right', numberFormat: '$#,##0' },
  ],
  autoWidth: true,
  alternateRowColor: 'F5F5F5',
  freezeHeader: true,
  autoFilter: true,
});
```

### Full report

Combine several features in one report.

```typescript
import { initWasm, Workbook, drawTable, drawTableFromData } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
const ws = wb.addSheet('Monthly Report');

// Title table
const titleResult = drawTable(wb, ws, {
  headers: ['March 2026 Sales Report'],
  rows: [],
  headerColor: '1F4E79',
  headerFont: { bold: true, size: 16, color: 'FFFFFF' },
  columnWidths: [60],
  borderStyle: null,
});

// Data table below title
const dataRow = titleResult.lastDataRow + 2;
drawTable(wb, ws, {
  headers: ['Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Total'],
  rows: [
    ['North', 120000, 135000, 142000, 155000, 552000],
    ['South', 95000, 102000, 98000, 115000, 410000],
    ['East', 88000, 91000, 105000, 112000, 396000],
    ['West', 145000, 152000, 161000, 170000, 628000],
  ],
  origin: `A${dataRow + 1}`,
  headerColor: '2F5496',
  alternateRowColor: 'D6E4F0',
  freezeHeader: false,
  autoFilter: true,
  columns: [
    { align: 'left', width: 14 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 12 },
    { align: 'right', numberFormat: '$#,##0', width: 14 },
  ],
  cellStyles: {
    '3,5': { font: { bold: true, color: '1F4E79' } }, // Highlight West total
  },
});

await wb.toFile('monthly-report.xlsx');
```


## How it works

1. **Style palette:** `drawTable` builds a fixed set of styles with `StyleBuilder` (header, even body row, odd body row, and an even and odd variant for each column that sets `align` or `numberFormat`) instead of one style per cell. Fonts that set no `name` use Calibri 11, the `StyleBuilder` default; the header font is bold white unless `headerFont` overrides it.

2. **Header row:** Headers are written at the origin row with the header style.

3. **Data rows:** Each cell gets its column's style when the column sets `align` or `numberFormat`, else the body style; on every second data row both carry the `alternateRowColor` fill. Per-cell overrides (`cellStyles`) are merged on top.

4. **Column widths:** From `columnWidths`, then `columns[].width`, then, with `autoWidth`, computed from the content.

5. **Post-processing:** Merge cells, frozen pane, and auto-filter are applied after all cells are written.

6. **Result:** Returns `TableResult` with the range and row indices for composing additional tables.


## Tips

- **Style efficiency:** The engine builds styles once per table region, not per cell: at most three plus two for each column that sets `align` or `numberFormat`, whatever the row count (a 10,000-row striped table with one formatted column adds 5 cell formats). Each `cellStyles` entry that matches a data cell can add one more.
- **`origin` positioning:** Use `TableResult.lastDataRow` to chain tables vertically. Use column letters to place tables side by side.
- **`columnWidths` vs `columns`:** Use `columnWidths` for quick fixed widths. Use `columns` when you also need alignment or number format per column.
- **`autoWidth`:** Scans all header and data values to compute widths. Suitable for small/medium tables. For very large tables, prefer explicit `columnWidths`.
- **`cellStyles` keys:** Keys are `"row,col"` strings where row 0 is the first data row (not the header). Column 0 is the first column of the table.
