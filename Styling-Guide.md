# Styling guide

modern-xlsx builds cell styles with the fluent `StyleBuilder`. `wb.createStyle()` returns one; chain the parts you need and call `build(wb.styles)`, which returns a style index that any number of cells can share.

`build()` reuses a font, fill, border and cell format equal to one the workbook already holds, so building the same style twice returns the same index (a number format code that is already there is reused too). Treat the index as an opaque handle rather than a number to hard-code.

The snippets on this page assume `wb` is a `Workbook` and `ws` one of its worksheets.

## Creating a style

```typescript
const idx = wb.createStyle()
  .font({ bold: true })
  .build(wb.styles);

ws.cell('A1').styleIndex = idx;
```

## Font

```typescript
const idx = wb.createStyle()
  .font({
    name: 'Arial',   // font family
    size: 12,        // point size
    bold: true,
    italic: true,
    underline: true, // single underline
    strike: true,    // strikethrough
    color: 'FF0000', // hex RGB or ARGB (leading # optional)
  })
  .build(wb.styles);
```

`build()` writes `name`, `size`, `bold`, `italic`, `underline`, `strike` and `color`, defaulting to Calibri, 11 pt, no emphasis and no color. The other `FontData` members (`underlineStyle`, `colorSpec`, `vertAlign`, ...) are not carried through the builder; set them on the built font in `wb.styles.fonts`:

```typescript
import { Workbook } from 'modern-xlsx';

const wb = new Workbook();
const idx = wb.createStyle().font({ underline: true }).build(wb.styles);

const xf = wb.styles.cellXfs[idx];
const font = xf && wb.styles.fonts[xf.fontId];
if (font) {
  font.underlineStyle = 'double'; // 'single' | 'double' | 'singleAccounting' | 'doubleAccounting'
  font.colorSpec = { theme: 4, tint: 0.4 }; // a theme color, lightened by 40%
}
```

While `underlineStyle` is set it is written as `<u val="..."/>`; with it unset, `underline: true` writes a plain single underline. Because `build()` reuses equal records, a font or fill you edit in place may already be shared by other styles built with the same options, and the edit changes every cell that uses them.

## Fill

```typescript
const idx = wb.createStyle()
  .fill({
    pattern: 'solid',  // 'solid' | 'gray125' | 'none' | ...
    fgColor: 'FFFF00', // foreground color
    bgColor: null,     // background color (optional)
  })
  .build(wb.styles);
```

**Pattern types:** `none`, `solid`, `gray125`, `darkGray`, `mediumGray`, `lightGray`, `darkHorizontal`, `darkVertical`, `darkDown`, `darkUp`, `darkGrid`, `darkTrellis`, `lightHorizontal`, `lightVertical`, `lightDown`, `lightUp`, `lightGrid`, `lightTrellis`

### Colors

Every color string of a cell style (`font.color`, `fgColor`, `bgColor` and border `color`) is hex RGB (`RRGGBB`) or ARGB (`AARRGGBB`), with or without a leading `#`. Anything else, such as `'red'`, fails the write with `INVALID_WORKBOOK`. On write a 6-digit value becomes uppercase ARGB with an `FF` alpha, and an 8-digit value is uppercased; a file read back holds that form, so `'ff0000'` is written as `FFFF0000` and read back as `'FFFF0000'`. Compare colors you read against the uppercase ARGB form.

Chart colors follow a different rule: see [Charts](Charts).

A color that is not plain RGB (a theme slot, a legacy indexed palette entry, the automatic color, or a tint) is carried by `colorSpec` on a font, `fgColorSpec` and `bgColorSpec` on a fill, and `colorSpec` on a border side. Each is a `ColorData` with optional `rgb`, `theme`, `indexed`, `tint` (-1 to 1) and `auto`. The spec wins on write only while its `rgb` equals the color string (an absent or empty `rgb` counts as equal to a `null` string); to change such a color, change the string and drop or update the spec.

```typescript
import { Workbook } from 'modern-xlsx';

const wb = new Workbook();
const idx = wb.createStyle().fill({ pattern: 'solid', fgColor: '4472C4' }).build(wb.styles);

const xf = wb.styles.cellXfs[idx];
const fill = xf && wb.styles.fills[xf.fillId];
if (fill) {
  fill.fgColor = null;
  fill.fgColorSpec = { theme: 3 }; // theme color slot 3
}
```

## Border

```typescript
const idx = wb.createStyle()
  .border({
    top: { style: 'thin', color: '000000' },
    bottom: { style: 'double', color: '000000' },
    left: { style: 'medium', color: '000000' },
    right: { style: 'thin', color: '000000' },
  })
  .build(wb.styles);
```

**Border styles:** `thin`, `medium`, `thick`, `double`, `dotted`, `dashed`, `dashDot`, `dashDotDot`, `mediumDashed`, `mediumDashDot`, `mediumDashDotDot`, `slantDashDot`, `hair`

## Alignment

```typescript
const idx = wb.createStyle()
  .alignment({
    horizontal: 'center', // 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed'
    vertical: 'top',      // 'top' | 'center' | 'bottom' | 'justify' | 'distributed'
    wrapText: true,       // wrap long text
    textRotation: 45,     // degrees (0-180, or 255 for vertical text)
    indent: 2,            // indent level
    shrinkToFit: true,    // shrink text to fit the cell
  })
  .build(wb.styles);
```

`build()` writes these six properties; `readingOrder`, `justifyLastLine` and `relativeIndent` are not carried over.

## Number format

```typescript
const amount = wb.createStyle().numberFormat('#,##0.00').build(wb.styles);  // custom format code
const price = wb.createStyle().numberFormat('$#,##0.00').build(wb.styles);  // currency
const share = wb.createStyle().numberFormat('0.00%').build(wb.styles);      // percentage
const day = wb.createStyle().numberFormat('yyyy-mm-dd').build(wb.styles);   // date
```

A code that contains quotes (a literal such as `"$"#,##0`) is written with its quotes escaped once and read back unchanged: it is never double-escaped.

**Common format codes,** with the text `formatCell` gives for each value:

| Code | Value | Output |
|------|-------|--------|
| `0` | `1234.56` | `1235` |
| `0.00` | `1234.56` | `1234.56` |
| `#,##0` | `1234.56` | `1,235` |
| `#,##0.00` | `1234.56` | `1,234.56` |
| `$#,##0.00` | `1234.56` | `$1,234.56` |
| `0%` | `0.1234` | `12%` |
| `0.00%` | `0.1234` | `12.34%` |
| `yyyy-mm-dd` | `45306` | `2024-01-15` |
| `mm/dd/yyyy` | `45306` | `01/15/2024` |
| `h:mm AM/PM` | `0.6041666667` | `2:30 PM` |
| `0.00E+00` | `1234.56` | `1.23E+03` |

```typescript
import { formatCell } from 'modern-xlsx';

console.log(formatCell(1234.56, '#,##0.00')); // '1,234.56'
console.log(formatCell(45306, 'yyyy-mm-dd')); // '2024-01-15'
```

## Protection

```typescript
const idx = wb.createStyle()
  .protection({
    locked: true,  // prevent editing when the sheet is protected
    hidden: false, // hide the formula in the formula bar
  })
  .build(wb.styles);
```

An unset `locked` is written as `true` and an unset `hidden` as `false`.

## Combining styles

Chain several style methods:

```typescript
const fancy = wb.createStyle()
  .font({ bold: true, size: 14, color: 'FFFFFF' })
  .fill({ pattern: 'solid', fgColor: '1F4E79' })
  .border({
    top: { style: 'medium', color: '1F4E79' },
    bottom: { style: 'medium', color: '1F4E79' },
  })
  .alignment({ horizontal: 'center', vertical: 'center' })
  .numberFormat('#,##0.00')
  .build(wb.styles);
```

## Reusing styles

The `build()` return value is a style index. Assign it to as many cells as needed:

```typescript
const bold = wb.createStyle().font({ bold: true }).build(wb.styles);

ws.cell('A1').styleIndex = bold;
ws.cell('B1').styleIndex = bold;
ws.cell('C1').styleIndex = bold;
```

## Reading styles

When reading an existing workbook, cells have `styleIndex` values that reference entries in `wb.styles.cellXfs`. You can inspect the full style data:

```typescript
import { readFile } from 'modern-xlsx';

const wb = await readFile('styled.xlsx');
const cell = wb.getSheet('Sheet1')?.cell('A1');

if (cell && cell.styleIndex !== null) {
  const xf = wb.styles.cellXfs[cell.styleIndex];
  const font = xf && wb.styles.fonts[xf.fontId];
  console.log(font?.bold); // true for a bold cell
}
```

A font property written as `<b val="0"/>`, `<i val="false"/>` or `<strike val="0"/>` reads as off (`false`), and `<u val="none"/>` reads as no underline. Colors come back as the file holds them: an uppercase ARGB string in `color`, `fgColor` or `bgColor`, and for theme, indexed, tinted or automatic colors the full value in `colorSpec`, `fgColorSpec` or `bgColorSpec`.
