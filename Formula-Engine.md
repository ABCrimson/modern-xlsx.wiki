# Formula engine

modern-xlsx includes a formula engine that tokenizes, parses, evaluates and rewrites Excel formulas in TypeScript, with no Excel required. `createDefaultFunctions()` registers 54 built-in functions, and results follow Excel's semantics for type coercion, error propagation and operators (1.3.0 changed several results to match Excel; see "Upgrading from 1.2.x" in the [changelog](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/CHANGELOG.md)).

## Quick start

```typescript
import { initWasm, evaluateFormula, createDefaultFunctions } from 'modern-xlsx';

await initWasm();

const functions = createDefaultFunctions(); // 54 built-in functions

// Evaluate a simple formula
const result = evaluateFormula('SUM(1, 2, 3) * 2', {
  currentSheet: 'Sheet1',
  functions,
  getCell: () => null,
});
console.log(result); // 12
```

## Evaluating formulas with cell data

```typescript
import { createDefaultFunctions, encodeCellRef, evaluateFormula, Workbook } from 'modern-xlsx';

const wb = new Workbook();
const ws = wb.addSheet('Sheet1');
ws.cell('A1').value = 10;
ws.cell('A2').value = 20;
ws.cell('A3').value = 30;

const functions = createDefaultFunctions();
const result = evaluateFormula('SUM(A1:A3)', {
  currentSheet: 'Sheet1',
  functions,
  // getCell receives the sheet name, a 0-based column index and a 1-based row
  getCell: (sheet, col, row) => wb.getSheet(sheet)?.cell(encodeCellRef(row - 1, col)).value ?? null,
});
console.log(result); // 60
```

## Built-in functions (54)

### String and logical (20)

| Function | Description | Example |
|----------|-------------|---------|
| IF(test, then, else) | Conditional | `IF(A1>10,"big","small")` |
| AND(val1, ...) | Logical AND | `AND(A1>0, B1>0)` |
| OR(val1, ...) | Logical OR | `OR(A1>0, B1>0)` |
| NOT(val) | Logical negation | `NOT(A1>10)` |
| IFERROR(value, fallback) | Error handler | `IFERROR(A1/B1, 0)` |
| CONCATENATE(s1, ...) | Join strings | `CONCATENATE("Hello", " ", "World")` |
| LEFT(text, n?) | Left substring | `LEFT("Hello", 3)` → `"Hel"` |
| RIGHT(text, n?) | Right substring | `RIGHT("Hello", 3)` → `"llo"` |
| MID(text, start, n) | Substring | `MID("Hello", 2, 3)` → `"ell"` |
| LEN(text) | String length | `LEN("Hello")` → `5` |
| TRIM(text) | Remove extra spaces | `TRIM("  hi  ")` → `"hi"` |
| UPPER(text) | Uppercase | `UPPER("hello")` → `"HELLO"` |
| LOWER(text) | Lowercase | `LOWER("HELLO")` → `"hello"` |
| TEXT(value, format) | Format number | `TEXT(1234.5, "0.00")` → `"1234.50"` |
| VALUE(text) | Parse number | `VALUE("123")` → `123` |
| EXACT(a, b) | Case-sensitive compare | `EXACT("abc", "ABC")` → `false` |
| SUBSTITUTE(text, old, new, instance?) | Replace text | `SUBSTITUTE("abc", "b", "x")` → `"axc"` |
| REPT(text, n) | Repeat string | `REPT("ab", 3)` → `"ababab"` |
| FIND(find, within, start?) | Case-sensitive find | `FIND("lo", "Hello")` → `4` |
| SEARCH(find, within, start?) | Case-insensitive find | `SEARCH("LO", "Hello")` → `4` |

### Math and statistical (25)

| Function | Description |
|----------|-------------|
| SUM(vals...) | Sum of values/ranges |
| AVERAGE(vals...) | Arithmetic mean |
| MIN(vals...) | Minimum value |
| MAX(vals...) | Maximum value |
| COUNT(vals...) | Count numeric values |
| COUNTA(vals...) | Count non-empty values |
| COUNTBLANK(range) | Count empty cells |
| ROUND(n, digits) | Round to N decimals |
| ROUNDUP(n, digits) | Round away from zero |
| ROUNDDOWN(n, digits) | Round toward zero |
| ABS(n) | Absolute value |
| SQRT(n) | Square root |
| MOD(n, divisor) | Modulus |
| INT(n) | Floor to integer |
| CEILING(n, significance) | Round up to multiple |
| FLOOR(n, significance) | Round down to multiple |
| POWER(base, exp) | Exponentiation |
| LOG(n, base?) | Logarithm (default base 10) |
| LN(n) | Natural logarithm |
| PI() | Return π |
| RAND() | Random number 0–1 |
| SUMIF(range, criteria, sum_range?) | Conditional sum |
| COUNTIF(range, criteria) | Conditional count |
| AVERAGEIF(range, criteria, avg_range?) | Conditional average |
| SUMPRODUCT(array1, array2, ...) | Sum of element-wise products |

### Lookup (9)

| Function | Description |
|----------|-------------|
| VLOOKUP(value, range, col, approx?) | Vertical lookup |
| HLOOKUP(value, range, row, approx?) | Horizontal lookup |
| INDEX(range, row, col?) | Value at position |
| MATCH(value, range, type?) | Find position |
| CHOOSE(index, val1, val2, ...) | Choose from list |
| ROW(ref?) | Row number |
| COLUMN(ref?) | Column number |
| ROWS(range) | Count rows |
| COLUMNS(range) | Count columns |

## Parsing and serialization

```typescript
import { parseFormula, serializeFormula } from 'modern-xlsx';

const { ast, errors } = parseFormula('SUM(A1:B2) + IF(C1>0, C1, 0)');
console.log(errors); // []
console.log(ast?.type); // 'binary_op'
// { type: 'binary_op', op: '+', left: { type: 'function', ... }, right: { type: 'function', ... } }

// Round-trip back to string (ast is null when the input is rejected outright)
if (ast) {
  const formula = serializeFormula(ast);
  console.log(formula); // 'SUM(A1:B2)+IF(C1>0,C1,0)'
}
```

`parseFormula` collects errors instead of throwing. Hostile input is bounded: a formula body over 8192 characters is rejected before tokenizing (`ast` is `null`, `errors` is `['Formula exceeds 8192 characters']`), and more than 64 nested function levels (Excel's limit) stops the parse with one error and a `#VALUE!` node in place of the abandoned subtree.

### Tokenizing

```typescript
import { tokenize } from 'modern-xlsx';

const { tokens, errors } = tokenize('SUM(A:A)');
console.log(tokens.map((t) => t.type)); // [ 'function', 'paren_open', 'column_range', 'paren_close' ]
console.log(errors); // []
```

`TokenType` includes `column_range` (`A:A`), `row_range` (`1:1`) and `structured_ref` (`Table1[Col]`). The type `'range'` is deprecated: `tokenize()` never emits it and it is removed in 2.0. `A1:B2` tokenizes as `cell_ref`, `colon`, `cell_ref`, and `parseFormula()` joins them into an AST node of type `'range'`. A `;` outside an array constant is a tokenizer error, because stored formulas use `;` only as the array-constant row separator:

```typescript
import { tokenize } from 'modern-xlsx';

console.log(tokenize('A1;B1').errors);
// [ "';' at position 2 is only valid as an array-constant row separator" ]
```

## Reference rewriting

Adjust cell references when rows or columns are inserted/deleted:

```typescript
import { rewriteFormula } from 'modern-xlsx';

// Insert 2 rows before row 3 (an action without `sheet` matches unqualified references only)
const updated = rewriteFormula('SUM(A1:A5)', {
  type: 'insert_rows',
  start: 3,
  count: 2,
});
console.log(updated); // 'SUM(A1:A7)'

// Delete column B (0-based column index: A=0, B=1)
const updated2 = rewriteFormula('A1+B1+C1', {
  type: 'delete_cols',
  start: 1,
  count: 1,
});
console.log(updated2); // 'A1+#REF!+B1'
```

`start` is a 1-based row for row actions and a 0-based column index for column actions. A formula that does not parse is returned unchanged.

## Shared formula expansion

Derive child formulas from a master formula:

```typescript
import { expandSharedFormula } from 'modern-xlsx';

// Master at B1 has formula A1*2
// Expand to B3 (row offset +2)
const child = expandSharedFormula('A1*2', 'B1', 'B3');
console.log(child); // 'A3*2'
```

## Custom functions

Register your own functions:

```typescript
import { evaluateFormula, createDefaultFunctions } from 'modern-xlsx';

const functions = createDefaultFunctions();

// Add a custom DOUBLE function
functions.set('DOUBLE', (args, ctx, evaluate) => {
  const [arg] = args;
  if (!arg) return '#VALUE!';
  const val = evaluate(arg, ctx);
  if (typeof val === 'number') return val * 2;
  return '#VALUE!';
});

const result = evaluateFormula('DOUBLE(21)', {
  currentSheet: 'Sheet1',
  functions,
  getCell: () => null,
});
console.log(result); // 42
```

## EvalContext interface

```typescript
interface EvalContext {
  /** Get cell value by sheet name, 0-based column, 1-based row. */
  getCell(sheet: string, col: number, row: number): CellValue;
  /** Current sheet name (used when formula has no sheet prefix). */
  currentSheet: string;
  /** Optional function registry; without it every function evaluates to #NAME?. */
  functions?: Map<string, FormulaFunction>;
  /**
   * Optional populated extent of a sheet: `maxRow` is the last populated 1-based row and
   * `maxCol` the last populated 0-based column (`{ maxRow: 0, maxCol: -1 }` for an empty sheet).
   * Ranges are clamped to these bounds, so `SUM(A1:XFD1048576)` reads only populated cells.
   */
  getBounds?(sheet: string): { maxRow: number; maxCol: number } | undefined;
  /** Optional position of the cell holding the formula (0-based `col`, 1-based `row`). */
  currentCell?: { col: number; row: number };
  /** Optional date system of the workbook; absent means 'date1900'. TEXT reads it. */
  dateSystem?: DateSystem;
}
```

- `currentCell` enables Excel's implicit intersection: a multi-cell reference in a scalar position (`=A1:A10*2`) reads the cell of a single-column reference on the formula's row, or of a single-row reference in the formula's column. Without it such a reference evaluates to `#VALUE!`.
- `getBounds` bounds the work. Without it (the method is absent or returns `undefined`), a range of more than 1,048,576 cells evaluates to `#NUM!`.
- `dateSystem` (`'date1900'` or `'date1904'`) decides how `TEXT` renders serial numbers as dates.

```typescript
import { createDefaultFunctions, evaluateFormula } from 'modern-xlsx';

const functions = createDefaultFunctions();
const col = [10, 20, 30]; // column A, rows 1-3
const ctx = {
  currentSheet: 'Sheet1',
  functions,
  getCell: (_sheet: string, c: number, row: number) => (c === 0 ? (col[row - 1] ?? null) : null),
};

console.log(evaluateFormula('A1:A3*2', ctx)); // '#VALUE!'
console.log(evaluateFormula('A1:A3*2', { ...ctx, currentCell: { col: 1, row: 2 } })); // 40
console.log(evaluateFormula('SUM(A1:XFD1048576)', ctx)); // '#NUM!'
console.log(
  evaluateFormula('SUM(A1:XFD1048576)', { ...ctx, getBounds: () => ({ maxRow: 3, maxCol: 0 }) }),
); // 60
console.log(evaluateFormula('TEXT(1, "yyyy-mm-dd")', ctx)); // '1900-01-01'
console.log(evaluateFormula('TEXT(1, "yyyy-mm-dd")', { ...ctx, dateSystem: 'date1904' })); // '1904-01-02'
```

## Error handling

The evaluator follows Excel error semantics:

| Error | Cause |
|-------|-------|
| `#DIV/0!` | Division by zero |
| `#VALUE!` | Type coercion failure; a multi-cell reference in a scalar position when `currentCell` is not set |
| `#REF!` | Invalid cell reference, a 3-D reference (`Sheet1:Sheet3!A1`) or a structured reference (`Table1[Col]`) |
| `#NAME?` | Unknown function or named range (also a function missing from the registry, such as `OFFSET` or `INDIRECT`) |
| `#NUM!` | Invalid numeric operation (e.g., `SQRT(-1)`), or a range of more than 1,048,576 cells when the context has no `getBounds` |
| `#N/A` | Lookup value not found |

Errors propagate through expressions: `1 + #REF!` → `#REF!`.

## Excel semantics

Operators and functions follow Excel rather than JavaScript. These results were produced by the evaluator:

| Formula | Result | Rule |
|---------|--------|------|
| `2^3^2` | `64` | `^` is left-associative, as in Excel: `(2^3)^2` |
| `-2^2` | `4` | unary minus binds tighter than `^` |
| `"3"+4` | `7` | numeric text coerces to a number |
| `""+1` | `#VALUE!` | empty text does not |
| `TRUE+1` | `2` | booleans coerce to 1 and 0 |
| `A9=0` and `A9=""` (A9 empty) | `true` | a blank cell equals both `0` and `""` |
| `"a"="A"` | `true` | text comparison ignores case |
| `SUM(1;2)` | `#VALUE!` | stored formulas separate arguments with `,`; `;` only separates array-constant rows |
| `TEXT(1234.5,"0.00")` | `"1234.50"` | TEXT formats through the same number-format engine as `formatCell` |
| `ROUND(2.5,0)`, `ROUND(-2.5,0)` | `3`, `-3` | halves round away from zero |
| `COUNTIF(A1:A3,"ap*")` | counts matches | criteria accept `>`, `<`, `>=`, `<=`, `<>` prefixes and the `*` and `?` wildcards, case-insensitively |

The engine does not implement `OFFSET` or `INDIRECT`; like any function the registry lacks, they evaluate to `#NAME?`.
