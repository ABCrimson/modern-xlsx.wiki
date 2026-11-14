# Charts

modern-xlsx creates, reads and writes back Excel charts (ECMA-376 DrawingML). It models 10 chart types and offers a fluent builder API. A chart the model cannot represent is kept as the original XML instead (see [Reading charts](#reading-charts)).

## Quick start

```typescript
import { initWasm, Workbook } from 'modern-xlsx';

await initWasm();

const wb = new Workbook();
const ws = wb.addSheet('Sheet1');

// Add data
ws.cell('A1').value = 'Product';
ws.cell('B1').value = 'Sales';
ws.cell('A2').value = 'Widget A';
ws.cell('B2').value = 1200;
ws.cell('A3').value = 'Widget B';
ws.cell('B3').value = 850;
ws.cell('A4').value = 'Widget C';
ws.cell('B4').value = 2100;

// Create a bar chart
ws.addChart('bar', (b) => {
  b.title('Product Sales')
   .addSeries({
     nameLiteral: 'Sales',
     catRef: 'Sheet1!$A$2:$A$4',
     valRef: 'Sheet1!$B$2:$B$4',
   })
   .catAxis({ title: 'Product' })
   .valAxis({ title: 'Revenue ($)' })
   .legend('bottom');
});

await wb.toFile('charts.xlsx'); // Node.js, Bun and Deno; in browsers use toBuffer()
```

The snippets further down assume `ws` is a worksheet and `builder` a `ChartBuilder`.

## Chart types

| Type | Description | Style or grouping |
|------|-------------|-------------------|
| `bar` | Horizontal bars | `grouping`: clustered, stacked, percentStacked |
| `column` | Vertical columns (horizontal with `barDirection(true)`) | `grouping`: clustered, stacked, percentStacked |
| `line` | Line chart | `grouping`: standard, stacked, percentStacked |
| `pie` | Pie chart | - |
| `doughnut` | Doughnut chart | `holeSize`: 1-90 |
| `scatter` | XY scatter plot | `scatterStyle`: lineMarker, line, marker, smooth, smoothMarker |
| `area` | Area chart | `grouping`: standard, stacked, percentStacked |
| `radar` | Radar (spider) chart | `radarStyle`: standard, marker, filled |
| `bubble` | Bubble chart, sized by `bubbleSizeRef` | - |
| `stock` | Stock chart | - |

## ChartBuilder API

`ChartBuilder` provides a fluent interface for building chart data models.

### Creating a ChartBuilder

```typescript
import { ChartBuilder } from 'modern-xlsx';

const chart = new ChartBuilder('bar')
  .title('My Chart')
  .addSeries({ nameLiteral: 'Series 1', valRef: 'Sheet1!$B$2:$B$5' })
  .build();
```

### Adding to a worksheet

Two approaches:

```typescript
import { ChartBuilder } from 'modern-xlsx';

// 1. Callback-based (recommended)
ws.addChart('bar', (builder) => {
  builder
    .title('Sales')
    .addSeries({ nameLiteral: 'Revenue', valRef: 'Sheet1!$B$2:$B$5' });
});

// 2. Pre-built chart data
const chartData = new ChartBuilder('line')
  .title('Trend')
  .addSeries({ nameLiteral: 'Revenue', valRef: 'Sheet1!$B$2:$B$5' })
  .build();
ws.addChartData(chartData);
```

`addChart` and `addChartData` both validate the chart against the ECMA-376 ranges (for example `holeSize` 1-90, `styleId` 1-48, `view3d.rotX` -90 to 90, polynomial `order` 2-6, axis `logBase` 2-1000) and throw a `RangeError` on the first violation. They also throw for an empty `valRef`, a series, title or axis-title color that is not six hex digits, and two series that share an `order`. These checks cover the primary chart only: a [secondary chart](#combo-charts)'s series are checked for `idx` and `order` alone, and `secondaryValAxis` and `secondaryCatAxis` are not checked, so give their colors as six hex digits yourself. `build()` returns an independent deep copy: later builder calls do not change a chart you already built.

### Builder methods

#### `title(text)`

Set the chart title. An optional second argument sets `bold`, `fontSize` (in hundredths of a point: `1400` = 14 pt, validated range 100-400000) and `color` (six hex digits `RRGGBB`).

```typescript
builder.title('Quarterly Revenue');
builder.title('Quarterly Revenue', { bold: true, fontSize: 1400 });
```

#### `addSeries(options)`

Add a data series. Call it once per series.

```typescript
builder.addSeries({
  nameLiteral: 'Revenue',     // series name as literal text (shown in the legend)
  catRef: 'Sheet1!$A$2:$A$5', // category labels (optional)
  valRef: 'Sheet1!$B$2:$B$5', // data values (required)
  marker: 'circle',           // marker style (optional)
  trendline: { trendType: 'linear' },             // trendline (optional)
  errorBars: { errType: 'percentage', value: 5 }, // error bars (optional)
});
```

**AddSeriesOptions:**

| Option | Type | Description |
|--------|------|-------------|
| `name` | `string` | Series name as a **cell-reference formula** (for example `'Sheet1!$B$1'`), written as `c:tx/c:strRef/c:f`. It is not display text; when set it wins over `nameLiteral` |
| `nameLiteral` | `string` | Series name as literal text (for example `'Revenue'`), written as `c:tx/c:v` when `name` is unset |
| `catRef` | `string` | Cell range for category axis labels |
| `valRef` | `string` | Cell range for data values (required, not empty) |
| `xValRef` | `string` | X-value range for scatter and bubble charts |
| `bubbleSizeRef` | `string` | Cell range for bubble sizes (bubble charts) |
| `fillColor` | `string` | Fill color as six hex digits `RRGGBB`, with no `#` and no alpha (for example `'4472C4'`); any other form throws a `RangeError` (on a secondary chart's series it is written unchecked) |
| `lineColor` | `string` | Line or border color, in the same six-digit form |
| `lineWidth` | `number` | Line width in **points** (finite, 0-1584), stored in EMU (12700 per point, so `2` is stored as `25400`) and written only together with `lineColor`. A value outside that range throws a `RangeError` |
| `marker` | `MarkerStyleType` | Marker style: `circle`, `square`, `diamond`, `triangle`, `star`, `x`, `plus`, `dash`, `dot` or `none`; written for line, stock, scatter and radar charts only |
| `smooth` | `boolean` | Smooth line rendering; written for line, stock and scatter charts only |
| `explosion` | `number` | Slice explosion as a percentage of the radius (non-negative integer); written for pie and doughnut charts only |
| `dataLabels` | `Partial<DataLabelsData>` | Data labels for this series only |
| `trendline` | `object` | Trendline configuration (see [Trendlines](#trendlines)) |
| `errorBars` | `object` | Error bar configuration (see [Error bars](#error-bars)) |
| `idx` | `number` | The series' `c:idx`. Omitted, `build()` numbers it (see below) |
| `order` | `number` | The series' `c:order`, which must be unique across the chart and its secondary chart. Omitted, `build()` numbers it |

`build()` numbers the series that leave `idx` or `order` unset 0, 1, 2, ... in the order they were added, across the chart and then its [secondary chart](#combo-charts), skipping every value a series sets.

#### `catAxis(options)` / `valAxis(options)`

Configure the category axis (id 0) and the value axis (id 1). Every chart type except `pie` and `doughnut` needs both axes, so `build()` fills in a default for an axis you did not configure, even when you configured only one or neither. Pie and doughnut charts keep both as `null`. For scatter and bubble charts the category slot is written as the bottom value axis.

```typescript
builder
  .catAxis({ title: 'Month', position: 'bottom' })
  .valAxis({ title: 'Revenue', position: 'left', min: 0, max: 10000 });
```

**AxisOptions:**

| Option | Type | Description |
|--------|------|-------------|
| `title` | `string \| { text, bold?, fontSize?, color? }` | Axis title text, or an object with formatting (`fontSize` in hundredths of a point, `color` as six hex digits) |
| `position` | `'bottom' \| 'top' \| 'left' \| 'right'` | Axis position |
| `min` | `number` | Minimum axis value |
| `max` | `number` | Maximum axis value |
| `majorTickMark` | `'cross' \| 'in' \| 'out' \| 'none'` | Major tick mark style |
| `minorTickMark` | `'cross' \| 'in' \| 'out' \| 'none'` | Minor tick mark style |
| `tickLblPos` | `'high' \| 'low' \| 'nextTo' \| 'none'` | Tick label position |
| `numFmt` | `string` | Number format code for the axis labels (for example `'#,##0'`) |
| `sourceLinked` | `boolean` | Link the number format to the source data |
| `majorUnit` / `minorUnit` | `number` | Major and minor tick or gridline interval (greater than 0) |
| `logBase` | `number` | Logarithmic base, from 2 to 1000 (for example `10`) |
| `reversed` | `boolean` | Reverse the axis direction |
| `majorGridlines` / `minorGridlines` | `boolean` | Show gridlines |
| `delete` | `boolean` | Hide the axis |
| `crossesAt` | `number` | Value where the perpendicular axis crosses this one |
| `fontSize` | `number` | Tick label size in hundredths of a point (`1400` = 14 pt; validated range 100-400000) |

The axis model (`ChartAxisData`) also has `crossBetween` (`'between'` or `'midCat'`, on a value axis), which the builder does not set; assign it on `built.chart.valAxis`.

#### `legend(position)`

Set the legend position.

```typescript
builder.legend('bottom'); // 'bottom' | 'top' | 'left' | 'right' | 'topRight'
builder.legend('right', true); // second argument: overlay the plot area (default false)
```

#### `dataLabels(options)`

Show data labels on the chart.

```typescript
builder.dataLabels({
  showVal: true,
  showCatName: false,
  showSerName: false,
});
```

The builder takes every `DataLabelsData` member: `showVal`, `showCatName`, `showSerName`, `showPercent` and `showLeaderLines` (`false` when omitted), `numFmt` (`null` when omitted), and `showLegendKey` and `showBubbleSize` (`null` when omitted).

#### `grouping(type)`

Set the chart grouping (bar, column, line, area). `'clustered'` is valid for bar and column charts only.

```typescript
builder.grouping('stacked'); // 'clustered' | 'stacked' | 'percentStacked' | 'standard'
```

#### `scatterStyle(style)`

Set the scatter chart style.

```typescript
builder.scatterStyle('smoothMarker'); // 'lineMarker' | 'line' | 'marker' | 'smooth' | 'smoothMarker'
```

#### `radarStyle(style)`

Set the radar chart style.

```typescript
builder.radarStyle('filled'); // 'standard' | 'marker' | 'filled'
```

#### `holeSize(percent)`

Set the doughnut chart hole size (an integer 1-90, as a percentage of the radius).

```typescript
builder.holeSize(50);
```

#### `barDirection(horizontal)`

Set the bar direction of a `column` chart. A `bar` chart is always horizontal.

```typescript
builder.barDirection(true); // true = horizontal bars, false = vertical columns
```

#### `style(id)`

Set the chart style (`c:style`) by numeric ID. The chart part accepts IDs 1-48, but modern-xlsx bundles color palettes only for IDs 1-8 (see [Chart style presets](#chart-style-presets)); `getChartStylePalette()` throws a `RangeError` for any other ID.

```typescript
builder.style(2); // Excel built-in chart style ID
```

#### `anchor(from, to)`

Set the chart position on the worksheet: the top-left and bottom-right anchor cells, as 0-based column and row indexes (`{ col: 0, row: 0 }` is A1), each with optional `colOff` and `rowOff` offsets in EMUs. Without `anchor()` a chart spans columns 0 to 10 and rows 0 to 15.

```typescript
builder.anchor(
  { col: 3, row: 1 },
  { col: 10, row: 15 },
);
```

The builder always writes a two-cell anchor. The anchor model (`ChartAnchorData`) also carries `extCx` and `extCy` (a size in EMUs, giving a one-cell anchor) and, together with `posX` and `posY`, an absolute anchor, which is how charts read from a file keep their placement. To write one, set those fields on `built.anchor` before `addChartData`.

#### `view3d(config)`

Set the chart's `c:view3D` rotation and perspective. Validated ranges: `rotX` -90 to 90, `rotY` 0 to 360, `perspective` 0 to 240 (integers). The model writes only 2-D chart types, so `view3d` stores the `c:view3D` rotation but does not make a 3-D chart; 3-D charts read from a file are kept in `rawXml`.

```typescript
builder.view3d({
  rotX: 15,
  rotY: 20,
  perspective: 30,
  rAngAx: true,
});
```

#### `showDataTable()`

Show a data table in the plot area. Pass `false` to turn it off again.

```typescript
builder.showDataTable(); // same as showDataTable(true)
```

#### `plotLayout(x, y, w, h)`

Set a manual plot area position and size, each a fraction (0-1) of the chart's width (`x`, `w`) or height (`y`, `h`).

```typescript
builder.plotLayout(0.1, 0.1, 0.8, 0.7);
```

## Trendlines

Add a trendline to a series. Trendlines are written for every chart type except pie, doughnut and radar, which drop them.

```typescript
builder.addSeries({
  nameLiteral: 'Sales',
  valRef: 'Sheet1!$B$2:$B$13',
  trendline: {
    trendType: 'linear', // linear | exponential | logarithmic | polynomial | power | movingAverage
    order: 2,            // polynomial order (integer 2-6, for the polynomial type)
    period: 3,           // moving average period (integer >= 2, for the movingAverage type)
    forward: 2,          // periods to forecast forward
    backward: 1,         // periods to forecast backward
    displayEq: true,     // display the trendline equation
    displayRSqr: true,   // display the R-squared value
  },
});
```

### Trendline types

| Type | Use case |
|------|----------|
| `linear` | Straight line best fit |
| `exponential` | Exponential growth or decay |
| `logarithmic` | Logarithmic curve |
| `polynomial` | Polynomial fit (order 2-6) |
| `power` | Power law relationship |
| `movingAverage` | Smoothing with an N-period window (period >= 2) |

## Error bars

Add error bars to a series. Like trendlines, they are dropped for pie, doughnut and radar charts.

```typescript
builder.addSeries({
  nameLiteral: 'Measurements',
  valRef: 'Sheet1!$B$2:$B$10',
  errorBars: {
    errType: 'percentage', // fixedVal | percentage | stdDev | stdErr | custom
    direction: 'both',     // both | plus | minus (default both)
    value: 10,             // the amount, for fixedVal or percentage; written whenever set
  },
});
```

The builder option takes `errType`, `direction` and `value`. The data model (`ErrorBarsData`) also has `errDir` (`'x'` or `'y'`, the axis the bars follow) and, for `errType: 'custom'`, `plusRef` and `minusRef` (the ranges of the positive and negative amounts); set those on `built.chart.series[i].errorBars` after `build()`.

## Combo charts

`secondaryChart(builder)` draws a second chart type in the same plot area. The other builder's chart type, series and chart-type options are used; its own axes, title, legend and anchor are not written.

```typescript
import { ChartBuilder } from 'modern-xlsx';

const built = new ChartBuilder('column')
  .title('Revenue vs Growth Rate')
  .addSeries({ nameLiteral: 'Revenue', valRef: 'Sheet1!$B$2:$B$5' })
  .secondaryChart(
    new ChartBuilder('line').addSeries({ nameLiteral: 'Growth %', valRef: 'Sheet1!$C$2:$C$5' }),
  )
  .build();

console.log(built.chart.series[0]?.order, built.chart.secondaryChart?.series[0]?.order); // 0 1

// Optional: draw the line series on its own value axis, on the right
built.chart.secondaryValAxis = {
  id: 2,
  crossAx: 3,
  position: 'right',
  title: { text: 'Growth Rate (%)' },
};
built.chart.secondaryCatAxis = {
  id: 3,
  crossAx: 2,
  delete: true, // hidden: the secondary series share the primary categories
};

ws.addChartData(built);
```

The secondary series continue the primary chart's numbering, so their `order` values do not repeat (Excel refuses a chart where two series share one). Without `secondaryCatAxis` and `secondaryValAxis` the secondary chart is drawn on the primary axes. Secondary axes need ids that differ from the primary axes (0 and 1) and `crossAx` values that point at each other. A secondary chart cannot have a secondary chart of its own: `build()` throws a `RangeError`.

## Chart style presets

modern-xlsx bundles 8 color palettes, keyed by numeric style ID 1-8. The `c:style` value itself accepts 1-48, but IDs 9-48 have no bundled palette:

```typescript
import { getChartStylePalette } from 'modern-xlsx';

// Get a palette by style ID; IDs other than 1-8 throw a RangeError
const palette = getChartStylePalette(1);
console.log(palette); // [ '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47' ]

// Apply a built-in chart style to the chart
builder.style(1);
```

`CHART_STYLE_PALETTES` is the same data as a `ReadonlyMap` from style ID to palette.

**Available palettes:**

| ID | Description |
|----|-------------|
| `1` | Office default |
| `2` | Colorful |
| `3` | Blue monochrome |
| `4` | Orange monochrome |
| `5` | Gray monochrome |
| `6` | Green monochrome |
| `7` | Darker accents |
| `8` | Darkest accents |

## Reading charts

Charts are parsed when reading XLSX files. The model covers the 10 types above; a chart part the model cannot represent (a 3-D, surface or bar/pie-of-pie chart type, a third chart-type element, an axis the model has no slot for, or a `c:userShapes` or `c:externalData` reference) is kept verbatim in `rawXml`, and while `rawXml` is set the writer emits those bytes unchanged instead of the model. Delete `rawXml` to write the chart from the model.

```typescript
import { readFile } from 'modern-xlsx';

const wb = await readFile('charts.xlsx');

// Access all charts on the sheet (getSheet returns undefined for an unknown name)
const charts = wb.getSheet('Sheet1')?.charts ?? [];
console.log(`Found ${charts.length} chart(s)`);

for (const chart of charts) {
  console.log('Type:', chart.chart.chartType);
  console.log('Title:', chart.chart.title?.text);
  console.log('Series:', chart.chart.series.length);

  for (const s of chart.chart.series) {
    console.log(`  - ${s.nameLiteral ?? s.name}: ${s.valRef}`);
  }
}
```

### Chart data structure

```typescript
interface WorksheetChartData {
  chart: ChartDataModel;
  anchor: ChartAnchorData;
}

interface ChartDataModel {
  chartType: ChartType;
  title?: ChartTitleData | null;
  readonly series: ChartSeriesData[];
  catAxis?: ChartAxisData | null;
  valAxis?: ChartAxisData | null;
  legend?: ChartLegendData | null;
  dataLabels?: DataLabelsData | null;
  grouping?: ChartGrouping | null;
  scatterStyle?: ScatterStyle | null;
  radarStyle?: RadarStyle | null;
  holeSize?: number | null;
  barDirHorizontal?: boolean | null;
  styleId?: number | null;
  plotAreaLayout?: ManualLayoutData | null;
  secondaryChart?: ChartDataModel | null;
  secondaryValAxis?: ChartAxisData | null;
  secondaryCatAxis?: ChartAxisData | null;
  showDataTable?: boolean;
  view3d?: View3DData | null;
  autoTitleDeleted?: boolean | null; // c:autoTitleDeleted; unset: 1 without a title, 0 with one
  rawXml?: string | null; // the chart part exactly as read, written unchanged while set
  rawRels?: string | null; // the chart part's .rels as read
}
```

Every type named here is exported by the package. The definitions, with a comment on each member, are in [`src/model/types/charts.ts`](https://github.com/ABCrimson/modern-xlsx/blob/v1.3.0/packages/modern-xlsx/src/model/types/charts.ts).

## Removing charts

```typescript
// Remove by index; returns false when the index is out of range
const removed = ws.removeChart(0);
```

## Round-trip fidelity

Charts written by modern-xlsx survive a write-read round trip:

```typescript
import { readBuffer, Workbook } from 'modern-xlsx';

// Write
const wb1 = new Workbook();
const ws1 = wb1.addSheet('Sheet1');
ws1.addChart('bar', (b) => {
  b.title('Test').addSeries({ nameLiteral: 'S1', valRef: 'Sheet1!$A$1:$A$5' });
});
const buf = await wb1.toBuffer();

// Read back
const wb2 = await readBuffer(buf);
const ws2 = wb2.getSheet('Sheet1');
console.log(ws2?.charts[0]?.chart.title?.text); // 'Test'
console.log(ws2?.charts[0]?.chart.series[0]?.nameLiteral); // 'S1'
```

The model preserves type, title, series, categories, values, axes, legend, trendlines, error bars, 3-D rotation, data labels, combo charts and style. Charts the model does not cover are preserved through `rawXml` (see above).

## Examples

### Multi-series column chart

```typescript
ws.addChart('column', (b) => {
  b.title('Quarterly Revenue by Region')
   .addSeries({
     nameLiteral: 'North',
     catRef: 'Sheet1!$A$2:$A$5',
     valRef: 'Sheet1!$B$2:$B$5',
   })
   .addSeries({
     nameLiteral: 'South',
     catRef: 'Sheet1!$A$2:$A$5',
     valRef: 'Sheet1!$C$2:$C$5',
   })
   .addSeries({
     nameLiteral: 'West',
     catRef: 'Sheet1!$A$2:$A$5',
     valRef: 'Sheet1!$D$2:$D$5',
   })
   .grouping('clustered')
   .legend('bottom');
});
```

### Pie chart

```typescript
ws.addChart('pie', (b) => {
  b.title('Market Share')
   .addSeries({
     nameLiteral: 'Share',
     catRef: 'Sheet1!$A$2:$A$5',
     valRef: 'Sheet1!$B$2:$B$5',
   })
   .dataLabels({ showPercent: true, showCatName: true });
});
```

### Scatter with trendline

```typescript
ws.addChart('scatter', (b) => {
  b.title('Correlation Analysis')
   .addSeries({
     nameLiteral: 'Data Points',
     xValRef: 'Sheet1!$A$2:$A$20',
     valRef: 'Sheet1!$B$2:$B$20',
     marker: 'circle',
     trendline: {
       trendType: 'linear',
       displayEq: true,
       displayRSqr: true,
     },
   })
   .scatterStyle('lineMarker');
});
```

### Stacked area chart

```typescript
ws.addChart('area', (b) => {
  b.title('Cumulative Sales')
   .addSeries({ nameLiteral: 'Online', valRef: 'Sheet1!$B$2:$B$13' })
   .addSeries({ nameLiteral: 'Retail', valRef: 'Sheet1!$C$2:$C$13' })
   .grouping('stacked')
   .legend('right');
});
```

### Doughnut chart

```typescript
ws.addChart('doughnut', (b) => {
  b.title('Budget Allocation')
   .addSeries({
     nameLiteral: 'Budget',
     catRef: 'Sheet1!$A$2:$A$6',
     valRef: 'Sheet1!$B$2:$B$6',
   })
   .holeSize(60)
   .dataLabels({ showPercent: true });
});
```

### Column chart with a 3-D rotation

The model writes only 2-D chart types, so `view3d` stores the `c:view3D` rotation but does not make a 3-D chart; 3-D charts read from a file are kept in `rawXml`.

```typescript
ws.addChart('column', (b) => {
  b.title('Sales View')
   .addSeries({ nameLiteral: 'Sales', valRef: 'Sheet1!$B$2:$B$5' })
   .view3d({ rotX: 15, rotY: 20, perspective: 30 });
});
```
