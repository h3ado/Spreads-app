/**
 * Writes one exported .xlsx per part of the Excel converter into a folder, to open
 * in real Excel and look at. Every file goes through this app's import and export
 * (the source is a fixture in tests/fixtures/xlsx or workbook data built here), so
 * what Excel shows is what an Export from the app produces.
 *
 * Only functions from Excel 2016 are used, so a copy of Excel with that function
 * set shows no #NAME?.
 *
 * Usage: node scripts/xlsx-excel-check.mjs <output-folder>
 * A CHECKLIST.txt in the folder says what each file should show.
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = process.argv[2]
if (!out) {
  console.error('Usage: node scripts/xlsx-excel-check.mjs <output-folder>')
  process.exit(1)
}
mkdirSync(out, { recursive: true })

// Vite loads the TypeScript sources exactly as the app bundles them. Its own cache folder keeps
// a running dev server's optimised dependencies untouched.
const server = await createServer({ root, cacheDir: join(tmpdir(), 'spreadsheet-xlsx-excel-check-vite'), logLevel: 'error', server: { middlewareMode: true, hmr: false }, appType: 'custom', optimizeDeps: { noDiscovery: true } })
const io = await server.ssrLoadModule('/src/io/index.ts')
const { createSpec } = await server.ssrLoadModule('/src/charts/model.ts')

const fixture = (name) => new Uint8Array(readFileSync(join(root, 'tests', 'fixtures', 'xlsx', name)))
const complete = (workbook) => ({ id: 'wb', appVersion: '1', locale: 'enUS', styles: {}, ...workbook })
const checklist = []

async function write(file, workbook, expect, options = {}) {
  const report = new io.FileReport()
  const bytes = await io.encodeFile('xlsx', complete(workbook), { report, ...options })
  writeFileSync(join(out, file), bytes)
  const notes = report.items.filter((item) => item.severity !== 'info').map((item) => `    report: ${item.part}: ${item.message}`)
  checklist.push(`${file}\n${expect.map((line) => `  - ${line}`).join('\n')}${notes.length ? `\n${notes.join('\n')}` : ''}\n`)
  console.log(`${file}: ${bytes.length} bytes`)
}

async function fromFixture(name, password) {
  return io.decodeFile(name, fixture(name), { password })
}

/** A workbook without the names Excel 2016 cannot evaluate (LAMBDA). */
function withoutLambdaNames(workbook) {
  const resources = (workbook.resources ?? []).map((resource) => {
    if (resource.name !== 'SHEET_DEFINED_NAME_PLUGIN') return resource
    const names = JSON.parse(resource.data)
    for (const [id, item] of Object.entries(names)) if (/LAMBDA/i.test(item.formulaOrRefString)) delete names[id]
    return { ...resource, data: JSON.stringify(names) }
  })
  return { ...workbook, resources }
}

await write('01-defined-names.xlsx', withoutLambdaNames(await fromFixture('names.xlsx')), [
  'Formulas > Name Manager lists Revenue (Model!$B$2:$B$7), TaxRate (comment "Corporate tax"), GrossMargin (a formula) and two sheet-scoped "Local" names (Model and Inputs).',
  'Secret is hidden (not in Name Manager).',
  'Model!H1 = SUM(Revenue)*TaxRate shows 225 after recalculation (Revenue 100..200 = 900, tax 0.25).',
  'Page Layout: the Model sheet has print area A1:D7 with row 1 repeated.',
])

await write('02-conditional-formatting.xlsx', await fromFixture('conditional-formatting.xlsx'), [
  'Home > Conditional Formatting > Manage Rules (This Worksheet) lists 19 rules in this order: cell value > 20, between -10 and 10 (Stop If True), text contains "apple", duplicates, top 3, bottom 20%, above average, below average, formula MOD(E1,2)=0, 2-colour scale, 3-colour scale, data bar, 3 arrows, 5 ratings (reversed, icon only), 4 traffic lights, last 7 days, unique, begins with "k", blanks.',
  'Column A: 30, 40, 50 pink with dark red text; -10, 0, 10 yellow.',
  'Column B: "apple" and "apple pie" bold red on pink; "kiwi" green; duplicates highlighted.',
  'Columns F and G: red-to-green colour scales (G has a yellow midpoint). Column H: blue data bars. Column C: arrows; column D: rating bars without numbers; column E: traffic lights.',
  'Column J (empty): pink (blanks rule).',
])

await write('03-data-validation.xlsx', await fromFixture('validation.xlsx'), [
  'Inputs!A1:A5: dropdown Yes/No/Maybe with input message "Answer / Pick one".',
  'B1:B5: dropdown North/South/East/West from Lists!A1:A4; typing "X" gives a Warning alert "Region / Not a region".',
  'C1: list from the name Regions, with the arrow hidden.',
  'D1:D5 whole number 1-10 (Stop alert "1 to 10"); E decimal > 0.5 (Information alert); F date >= 1 Jan 2024; G time < 12:00; H text length <= 8; I1:I5 and K1:K2 custom formula; J1:J3 a TRUE/FALSE list.',
])

await write('04-notes.xlsx', await fromFixture('comments.xlsx'), [
  'Notes sheet: red note markers on A1 ("Source: FY24 budget pack") and B3 (two lines); hover shows them. More sheet: note on C5.',
])

await write('04b-threaded-comments.xlsx', await fromFixture('threaded-comments.xlsx'), [
  'Plan sheet: a comment thread on B1 by Ana Analyst with a reply by Bob Builder; a resolved thread on B3; a plain note on A2.',
  'Review > Show Comments lists both threads (Excel 365); Excel 2016 shows the legacy "[Threaded comment]" text instead.',
])

await write('05-hyperlinks.xlsx', await fromFixture('hyperlinks.xlsx'), [
  'Links!A1 opens https://example.com/report?q=1 (tooltip "Open the report"); A2 is a mailto link; A3 jumps to \'Target Sheet\'!B2; A4 jumps to the name Destination; A5 is a HYPERLINK() formula.',
])

await write('06-tables.xlsx', await fromFixture('tables.xlsx'), [
  'Sales!A1:D6 is a table "Sales" (blue Medium 2 style, banded rows) with a totals row: Units 34, Total 93 (SUBTOTAL formulas).',
  'Column Total is a calculated column (Units*Price); F1 = SUM(Sales[Total]) = 93.',
  'Filter buttons on the header row. Excel opens it without a repair message.',
])

await write('07-autofilter.xlsx', await fromFixture('filters.xlsx'), [
  'Data sheet: AutoFilter on A1:C7; Region filtered to North and South, Amount filtered > 15 and < 80; rows 5-7 hidden; sorted by Amount descending.',
  'Top sheet: Top 2 filter on column A.',
])

await write('08-pictures.xlsx', await fromFixture('images.xlsx'), [
  'Pictures sheet: a red rectangle at B3 (80 x 40 px, moves with cells) and a blue square stretched over E2:F5 (moves and sizes with cells).',
])

await write('09a-charts-from-excel.xlsx', await fromFixture('charts.xlsx'), [
  'Model sheet: 10 live charts over A1:D7 — clustered column "Revenue" with data labels and legend on top, 100% stacked bar "Mix", line "Trend" (red, smooth), pie "Costs", doughnut, scatter "Cost vs revenue", stacked area, filled radar, bubble, combo "Revenue and margin" (columns + margin line on a secondary axis titled "Margin").',
  'Stock sheet: an open-high-low-close chart with high-low lines and up/down bars.',
  'Changing a number in B2 updates the charts (they reference the cells).',
])

// Charts made in the app, one per family Excel has.
const cellData = { 0: { 0: { v: 'Item', t: 1 }, 1: { v: 'Sales', t: 1 }, 2: { v: 'Costs', t: 1 }, 3: { v: 'Units', t: 1 }, 4: { v: 'Close', t: 1 } } }
const rows = [['North', 120, 80, 14, 31], ['South', 95, 70, 9, 33], ['East', 140, 90, 17, 30], ['West', 60, 55, 6, 35], ['Online', 180, 100, 22, 36]]
rows.forEach((row, r) => { cellData[r + 1] = Object.fromEntries(row.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })
const families = [
  ['column', 'clustered'], ['column', 'stacked'], ['bar', 'percent'], ['line', 'markers'], ['area', 'stacked'], ['pie', 'pie'], ['pie', 'doughnut'],
  ['scatter', 'markers'], ['bubble', 'default'], ['radar', 'filled'], ['stock', 'hlc'], ['combo', 'default'],
  ['waterfall', 'default'], ['funnel', 'default'], ['treemap', 'default'], ['sunburst', 'default'], ['histogram', 'histogram'], ['histogram', 'pareto'], ['boxplot', 'default'],
]
const data = {}
const order = []
families.forEach(([type, subtype], i) => {
  const id = `chart-${i + 1}`
  const columns = type === 'stock' ? { startColumn: 0, endColumn: 3 } : type === 'scatter' || type === 'bubble' ? { startColumn: 1, endColumn: 3 } : type === 'pie' || type === 'waterfall' || type === 'funnel' || type === 'treemap' || type === 'sunburst' || type === 'histogram' ? { startColumn: 0, endColumn: 1 } : { startColumn: 0, endColumn: 2 }
  const spec = createSpec({ id, type, subtype, source: { sheetId: 's1', range: { startRow: 0, endRow: 5, ...columns } } })
  spec.title = `${type} / ${subtype}`
  if (type === 'combo') spec.series = { 1: { kind: 'line', secondary: true } }
  if (type === 'waterfall') spec.options.totals = [4]
  if (type === 'stock') spec.series = {}
  const left = 46 + 6 * 88 + (i % 3) * 420
  const top = 20 + Math.floor(i / 3) * 280
  data[id] = { subUnitId: 's1', drawingId: id, drawingType: 8, componentKey: 'sheet-chart', allowTransform: true, data: { spec }, transform: { left, top, width: 400, height: 260 } }
  order.push(id)
})
await write('09b-charts-from-app.xlsx', {
  sheetOrder: ['s1'],
  sheets: { s1: { id: 's1', name: 'Charts', cellData } },
  resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ s1: { data, order } }) }],
}, [
  '19 charts beside the table A1:E6, titled "<type> / <subtype>": clustered and stacked column, 100% bar, line with markers, stacked area, pie, doughnut, scatter, bubble, filled radar, high-low-close stock, combo (Costs as a line on a secondary axis), then waterfall (Online as a total), funnel, treemap, sunburst, histogram, Pareto and box & whisker.',
  'The last seven are Office 2016 chart types written as chartEx parts with the packaging that opened cleanly in Excel (style and colour parts, unique shape ids): waterfall in the app colours (blue increases, red decreases, grey total for Online), funnel, treemap and sunburst in Excel\'s colourful palette, histogram, Pareto (bars + cumulative line) and box & whisker. The file must open without a repair prompt and keep all 19 charts.',
  'The stock chart reads columns as high (Sales), low (Costs), close (Units); its numbers are only there to show the shape.',
])

await write('09c-chartex-from-excel.xlsx', await fromFixture('chartex.xlsx'), [
  'Data sheet: waterfall "Bridge" (End a total; blue up, red down, grey totals, as the app draws it), funnel "Pipeline", histogram "Spread" (3 bins), Pareto, box & whisker "Boxes" (two series, inclusive quartiles), treemap "Blocks". Must open without a repair prompt; bars in colour, not black.',
])

await write('10-outline.xlsx', await fromFixture('outline.xlsx'), [
  'Outline sheet: row outline levels 1-3 in the left margin; rows 3-4 (level 2) collapsed under row 5; columns B:E grouped and collapsed (the + above column F).',
])

await write('11-protection.xlsx', await fromFixture('protection.xlsx'), [
  'Locked sheet is protected (password "secret"): only B1 can be edited; C1\'s formula is hidden; sorting, AutoFilter and formatting columns stay allowed (the file allows them).',
  'Review > Protect Workbook is on (structure; password "book"): sheets cannot be added or renamed.',
  'Open sheet is not protected.',
])

await write('12-print-settings.xlsx', await fromFixture('print.xlsx'), [
  'Report sheet, File > Print: landscape A4, fit to 1 page wide, margins 0.5"/0.8", header "Quarterly report" (bold, centre), footer "Page 1 of N" (right), gridlines and headings printed, centred horizontally, print area A1:D60, row 1 and column A repeated, manual page breaks after row 30 and column B.',
  'Scaled sheet: Letter paper, 75% scale.',
])

await write('13-view-theme-calculation.xlsx', await fromFixture('view.xlsx'), [
  'Opens on the Second sheet, zoomed to 150%, without gridlines or headings, with C3 selected.',
  'First!A1 has a light blue fill (Accent 1, 40% lighter of the file\'s Office 2007 theme: #95B3D7).',
  'Formulas > Calculation Options is Manual; File > Options > Formulas: iterative calculation on, 50 iterations, max change 0.01, R1C1 reference style on.',
])

await write('14-rich-text.xlsx', await fromFixture('rich-text.xlsx'), [
  'Rich!A1 reads "Plain bold red and italic big" with "bold red" bold and red and "italic big" in 14 pt Georgia italic.',
])

await write('15-what-if.xlsx', await fromFixture('what-if-excel.xlsx'), [
  'Plan!E2:E4 is a data table: the formula bar shows {=TABLE(,B1)}; values 800, 1000, 1200 for prices 8, 10, 12 in D2:D4.',
  'Data > What-If Analysis > Scenario Manager lists "High price" (B1 = 12, comment Optimistic) and "Low price" (B1 = 8).',
  'Formulas > Watch Window lists Plan!B3.',
  'F4 keeps the value 0.05 from the external link (Excel may ask to update links).',
])

await write('16-from-xls.xlsx', await io.decodeFile('legacy.xls', fixture('legacy.xls')), [
  'Stock sheet: Item/Qty/Price/Total table, Price formatted 0.00, A6:C6 merged, a note on A2 ("Fresh stock"). Other sheet: "Second sheet", 42.',
])

await write('17-from-encrypted.xlsx', await fromFixture('encrypted-agile.xlsx', 'Fixture-Pass-2026'), [
  'The decrypted content of the test file (rich text in Rich!A1). The export is not password-protected (exporting with a password is not implemented).',
])

// ----------------------------------------------------------------- chart extras (sparklines, trendlines, ...)
const { createGroup } = await server.ssrLoadModule('/src/charts/sparklines/model.ts')
const { defaultTrendline, defaultErrorBars } = await server.ssrLoadModule('/src/charts/model.ts')
const r = (startRow, endRow, startColumn, endColumn) => ({ startRow, endRow, startColumn, endColumn })
const cells = (table) => Object.fromEntries(table.map((row, ri) => [ri, Object.fromEntries(row.flatMap((v, c) => (v === null || v === undefined ? [] : [[c, { v, t: typeof v === 'number' ? 2 : 1 }]])))]))
const drawings = (sheetId, specs) => {
  const d = {}
  const o = []
  specs.forEach((spec, i) => {
    d[spec.id] = { subUnitId: sheetId, drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', allowTransform: true, data: { spec }, transform: { left: 46 + 8 * 88 + (i % 2) * 440, top: 20 + Math.floor(i / 2) * 290, width: 420, height: 270 } }
    o.push(spec.id)
  })
  return { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ [sheetId]: { data: d, order: o } }) }
}

// 18: sparklines
const months = ['Region', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
const sparkRows = [
  ['North', 12, 15, 14, 19, 22, 26, 24, 21, 25, 28, 30, 33],
  ['South', 9, -4, 6, 11, -8, 5, 7, -3, 10, 12, -6, 8],
  ['East', 14, 13, null, 16, 18, null, 21, 20, 19, 23, 25, 27],
  ['West', 7, 9, 12, 8, 6, 9, 11, 13, 10, 8, 12, 15],
]
const spark = (row) => ({ row, column: 13, source: { sheetId: 'sp', range: r(row, row, 1, 12) } })
const sparkGroups = [
  createGroup({ id: 'g1', type: 'line', sparklines: [spark(1)], markers: true, high: true, low: true, colors: { ...createGroup({ id: 'x', sparklines: [] }).colors } }),
  createGroup({ id: 'g2', type: 'column', sparklines: [{ ...spark(2), column: 14 }, { ...spark(1), column: 14 }], negative: true, axis: true }),
  createGroup({ id: 'g3', type: 'winloss', sparklines: [{ ...spark(2), column: 15 }], axis: true, negative: true }),
  createGroup({ id: 'g4', type: 'line', sparklines: [spark(3)], emptyCells: 'gap', first: true, last: true }),
  createGroup({ id: 'g5', type: 'line', sparklines: [{ ...spark(3), column: 14 }], emptyCells: 'span', lineWeight: 2 }),
  createGroup({ id: 'g6', type: 'line', sparklines: [spark(4), { ...spark(2), row: 2, column: 13 }], minAxis: 'group', maxAxis: 'custom', manualMax: 40, rightToLeft: true }),
]
await write('18-sparklines.xlsx', {
  sheetOrder: ['sp'],
  sheets: { sp: { id: 'sp', name: 'Sparks', cellData: cells([[...months, 'Line', 'Column', 'Win/Loss'], ...sparkRows]) } },
  resources: [{ name: 'SHEET_SPARKLINE_PLUGIN', data: JSON.stringify({ version: 1, sheets: { sp: sparkGroups } }) }],
}, [
  'Sheet "Sparks": months Jan-Dec in B:M, sparklines in N:P (Insert > Sparklines; select a sparkline cell and the Sparkline tab shows its group).',
  'N2 (North): blue line with markers on every point, high point green, low point red.',
  'O2 and O3: column sparklines (one group); O3 (South) has negative months in red and a horizontal axis.',
  'P3 (South): win/loss: up blocks for positive months, down blocks (red) for negative ones, axis in the middle.',
  'N4 (East, two empty months): line broken at the gaps, first point purple, last point orange; O4: the same data with the gaps connected and a thicker line.',
  'N5 (West) and N3 (South) are one group with vertical axis minimum "Same for all sparklines", maximum fixed at 40, plotted right-to-left (December on the left).',
  'Excel must open the file without a repair prompt; Sparkline > Edit Data shows each source range (e.g. Sparks!B2:M2).',
])

// 19: trendlines and error bars
const trendTable = [['Month', 'Sales', 'Cost', 'Upper', 'Lower'], ['Jan', 12, 8, 1.5, 1], ['Feb', 15, 9, 1, 0.5], ['Mar', 14, 11, 2, 1], ['Apr', 19, 12, 1, 1], ['May', 22, 13, 2.5, 1.5], ['Jun', 26, 15, 1, 2]]
const tr = (type, extra = {}) => ({ ...defaultTrendline(type), showEquation: type !== 'movingAverage', showR2: type !== 'movingAverage', ...extra })
const trendSpecs = [
  ['linear', {}, 'Linear, equation and R² shown'],
  ['exponential', { forward: 2 }, 'Exponential, forecast 2 periods forward'],
  ['logarithmic', {}, 'Logarithmic'],
  ['polynomial', { order: 3 }, 'Polynomial order 3'],
  ['power', { backward: 0.5 }, 'Power, forecast 0.5 back'],
  ['movingAverage', { period: 3 }, '3-period moving average'],
].map(([type, extra, title], i) => {
  const spec = createSpec({ id: `t${i}`, type: i === 3 ? 'scatter' : 'line', subtype: i === 3 ? 'markers' : 'markers', source: { sheetId: 'tr', range: r(0, 6, 0, 1) } })
  spec.title = title
  spec.series = { 0: { trendline: tr(type, extra) } }
  if (type === 'linear') spec.series[0].trendline.intercept = null
  return spec
})
const errSpec = (id, title, type, bars, sub = 'clustered') => {
  const spec = createSpec({ id, type, subtype: sub, source: { sheetId: 'tr', range: r(0, 6, 0, 2) } })
  spec.title = title
  spec.series = { 0: { errorBars: bars } }
  return spec
}
const errorSpecs = [
  errSpec('e1', 'Error bars: fixed 2 (Sales)', 'column', { y: { ...defaultErrorBars('fixed'), value: 2 } }),
  errSpec('e2', 'Error bars: 10% plus only, no caps', 'column', { y: { ...defaultErrorBars('percent'), value: 10, direction: 'plus', cap: false } }),
  errSpec('e3', 'Error bars: 1 standard deviation', 'line', { y: { ...defaultErrorBars('stddev'), value: 1 } }, 'markers'),
  errSpec('e4', 'Error bars: standard error', 'line', { y: defaultErrorBars('stderr') }, 'markers'),
  errSpec('e5', 'Error bars: custom (+ D2:D7, − E2:E7)', 'column', { y: { ...defaultErrorBars('custom'), plus: 'Trends!D2:D7', minus: 'Trends!E2:E7' } }),
]
const xySpec = createSpec({ id: 'xy', type: 'scatter', subtype: 'markers', source: { sheetId: 'tr', range: r(0, 6, 1, 2) } })
xySpec.title = 'Scatter: X and Y error bars (fixed 0.5 / 5%)'
xySpec.series = { 0: { errorBars: { x: { ...defaultErrorBars('fixed'), value: 0.5 }, y: { ...defaultErrorBars('percent'), value: 5 } } } }
await write('19-trendlines-errorbars.xlsx', {
  sheetOrder: ['tr'],
  sheets: { tr: { id: 'tr', name: 'Trends', cellData: cells(trendTable) } },
  resources: [drawings('tr', [...trendSpecs, ...errorSpecs, xySpec])],
}, [
  'Sheet "Trends": 12 charts of Sales (B) by month (A). The first six each have one trendline (Format Trendline shows the same type):',
  '  Linear: y = 2.743x + 8.4, R² = 0.9272 shown on the chart.',
  '  Exponential with Forecast Forward 2 (the dotted line runs two months past Jun).',
  '  Logarithmic with equation and R².',
  '  Polynomial order 3 on a scatter chart (X is the month number 1-6, as Excel uses for text X values).',
  '  Power with Forecast Backward 0.5.',
  '  "3 per. Mov. Avg. (Sales)": starts at Mar, no equation.',
  'Then error bars on Sales: fixed 2; 10% plus direction without end caps; 1 standard deviation (every bar centred on the mean, 18 ± 5.33); standard error; custom with the plus amounts from D2:D7 and minus from E2:E7 (Format Error Bars > Custom > Specify Value shows those ranges).',
  'Last: a scatter with horizontal error bars of 0.5 and vertical error bars of 5%.',
])

// 20: per-point and per-series formatting
const pointTable = [['Quarter', 'Revenue', 'Margin', 'Change'], ['Q1', 120, 18, 4], ['Q2', 95, 12, -6], ['Q3', 140, 21, 9], ['Q4', 160, 25, -3]]
const pp = []
{
  const s = createSpec({ id: 'p1', type: 'column', subtype: 'clustered', source: { sheetId: 'pp', range: r(0, 4, 0, 2) } })
  s.title = 'Q3 bar purple; labels: series + value, inside end; gap 50%, overlap -10%'
  s.options = { ...s.options, gapWidth: 50, overlap: -10 }
  s.series = { 0: { points: { 2: { color: '#6a4ce2' } }, labels: true, label: { value: true, category: false, series: true, percent: false, position: 'insideEnd', format: '#,##0' } } }
  pp.push(s)
}
{
  const s = createSpec({ id: 'p2', type: 'pie', subtype: 'pie', source: { sheetId: 'pp', range: r(0, 4, 0, 1) } })
  s.title = 'Pie: Q2 slice dark red and pulled out 25%; labels: category + percent'
  s.series = { 0: { points: { 1: { color: '#a61e1f', explode: 25 } }, labels: true, label: { value: false, category: true, series: false, percent: true, position: 'bestFit', format: null } } }
  pp.push(s)
}
{
  const s = createSpec({ id: 'p3', type: 'line', subtype: 'plain', source: { sheetId: 'pp', range: r(0, 4, 0, 2) } })
  s.title = 'Revenue: diamond markers size 9, 4 px dashed line; Margin smoothed and not in the legend'
  s.series = { 0: { marker: { symbol: 'diamond', size: 9 }, lineWidth: 4, dash: 'dash' }, 1: { smooth: true, legendHidden: true } }
  s.legend = { show: true, position: 'bottom' }
  pp.push(s)
}
{
  const s = createSpec({ id: 'p4', type: 'column', subtype: 'clustered', source: { sheetId: 'pp', range: r(0, 4, 0, 3) } })
  s.title = 'Change: invert if negative (Q2, Q4 pale with outline); chart and plot area filled'
  s.series = { 0: { hidden: true }, 1: { hidden: true }, 2: { invertIfNegative: true } }
  s.chartArea = { fill: '#fafafa', border: '#7d848f' }
  s.plotArea = { fill: '#eef4fc', border: null }
  pp.push(s)
}
await write('20-per-point-formatting.xlsx', {
  sheetOrder: ['pp'],
  sheets: { pp: { id: 'pp', name: 'Points', cellData: cells(pointTable) } },
  resources: [drawings('pp', pp)],
}, [
  'Sheet "Points": four charts, each title says what to look for.',
  '1: Q3 Revenue column purple (Format Data Point), labels "Revenue, 140" at the inside end of each Revenue bar, wider bars (gap width 50%) slightly apart (overlap -10%).',
  '2: Pie with the Q2 slice dark red and exploded 25% (Format Data Point > Point Explosion), labels like "Q2, 19%".',
  '3: Revenue line with diamond markers (size 9), 4 px dash line; Margin smoothed; the legend shows only Revenue (Margin\'s legend entry deleted).',
  '4: Only "Change" shown; Q2 and Q4 negative bars inverted (Format Data Series > Invert if negative). Chart area light grey with a grey border, plot area pale blue.',
])

// 21: date axis and axis options
const dates = [45292, 45293, 45299, 45323, 45352, 45444, 45658]
const dateTable = [['Date', 'Price', 'Volume'], ...dates.map((d, i) => [d, 100 + i * 7 + (i % 2 ? -5 : 3), 12000 + i * 3500])]
const dateCells = cells(dateTable)
for (let i = 1; i <= dates.length; i++) dateCells[i][0].s = 'd'
const ax = []
{
  const s = createSpec({ id: 'a1', type: 'line', subtype: 'markers', source: { sheetId: 'ax', range: r(0, 7, 0, 1) } })
  s.title = 'Date axis: points spaced by time (1 Jan, 2 Jan, 8 Jan, 1 Feb, 1 Mar, 1 Jun 2024, 1 Jan 2025)'
  s.axes.x = { ...s.axes.x, format: 'd mmm yyyy', labelRotation: -45 }
  ax.push(s)
}
{
  const s = createSpec({ id: 'a2', type: 'column', subtype: 'clustered', source: { sheetId: 'ax', range: r(0, 7, 0, 2) } })
  s.title = 'Volume in thousands, value axis reversed, ticks outside, minor gridlines, text axis'
  s.series = { 0: { hidden: true } }
  s.axes.x = { ...s.axes.x, kind: 'text', majorTicks: 'out' }
  s.axes.y = { ...s.axes.y, displayUnits: 'thousands', reverse: true, majorTicks: 'out', minorTicks: 'in', minorGridlines: true }
  ax.push(s)
}
{
  const s = createSpec({ id: 'a3', type: 'line', subtype: 'plain', source: { sheetId: 'ax', range: r(0, 7, 0, 1) } })
  s.title = 'Horizontal axis crosses at 110; title linked to cell E1'
  s.titleRef = '=Axes!E1'
  s.axes.y = { ...s.axes.y, crossesAt: 110 }
  ax.push(s)
}
{
  const s = createSpec({ id: 'a4', type: 'scatter', subtype: 'markers', source: { sheetId: 'ax', range: r(0, 7, 1, 2) } })
  s.title = 'Log scale base 2 on Y'
  s.axes.y = { ...s.axes.y, log: true, logBase: 2 }
  ax.push(s)
}
dateCells[0][4] = { v: 'Price from E1 (linked title)', t: 1 }
await write('21-date-axis-and-axes.xlsx', {
  sheetOrder: ['ax'],
  styles: { d: { n: { pattern: 'd mmm yyyy' } } },
  sheets: { ax: { id: 'ax', name: 'Axes', cellData: dateCells } },
  resources: [drawings('ax', ax)],
}, [
  'Sheet "Axes": dates in A (irregular), price in B, volume in C.',
  '1: Date axis (Format Axis > Axis Type: Date axis): the first three points bunched together, then wide gaps; labels slanted 45°.',
  '2: Volume columns with the vertical axis showing "Thousands" (display units), values reversed (bars hang from the top), outside major ticks, inside minor ticks, minor gridlines; category axis is a Text axis (evenly spaced).',
  '3: The horizontal axis crosses the vertical axis at 110; the chart title is linked to cell E1 (the formula bar shows =Axes!$E$1 when the title is selected), so it reads "Price from E1 (linked title)".',
  '4: Scatter with a logarithmic vertical axis, base 2.',
])

// 22: map exported as a column chart
const mapTable = [['Country', 'GDP (USD tn)'], ['United States', 27.4], ['China', 17.8], ['Germany', 4.5], ['Japan', 4.2], ['India', 3.6], ['France', 3.0]]
const mapSpec = createSpec({ id: 'm1', type: 'map', subtype: 'world', source: { sheetId: 'mp', range: r(0, 6, 0, 1) } })
mapSpec.title = 'GDP by country (a filled map in the app)'
await write('22-map-as-column.xlsx', {
  sheetOrder: ['mp'],
  sheets: { mp: { id: 'mp', name: 'Map', cellData: cells(mapTable) } },
  resources: [drawings('mp', [mapSpec])],
}, [
  'Sheet "Map": one clustered column chart "GDP by country (a filled map in the app)" with six countries; it is a filled map in the app. Excel\'s own filled maps need Bing map services, so the export is a column chart of the same data (the report says so). Opening without a repair prompt is what matters.',
])

// 23: data table under the chart (c:dTable)
const dtTable = [['Region', 'Q1', 'Q2', 'Q3'], ['North', 12000, 15000, 17500], ['South', 9000, 11000, 10500], ['East', 14000, 13500, 16000], ['West', 7000, 9500, 12000]]
const dtCells = cells(dtTable)
for (let ri = 1; ri < dtTable.length; ri++) for (let c = 1; c <= 3; c++) dtCells[ri][c].s = 'money'
const dt = []
{
  const s = createSpec({ id: 'd1', type: 'column', subtype: 'clustered', source: { sheetId: 'dt', range: r(0, 4, 0, 3) } })
  s.title = 'Data table with legend keys, all borders'
  s.dataTable = { show: true, horizontalBorders: true, verticalBorders: true, outline: true, showLegendKeys: true }
  dt.push(s)
}
{
  const s = createSpec({ id: 'd2', type: 'line', subtype: 'markers', source: { sheetId: 'dt', range: r(0, 4, 0, 3) } })
  s.title = 'Data table without legend keys, horizontal borders only'
  s.legend = { show: true, position: 'bottom' }
  s.dataTable = { show: true, horizontalBorders: true, verticalBorders: false, outline: false, showLegendKeys: false }
  dt.push(s)
}
{
  const s = createSpec({ id: 'd3', type: 'bar', subtype: 'stacked', source: { sheetId: 'dt', range: r(0, 4, 0, 3) } })
  s.title = 'Stacked bar with data table: vertical borders and outline'
  s.dataTable = { show: true, horizontalBorders: false, verticalBorders: true, outline: true, showLegendKeys: true }
  dt.push(s)
}
{
  const s = createSpec({ id: 'd4', type: 'combo', subtype: 'default', source: { sheetId: 'dt', range: r(0, 4, 0, 3) } })
  s.title = 'Combo (Q3 line on secondary axis) with data table'
  s.series = { 2: { kind: 'line', secondary: true } }
  s.dataTable = { show: true, horizontalBorders: true, verticalBorders: true, outline: true, showLegendKeys: true }
  dt.push(s)
}
await write('23-chart-data-table.xlsx', {
  sheetOrder: ['dt'],
  styles: { money: { n: { pattern: '$#,##0' } } },
  sheets: { dt: { id: 'dt', name: 'DataTable', cellData: dtCells } },
  resources: [drawings('dt', dt)],
}, [
  'Sheet "DataTable": four charts of Q1-Q3 by region, each with a data table under the plot (Chart Design > Add Chart Element > Data Table; Format Data Table shows the border and legend-key options).',
  '1: Clustered columns; table rows Q1, Q2, Q3 with legend keys, values as $12,000 etc.; horizontal, vertical and outline borders all on; no separate legend.',
  '2: Line with markers; table without legend keys, only horizontal borders; the legend is shown at the bottom.',
  '3: Stacked bar; the table sits under the horizontal value axis with vertical borders and outline, legend keys on, no horizontal borders.',
  '4: Combo: Q1 and Q2 columns, Q3 a line on the secondary axis; table with legend keys and all borders.',
  'Excel must open the file without a repair prompt.',
])

// 24: print settings as the app's Page Setup and Page Layout tab store them (normalised by src/print/model.ts).
const { normalizeSettings } = await server.ssrLoadModule('/src/print/model.ts')
const ledger = [['Date', 'Account', 'Description', 'Debit', 'Credit', 'Balance', 'Reference', 'Notes']]
for (let i = 1; i <= 150; i++) ledger.push([`2026-${String(1 + (i % 12)).padStart(2, '0')}-${String(1 + (i % 28)).padStart(2, '0')}`, `Acct ${1000 + (i % 9)}`, `Entry ${i}`, i % 2 ? i * 12.5 : null, i % 2 ? null : i * 7.25, i * 3.5, `R-${i}`, i % 15 === 0 ? 'Reviewed' : ''])
const ledgerPrint = normalizeSettings({
  orientation: 'landscape',
  paperSize: 9,
  fitToPage: true,
  fitToWidth: 1,
  fitToHeight: 0,
  margins: { left: 0.5, right: 0.5, top: 1, bottom: 0.9, header: 0.4, footer: 0.35 },
  headerFooter: { oddHeader: '&L&BGeneral ledger&R&D', oddFooter: '&LConfidential&CPage &P of &N&R&A', differentFirst: true, firstFooter: '&CCover page' },
  printArea: ['A1:H151'],
  printTitles: { rows: '1:1', columns: 'A:A' },
  gridLines: true,
  horizontalCentered: true,
  pageOrder: 'overThenDown',
  firstPageNumber: 5,
  rowBreaks: [51, 101],
})
const notesPrint = normalizeSettings({ scale: 85, headings: true, colBreaks: [3], margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 } })
await write('24-print-edited.xlsx', {
  sheetOrder: ['ledger', 'notes'],
  sheets: {
    ledger: { id: 'ledger', name: 'Ledger', cellData: cells(ledger) },
    notes: { id: 'notes', name: 'Notes', cellData: cells([['Item', 'Owner', 'Due', 'Status', 'Comment'], ...Array.from({ length: 40 }, (_, i) => [`Task ${i + 1}`, ['Ann', 'Bo', 'Cy'][i % 3], `Week ${1 + (i % 6)}`, i % 4 ? 'Open' : 'Done', 'Follow up'])]) },
  },
  resources: [{ name: 'SHEET_PRINT_SETTINGS_PLUGIN', data: JSON.stringify({ version: 1, sheets: { ledger: ledgerPrint, notes: notesPrint } }) }],
}, [
  'Ledger sheet, File > Print: A4 landscape, "Fit All Columns on One Page" (fit to 1 page wide, automatic tall), margins left/right 0.5", top 1", bottom 0.9", header 0.4", footer 0.35", centred horizontally, gridlines printed.',
  'Page Setup > Header/Footer: header "General ledger" (bold, left) and the date (right); footer "Confidential" / "Page 5 of N" / sheet name; "Different first page" on, first-page footer "Cover page".',
  'Page Setup > Page: first page number 5. Sheet tab: print area $A$1:$H$151, rows to repeat $1:$1, columns to repeat $A:$A, page order "Over, then down".',
  'View > Page Break Preview: manual breaks above rows 52 and 102 (solid lines); Excel ignores them while "Fit to" is on, so they only show once scaling is set back to 100%.',
  'Notes sheet: Letter portrait at 85%, Wide margins (1"/0.5"), row and column headings printed, a manual break between columns C and D (2 pages across).',
  '24-print-edited.pdf is the same workbook printed by this app (File > Export > PDF, entire workbook): compare it with Excel\'s File > Print preview of the .xlsx (page count, breaks, titles, header/footer).',
])

// 25: a Solver model stored as Excel's hidden solver_* names (src/io/xlsx/solver.ts).
{
  const formulaCells = (table) => Object.fromEntries(table.map((row, ri) => [ri, Object.fromEntries(row.flatMap((v, c) => {
    if (v === null || v === undefined) return []
    if (typeof v === 'string' && v.startsWith('=')) return [[c, { f: v }]]
    return [[c, { v, t: typeof v === 'number' ? 2 : 1 }]]
  }))]))
  const used = (r) => `=SUMPRODUCT($B$2:$D$2,B${r}:D${r})`
  const { emptyModel } = await server.ssrLoadModule('/src/analysis/solver/model.ts')
  const model = {
    ...emptyModel(),
    objective: '$F$9',
    goal: 'max',
    variables: '$B$2:$D$2',
    constraints: [{ left: '$F$3:$F$7', relation: '<=', right: '$E$3:$E$7' }, { left: '$B$2:$D$2', relation: 'int', right: '' }],
    method: 'simplex',
  }
  await write('25-solver-model.xlsx', {
    sheetOrder: ['mix'],
    sheets: {
      mix: {
        id: 'mix',
        name: 'Product Mix',
        cellData: formulaCells([
          [null, 'TV set', 'Stereo', 'Speaker', 'Inventory', 'Number Used'],
          ['Number to Build', 100, 100, 100],
          ['Chassis', 1, 1, 0, 450, used(3)],
          ['Picture Tube', 1, 0, 0, 250, used(4)],
          ['Speaker Cone', 2, 2, 1, 800, used(5)],
          ['Power Supply', 1, 1, 0, 450, used(6)],
          ['Electronics', 2, 1, 1, 600, used(7)],
          ['Profit per Unit', 75, 50, 35],
          ['Total Profit', null, null, null, null, '=SUMPRODUCT(B2:D2,B8:D8)'],
        ]),
      },
    },
    resources: [{ name: 'SHEET_SOLVER_PLUGIN', data: JSON.stringify({ version: 1, models: { mix: model } }) }],
  }, [
    'Product Mix sheet: F9 shows 16,000 (profit at 100 of each).',
    'Data > Solver (enable the Solver Add-in first): the dialog opens with Set Objective $F$9, Max, By Changing Variable Cells $B$2:$D$2, constraints $B$2:$D$2 = integer and $F$3:$F$7 <= $E$3:$E$7, non-negative ticked, method Simplex LP.',
    'Solve: Solver finds 200, 200, 0 and F9 = 25,000 (this app gives the same).',
    'Formulas > Name Manager shows no solver_ names (they are hidden), and Excel must open the file without a repair prompt.',
  ])
}

// 28-29: shapes, form controls and linked pictures (src/objects, src/io/xlsx/shapes.ts and controls.ts).
{
  const objects = await server.ssrLoadModule('/src/objects/model.ts')
  const place = (sheetId, entries) => {
    const d = {}
    const o = []
    for (const [id, spec, left, top, width, height, extra = {}] of entries) {
      d[id] = { subUnitId: sheetId, drawingId: id, drawingType: 8, componentKey: 'sheet-object', allowTransform: true, data: { object: spec }, transform: { left, top, width, height, angle: 0 }, anchorType: spec.type === 'control' ? '0' : '1', ...extra }
      o.push(id)
    }
    return { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ [sheetId]: { data: d, order: o } }) }
  }
  const shape = (kind, name, patch = {}) => ({ ...objects.createShape(kind, name), ...patch })
  const withText = (kind, name, value, patch = {}) => shape(kind, name, { text: { ...objects.createShape(kind, name).text, text: value }, ...patch })
  const control = (kind, name, patch = {}) => ({ ...objects.createControl(kind, name), ...patch })
  const col = (c) => 46 + c * 64
  const row = (r) => 20 + r * 20
  const controlCells = cells([
    ['Fruit', null, null, null, null, null, null, 'Linked cells'],
    ['Apple'],
    ['Pear', null, null, null, null, null, null, 2],
    ['Plum', null, null, null, null, null, null, 30, 3],
    [null, null, null, null, null, null, null, 1],
  ])
  controlCells[1][7] = { v: 1, t: 3 } // TRUE
  await write('28-shapes-controls.xlsx', {
    sheetOrder: ['ob'],
    sheets: {
      ob: {
        id: 'ob',
        name: 'Objects',
        defaultColumnWidth: 64,
        defaultRowHeight: 20,
        cellData: controlCells,
      },
    },
    resources: [place('ob', [
      ['rr', withText('roundRect', 'Rounded Rectangle 1', 'Rounded, shadow', { shadow: true }), col(2), row(1), 150, 70],
      ['el', withText('ellipse', 'Oval 1', 'Oval', { fill: '#70ad47', line: '#507e32' }), col(5), row(1), 110, 70],
      ['tri', shape('triangle', 'Triangle 1', { fill: '#ffc000', line: '#bc8c00' }), col(2), row(6), 80, 70],
      ['ra', withText('rightArrow', 'Right Arrow 1', 'Go'), col(4), row(6), 110, 50],
      ['st', shape('star5', 'Star 1', { fill: '#ed7d31', line: '#ae5a21' }), col(6), row(6), 70, 70, { transform: { left: col(6), top: row(6), width: 70, height: 70, angle: 20 } }],
      ['co', withText('callout', 'Callout 1', 'A callout'), col(8), row(1), 120, 50],
      ['tb', withText('textbox', 'TextBox 1', 'A text box with two lines\nof text'), col(8), row(6), 170, 50],
      ['ln', shape('line', 'Straight Connector 1', { lineWidth: 1.5, dash: 'dash' }), col(2), row(11), 150, 30],
      ['ar', shape('arrow', 'Straight Arrow Connector 1', { lineWidth: 2 }), col(5), row(11), 150, 40],
      ['eb', shape('elbow', 'Elbow Connector 1', { lineWidth: 1.5 }), col(8), row(11), 130, 50],
      ['cb', control('checkbox', 'Check Box 1', { label: 'Show totals', linkedCell: '$H$2', checked: 'checked' }), col(0), row(15), 110, 20],
      ['dd', control('dropdown', 'Drop Down 1', { inputRange: '$A$2:$A$4', linkedCell: '$H$3', value: 2 }), col(0), row(17), 120, 20],
      ['sb', control('scrollbar', 'Scroll Bar 1', { linkedCell: '$H$4', min: 0, max: 100, step: 1, page: 10, value: 30, horizontal: true }), col(0), row(19), 160, 18],
      ['gb', control('groupbox', 'Group Box 1', { label: 'Size' }), col(4), row(15), 150, 90],
      ['o1', control('option', 'Option Button 1', { label: 'Small', linkedCell: '$H$5' }), col(4) + 10, row(16), 110, 20],
      ['o2', control('option', 'Option Button 2', { label: 'Large' }), col(4) + 10, row(18), 110, 20],
      ['bt', control('button', 'Button 1', { label: 'Run', macro: 'Recalculate' }), col(7), row(15), 90, 30],
      ['sp', control('spinner', 'Spinner 1', { linkedCell: '$I$4', min: 0, max: 10, value: 3 }), col(7), row(18), 20, 34],
    ])],
  }, [
    'Opens without a repair prompt. Shapes on the Objects sheet: a blue rounded rectangle with a shadow and the text "Rounded, shadow"; a green oval "Oval"; a yellow triangle; a blue right arrow "Go"; an orange star turned 20 degrees; a blue rectangular callout "A callout" with its tail pointing down-left; a text box with two lines of black text.',
    'Row 12: a dashed blue line, a blue arrow (arrow head at the bottom-right end) and an elbow connector with an arrow head.',
    'Click a shape: Format > Shape Fill/Outline show the same colours; the line weights are 1.5, 2 and 1.5 pt.',
    'Form controls (Developer tab, right-click > Format Control > Control): Check Box "Show totals" ticked, cell link $H$2 (H2 TRUE); Combo box with input range $A$2:$A$4, cell link $H$3, showing "Pear"; horizontal Scroll Bar 0-100, step 1, page 10, cell link $H$4 at 30; Spin button 0-10 linked to $I$4.',
    'Group box "Size" around two option buttons "Small" and "Large", both with cell link $H$5; "Small" is selected (H5 = 1). Clicking "Large" puts 2 in H5.',
    'Button "Run": right-click > Assign Macro shows "Recalculate" (Excel cannot find it; that is expected).',
    'Clicking the check box toggles H2 between TRUE and FALSE; moving the scroll bar changes H4.',
  ])

  await write('29-linked-picture.xlsx', {
    sheetOrder: ['src', 'pic'],
    sheets: {
      src: {
        id: 'src',
        name: 'Source',
        defaultColumnWidth: 64,
        defaultRowHeight: 20,
        cellData: cells([['Region', 'Sales'], ['North', 120], ['South', 95], ['East', 140]]),
      },
      pic: { id: 'pic', name: 'Report', defaultColumnWidth: 64, defaultRowHeight: 20, cellData: cells([['Linked picture of Source!A1:B4 (below) and of C1:D2 on this sheet (right)'], [], [], [], [], [], [], [], [], [], ['x', 'y']]) },
    },
    resources: [{
      name: 'SHEET_DRAWING_PLUGIN',
      data: JSON.stringify({
        pic: {
          data: {
            lp1: { subUnitId: 'pic', drawingId: 'lp1', drawingType: 8, componentKey: 'sheet-object', data: { object: objects.createPicture('=Source!$A$1:$B$4', 'Picture 1') }, transform: { left: 46 + 64, top: 20 + 40, width: 128, height: 80, angle: 0 }, anchorType: '1' },
            lp2: { subUnitId: 'pic', drawingId: 'lp2', drawingType: 8, componentKey: 'sheet-object', data: { object: { ...objects.createPicture('=Report!$A$11:$B$11', 'Picture 2'), border: '#000000' } }, transform: { left: 46 + 5 * 64, top: 20 + 40, width: 128, height: 20, angle: 0 }, anchorType: '1' },
          },
          order: ['lp1', 'lp2'],
        },
      }),
    }],
  }, [
    'Opens without a repair prompt. Report sheet: a linked picture at B3:C6. Click it: the formula bar shows =Source!$A$1:$B$4 and the picture shows the Region/Sales table (it may be blank until Excel redraws it; the file stores a 1x1 placeholder image).',
    'Change Source!B2 to 999: the picture updates.',
    'A second linked picture with a black border at G3 shows A11:B11 of the same sheet ("x", "y"); its formula is =$A$11:$B$11.',
    'If Excel shows plain white pictures that never update, the camera link (a14:cameraTool with spid="0") is not honoured: report it; the app then needs to write the legacy VML picture too.',
  ])
}

// 30: a macro-enabled workbook (src/scripts, src/io/xlsx/scripts.ts). The VBA project is built by
// src/scripts/vba/project.ts (compound file + MS-OVBA compression, source only, no p-code), so this
// also checks that Excel accepts a project this app writes from scratch.
{
  const objects = await server.ssrLoadModule('/src/objects/model.ts')
  const { buildVbaProject } = await server.ssrLoadModule('/src/scripts/vba/project.ts')
  const vba = buildVbaProject([
    { name: 'ThisWorkbook', kind: 'workbook', code: '' },
    { name: 'Sheet1', kind: 'sheet', code: '' },
    { name: 'Module1', kind: 'standard', code: 'Sub Hello(): MsgBox "Hi": End Sub' },
  ])
  const button = { ...objects.createControl('button', 'Button 1'), label: 'Say hello', macro: '[0]!Hello' }
  const workbook = complete({
    sheetOrder: ['mac'],
    sheets: { mac: { id: 'mac', name: 'Sheet1', defaultColumnWidth: 64, defaultRowHeight: 20, cellData: cells([['Click the button (enable macros first)'], [], [], [], ['Also saved: one app script, kept in a custom XML part']]) } },
    resources: [
      { name: 'SHEET_XLSX_EXTRAS_PLUGIN', data: JSON.stringify({ version: 1, sheets: { mac: { codeName: 'Sheet1' } }, workbook: { vbaProject: Buffer.from(vba).toString('base64'), workbookPr: { codeName: 'ThisWorkbook' } } }) },
      { name: 'SHEET_SCRIPTS_PLUGIN', data: JSON.stringify({ version: 1, scripts: [{ id: 'script-1', name: 'AppScript', language: 'javascript', source: "await workbook.getActiveWorksheet().getRange('A1').setValue('from the app')" }] }) },
      { name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ mac: { data: { bt: { subUnitId: 'mac', drawingId: 'bt', drawingType: 8, componentKey: 'sheet-object', allowTransform: true, data: { object: button }, transform: { left: 46 + 64, top: 20 + 20, width: 110, height: 30, angle: 0 }, anchorType: '0' } }, order: ['bt'] } }) },
    ],
  })
  const report = new io.FileReport()
  const bytes = await io.encodeFile('xlsm', workbook, { report })
  writeFileSync(join(out, '30-macro-workbook.xlsm'), bytes)
  const notes = report.items.filter((item) => item.severity !== 'info').map((item) => `    report: ${item.part}: ${item.message}`)
  checklist.push(`30-macro-workbook.xlsm\n${[
    'Opens in Excel 16 without a repair prompt (Excel shows the macro security bar: Enable Content / Enable Macros).',
    'Tools > Macro > Macros lists "Hello" (shown as Module1.Hello or Hello). Running it shows a message box "Hi".',
    'Tools > Macro > Visual Basic Editor: the project tree shows VBAProject with ThisWorkbook, Sheet1 (Microsoft Excel Objects) and Module1 (Modules); Module1 holds Sub Hello(): MsgBox "Hi": End Sub.',
    'Sheet1 has a button "Say hello"; right-click > Assign Macro shows Hello; clicking it (with macros enabled) shows "Hi".',
    'Save in Excel as .xlsm, then open that file in this app: Developer > Scripts lists AppScript (the custom XML part survived) and VBA (read-only) shows Module1 with the same code.',
    'If Excel says the VBA project is corrupt or drops it, the hand-built vbaProject.bin is the cause (passthrough of a real one is covered by tests/scripts/xlsm.test.ts): report it.',
  ].map((line) => `  - ${line}`).join('\n')}${notes.length ? `\n${notes.join('\n')}` : ''}\n`)
  console.log(`30-macro-workbook.xlsm: ${bytes.length} bytes`)
}

// Workbook management (src/workbook): a theme chosen in the app, named cell styles, a sheet protected
// in the app with the password "test" (stored only as Excel's SHA-512 hash), and a custom view.
{
  const { THEMES } = await server.ssrLoadModule('/src/workbook/themes/catalog.ts')
  const { builtinStyles } = await server.ssrLoadModule('/src/workbook/styles/catalog.ts')
  const { hashPassword, hashAttributes } = await server.ssrLoadModule('/src/workbook/protection/hash.ts')
  const theme = THEMES.find((t) => t.id === 'green')
  const named = Object.fromEntries(builtinStyles(theme.palette, theme.majorFont).map((s) => [s.name, s.style]))
  const mine = { bl: 1, it: 1, cl: { rgb: '#7030A0' }, bg: { rgb: '#FFF2CC' }, bd: { b: { s: 8, cl: { rgb: '#7030A0' } } } }
  const label = (v, s) => ({ v, t: 1, ...(s ? { s } : {}) })
  const number = (v, s) => ({ v, t: 2, ...(s ? { s } : {}) })
  const hash = await hashPassword('test')
  await write('26-cell-styles-theme.xlsx', {
    sheetOrder: ['styles', 'locked'],
    sheets: {
      styles: {
        id: 'styles',
        name: 'Styles',
        columnData: { 0: { w: 140 }, 1: { w: 120 } },
        cellData: {
          0: { 0: label('Styles and theme', named.Title) },
          2: { 0: label('Good', named.Good), 1: label('Bad', named.Bad) },
          3: { 0: label('Neutral', named.Neutral), 1: label('Input', named.Input) },
          4: { 0: label('Accent1', named.Accent1), 1: label('40% - Accent2', named['40% - Accent2']) },
          5: { 0: label('Heading 1', named['Heading 1']), 1: label('Total', named.Total) },
          6: { 0: label('My Style', mine), 1: number(1234.5, named.Currency) },
        },
      },
      locked: {
        id: 'locked',
        name: 'Locked',
        cellData: {
          0: { 0: label('Locked'), 1: label('Unlocked (edit me)'), 2: label('Allow-edit range D1:D3') },
          1: { 0: number(10), 1: number(20) },
        },
      },
    },
    resources: [
      { name: 'SHEET_WORKBOOK_THEME_PLUGIN', data: JSON.stringify({ version: 1, theme }) },
      { name: 'SHEET_CELL_STYLES_PLUGIN', data: JSON.stringify({ version: 1, custom: [{ name: 'My Style', style: mine, includes: { number: false, alignment: false, font: true, border: true, fill: true } }], used: ['Title', 'Good', 'Bad', 'Neutral', 'Input', 'Accent1', '40% - Accent2', 'Heading 1', 'Total', 'Currency'] }) },
      { name: 'SHEET_EXCEL_PROTECTION_PLUGIN', data: JSON.stringify({ version: 1, sheets: { locked: { attrs: { sheet: '1', objects: '1', scenarios: '1', formatColumns: '0', ...hashAttributes(hash) }, unlocked: ['B1:B2'], hiddenFormulas: [], ranges: [{ name: 'Notes', sqref: 'D1:D3' }] } }, workbook: null }) },
      { name: 'SHEET_CUSTOM_VIEWS_PLUGIN', data: JSON.stringify({ version: 1, views: [{ guid: '{6F1C2B3A-4D5E-4F60-8172-93A4B5C6D7E8}', name: 'Zoomed styles', activeSheetId: 'styles', sheets: { styles: { zoom: 1.5, topLeft: { row: 2, column: 0 }, selection: [{ startRow: 6, endRow: 6, startColumn: 0, endColumn: 1 }], activeCell: { row: 6, column: 0 }, frozen: { rows: 1, columns: 0, startRow: 1, startColumn: 0 } }, locked: {} } }] }) },
    ],
  }, [
    'Must open without a repair prompt. Page Layout > Themes shows the "Green" theme selected; Page Layout > Colors shows the Green colour set (accent 1 #549E39) and Fonts show Calibri Light / Calibri.',
    'Styles sheet: Home > Cell Styles shows a Custom section with "My Style" (bold italic purple on light yellow, medium purple bottom border). Clicking A3 highlights "Good" in the gallery, B3 "Bad", A4 "Neutral", B4 "Input", A5 "Accent1" (green fill, white text), B5 "40% - Accent2", A6 "Heading 1", B6 "Total", A7 "My Style", B7 "Currency" ($1,234.50).',
    'Changing Page Layout > Themes to "Office" re-colours A5/B5/A6 (they use theme colours in Excel too).',
    'Locked sheet is protected: typing in A1 or A2 is refused; B1:B2 can be edited; D1:D3 is an allow-edit range ("Notes", Review > Allow Edit Ranges); formatting columns is allowed. Review > Unprotect Sheet asks for a password: "test" works, anything else does not.',
    'View > Custom Views lists "Zoomed styles"; Show: the Styles sheet at 150%, row 1 frozen, scrolled to row 3, A7:B7 selected.',
  ])
}

// The PDF this app prints for the same workbook, through the real engine headless (the same code
// path as Export PDF, minus charts and pictures, which need a browser).
{
  const { createHeadlessEngine } = await server.ssrLoadModule('/tests/parity/engine.ts')
  // The engine first: the print source reaches modules that extend the UI facade, which a headless engine lacks.
  const engine = createHeadlessEngine({ workbook: { id: 'blank', sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S' } } } })
  const { PrintStore } = await server.ssrLoadModule('/src/print/store.ts')
  const { sheetSource } = await server.ssrLoadModule('/src/print/source.ts')
  const { paginate } = await server.ssrLoadModule('/src/print/paginate.ts')
  const { layoutPage, metricsCache } = await server.ssrLoadModule('/src/print/layout.ts')
  const { writePdf } = await server.ssrLoadModule('/src/print/pdf.ts')
  const injector = engine.univerAPI._injector
  const store = new PrintStore(injector)
  const data = await io.decodeFile('24-print-edited.xlsx', new Uint8Array(readFileSync(join(out, '24-print-edited.xlsx'))))
  const fWorkbook = engine.univerAPI.createWorkbook({ ...data, id: 'print-check', name: '24-print-edited' })
  const workbook = fWorkbook.getWorkbook()
  const sheets = workbook.getSheets().map((worksheet) => {
    const settings = store.settings('print-check', worksheet.getSheetId())
    const source = sheetSource(injector, workbook, worksheet, { drawings: false })
    return { worksheet, settings, source, pagination: paginate(source, settings) }
  })
  const total = sheets.reduce((n, sheet) => n + sheet.pagination.pages.length, 0)
  const layouts = sheets.flatMap((sheet) => {
    const cache = metricsCache(sheet.source)
    return sheet.pagination.pages.map((page, i) => layoutPage(sheet.source, sheet.settings, page, {
      hf: { page: page.number, pages: total, date: new Date(), file: '24-print-edited', sheet: sheet.worksheet.getName() }, pageOfSheet: i,
    }, cache))
  })
  writeFileSync(join(out, '24-print-edited.pdf'), await writePdf(layouts, { title: '24-print-edited' }))
  console.log(`24-print-edited.pdf: ${layouts.length} pages`)
  engine.dispose()
}

// 31/32: references to other workbooks (src/links, src/io/xlsx/links.ts). 31 refers to 32 by its file
// name (same folder) and carries Excel's external link part with cached values that are deliberately
// different from 32's current values, so updating the link visibly changes them.
{
  const f = (formula, v) => ({ f: formula, v, t: 2 })
  await write('32-linked-source.xlsx', {
    sheetOrder: ['p', 'l'],
    sheets: {
      p: { id: 'p', name: 'Prices', cellData: cells([['Item', 'Price'], ['Apples', 12], ['Pears', 7.5], ['Rate', 0.2]]) },
      l: { id: 'l', name: 'Price list', cellData: cells([[100], [200], [300]]) },
    },
    resources: [{ name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify({ n1: { id: 'n1', name: 'Rate', formulaOrRefString: 'Prices!$B$4', localSheetId: 'AllDefaultWorkbook' } }) }],
  }, [
    'The source of 31-external-links.xlsx; keep both files in the same folder. Prices!B2 = 12, B3 = 7.5, B4 = 0.2 (named Rate); "Price list"!A1:A3 = 100, 200, 300.',
  ])
  const links = { version: 1, books: [{ id: 'link-1', file: '32-linked-source.xlsx', target: '32-linked-source.xlsx', status: 'cached', sheets: [
    { name: 'Prices', cells: { B2: 10, B3: 5, B4: 0.1 } },
    { name: 'Price list', cells: { A1: 1, A2: 2, A3: 3 } },
  ], names: [{ name: 'Rate', refersTo: '=Prices!$B$4' }] }] }
  await write('31-external-links.xlsx', {
    sheetOrder: ['m'],
    sheets: {
      m: {
        id: 'm',
        name: 'Model',
        columnData: { 0: { w: 200 } },
        cellData: {
          0: { 0: { v: 'Apples price', t: 1 }, 1: f('=[32-linked-source.xlsx]Prices!$B$2', 10) },
          1: { 0: { v: 'Pears x 2', t: 1 }, 1: f('=[32-linked-source.xlsx]Prices!B3*2', 10) },
          2: { 0: { v: 'Sum of price list', t: 1 }, 1: f("=SUM('[32-linked-source.xlsx]Price list'!A1:A3)", 6) },
          3: { 0: { v: 'Rate (name in the other book)', t: 1 }, 1: f('=[32-linked-source.xlsx]!Rate', 0.1) },
        },
      },
    },
    resources: [{ name: 'SHEET_LINKS_PLUGIN', data: JSON.stringify(links) }],
  }, [
    'Opens without a repair prompt; Excel shows the security bar about links ("Enable Content" / update links). Before updating: B1 = 10, B2 = 10, B3 = 6, B4 = 0.1 (the cached values written by the app).',
    'Data > Edit Links lists 32-linked-source.xlsx (type Worksheet, update Automatic); Status shows Unknown or OK.',
    "B1's formula reads ='[folder]\\[32-linked-source.xlsx]Prices'!$B$2 (Excel adds the folder while the source is closed); B3 is =SUM('...[32-linked-source.xlsx]Price list'!A1:A3); B4 refers to the name Rate in the other book.",
    'Edit Links > Update Values (or open 32-linked-source.xlsx): B1 = 12, B2 = 15, B3 = 600, B4 = 0.2.',
    'Save in Excel and open the saved file in this app: Data > Edit Links shows the link with Excel\'s new cached values.',
  ])
}

// 33: the difference report of Review > Compare Workbooks (src/compare/report.ts), as an .xlsx.
{
  const { compareWorkbooks } = await server.ssrLoadModule('/src/compare/compare.ts')
  const { reportWorkbook } = await server.ssrLoadModule('/src/compare/report.ts')
  const before = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Budget', cellData: cells([['Item', 'Q1', 'Q2'], ['Rent', 1000, 1000], ['Power', 200, 210], ['Total', 1200, 1210]]) } } }
  const after = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'Budget', cellData: cells([['Item', 'Q1', 'Q2'], ['Rent', 1000, 1000], ['Water', 50, 55], ['Power', 200, 250], ['Total', 1250, 1305]]) } } }
  const result = compareWorkbooks(before, after)
  await write('33-compare-report.xlsx', reportWorkbook(result, { before: 'budget-v1.xlsx', after: 'budget-v2.xlsx' }), [
    'Opens without a repair prompt. Two sheets: Summary (counts per sheet: Budget, 4 differences: 1 row inserted, 3 values) and Differences (header row frozen and bold on a light blue fill).',
    'Differences lists: Budget 3:3 Row inserted "Water | 50 | 55"; C4 Value 210 -> 250 (was at C3); B5 and C5 Value (the totals).',
  ])
}

// 34: table slicers (src/io/xlsx/slicers.ts): the sales dashboard template with Region set to East.
{
  const { salesDashboard } = await server.ssrLoadModule('/src/dashboard/templates.ts')
  const book = salesDashboard()
  const drawingsResource = JSON.parse(book.resources.find((item) => item.name === 'SHEET_DRAWING_PLUGIN').data)
  drawingsResource['sales-dashboard'].data['sales-slicer-region'].data.slicer.selected = ['East']
  book.resources = book.resources.map((item) => (item.name === 'SHEET_DRAWING_PLUGIN' ? { ...item, data: JSON.stringify(drawingsResource) } : item))
  await write('34-table-slicers.xlsx', book, [
    'Opens without a repair prompt. The Dashboard sheet shows two slicers to the right of the charts: Region (blue, two columns, East selected) and Product (green, nothing selected).',
    'Selecting a slicer shows the Slicer ribbon tab; Report Connections lists the table Sales on the Data sheet.',
    'On the Data sheet the table Sales shows only the East rows (12 of 48), with the filter icon on Region.',
    'Clicking West in the Region slicer filters the table to the West rows; Ctrl-click (or the multi-select button) adds East; the clear-filter button shows all 48 rows. The KPI cells and the two charts on Dashboard follow (they sum the rows the table shows).',
    'Formulas > Name Manager lists Slicer_Region and Slicer_Product.',
  ])
}

// 35: horizontal bar chart category order (charts-export.ts): app order is first category on top,
// written as Excel's "Categories in reverse order" with the value axis crossing at the maximum category.
{
  const { tornadoReport } = await server.ssrLoadModule('/src/risk/reports.ts')
  const { reportChartSpec } = await server.ssrLoadModule('/src/risk/charts.ts')
  const chartEntry = (sheetId, spec, left, top) => ({ subUnitId: sheetId, drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', allowTransform: true, data: { spec }, transform: { left, top, width: 420, height: 280 } })
  const barRows = [['Item', 'Value'], ['A', 10], ['B', 20], ['C', 30], ['D', 40], ['E', 50]]
  const barCells = {}
  barRows.forEach((line, r) => { barCells[r] = Object.fromEntries(line.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })
  const bar = { ...createSpec({ id: 'bar-order', type: 'bar', subtype: 'clustered', source: { sheetId: 'bars', range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 } } }), title: 'A to E, top to bottom' }
  const report = tornadoReport({
    outputLabel: 'NPV',
    base: 100,
    rows: [
      { label: 'Growth', base: 0.05, low: 0.03, high: 0.07, outputLow: 80, outputHigh: 130, swing: 50 },
      { label: 'Margin', base: 0.2, low: 0.18, high: 0.22, outputLow: 95, outputHigh: 115, swing: 20 },
      { label: 'Discount rate', base: 0.08, low: 0.07, high: 0.09, outputLow: 108, outputHigh: 93, swing: 15 },
      { label: 'Tax', base: 0.25, low: 0.2, high: 0.3, outputLow: 104, outputHigh: 98, swing: 6 },
    ],
  })
  const tornadoCells = {}
  for (const [r, line] of report.grid.cells) {
    for (const [c, cell] of line) {
      if (typeof cell.value === 'number' || typeof cell.value === 'string') (tornadoCells[r] ??= {})[c] = { v: cell.value, t: typeof cell.value === 'number' ? 2 : 1 }
    }
  }
  const tornadoChart = report.charts.find((chart) => chart.type === 'bar')
  const tornado = reportChartSpec(tornadoChart, 'tornado', 'tornado-chart')
  await write('35-bar-order-tornado.xlsx', {
    sheetOrder: ['bars', 'tornado'],
    sheets: {
      bars: { id: 'bars', name: 'Bars', cellData: barCells },
      tornado: { id: 'tornado', name: 'Tornado', cellData: tornadoCells, columnData: { 0: { w: 140 } } },
    },
    resources: [{
      name: 'SHEET_DRAWING_PLUGIN',
      data: JSON.stringify({
        bars: { data: { [bar.id]: chartEntry('bars', bar, 220, 20) }, order: [bar.id] },
        tornado: { data: { [tornado.id]: chartEntry('tornado', tornado, 900, 20) }, order: [tornado.id] },
      }),
    }],
  }, [
    'Opens without a repair prompt.',
    'Bars: the horizontal bar chart lists A at the top and E at the bottom (A shortest, E longest), the same order as the cells and as the app draws it; the value axis (0 to 50) is along the bottom.',
    'Bars: Format Axis on the vertical (category) axis shows "Categories in reverse order" ticked and "Horizontal axis crosses: At maximum category".',
    'Tornado: the chart lists Growth (widest bar) at the top, then Margin, Discount rate, Tax (narrowest) at the bottom; the two series overlap so each input is one bar running left and right of the base.',
    'Tornado: the value axis is along the bottom.',
  ])
}

// 36-37: pivot tables (src/io/xlsx/pivots.ts) with a calculated field and a calculated item. The cache is
// refreshOnLoad, so Excel builds the table from the Data sheet when the file opens.
{
  const dataRows = [['Region', 'Product', 'Units', 'Revenue', 'Cost'], ['North', 'A', 2, 100, 60], ['North', 'B', 1, 50, 20], ['South', 'A', 3, 120, 70], ['East', 'A', 1, 40, 45]]
  const dataCells = {}
  dataRows.forEach((line, r) => { dataCells[r] = Object.fromEntries(line.map((v, c) => [c, { v, t: typeof v === 'number' ? 2 : 1 }])) })
  const pivotBook = (pivot) => ({
    sheetOrder: ['data', 'report'],
    sheets: {
      data: { id: 'data', name: 'Data', cellData: dataCells },
      report: { id: 'report', name: 'Report', cellData: { 0: { 0: { v: 'Pivot table below (Excel fills it when the file opens)', t: 1 } } } },
    },
    resources: [{ name: 'SHEET_DATA_PLUGIN', data: JSON.stringify({ version: 3, tables: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: [] }, dataSheets: [], pivots: [pivot] }) }],
  })
  const base = {
    source: { kind: 'range', sheetId: 'data', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 } },
    columns: [],
    filters: [],
    options: { layout: 'compact', repeatLabels: false, totalRow: true, totalColumn: true, emptyText: '' },
    anchor: { sheetId: 'report', row: 2, column: 0 },
    chartArea: null,
    chartIds: [],
  }
  await write('36-pivot-calculated-field.xlsx', pivotBook({
    ...base,
    id: 'pivot-margin',
    name: 'Margins',
    rows: [{ column: 'Region', subtotal: true }],
    values: [
      { column: 'Revenue', aggregate: 'sum', showAs: 'none' },
      { column: 'Margin', aggregate: 'sum', showAs: 'none', calculated: true },
      { column: 'Per unit', aggregate: 'sum', showAs: 'none', calculated: true },
    ],
    footprint: { rows: 5, columns: 4 },
    calculatedFields: [{ name: 'Margin', formula: '=Revenue - Cost' }, { name: 'Per unit', formula: '=IF(Units>0, Revenue/Units, 0)' }],
  }), [
    'Opens without a repair prompt. The Report sheet shows the PivotTable "Margins" from A3 (Excel refreshes it on open; if it asks to replace cell contents, say OK).',
    'Rows East, North, South, Grand Total. Sum of Revenue 40, 150, 120, 310. Sum of Margin -5, 70, 50, 115. Sum of Per unit 40, 50, 40, 44.29 (310 / 7 units, computed on the sums, not the sum of the rows).',
    'PivotTable Analyze > Fields, Items & Sets > Calculated Field: the Name list has Margin (= Revenue - Cost) and Per unit (= IF(Units>0, Revenue/Units, 0)).',
    'The PivotTable Fields pane lists Margin and Per unit under the source fields; Refresh keeps the same numbers.',
  ])
  await write('37-pivot-calculated-item.xlsx', pivotBook({
    ...base,
    id: 'pivot-items',
    name: 'Regions',
    rows: [{ column: 'Region', subtotal: true }],
    columns: [{ column: 'Product', subtotal: true }],
    values: [{ column: 'Revenue', aggregate: 'sum', showAs: 'none' }],
    footprint: { rows: 7, columns: 4 },
    calculatedItems: [{ field: 'Region', name: 'N+S', formula: '=North + South' }],
  }), [
    'Opens without a repair prompt. The Report sheet shows the PivotTable "Regions" from A3: Region down, Product (A, B) across, Sum of Revenue.',
    'Rows East, North, South, then the calculated item N+S: A = 40, 100, 120, 220; B = (blank), 50, (blank), 50.',
    'The Grand Total row counts N+S too (as Excel always does): A 480, B 100, total 580.',
    'Click a Region label, then PivotTable Analyze > Fields, Items & Sets > Calculated Item: the Name list has N+S with formula = North + South.',
  ])
}


// 38-41: Excel file fidelity (Phase 5 wave C): encrypted export, outline groups, what-if, sparkline extras.
const resourceList = (resources) => Object.entries(resources).map(([name, value]) => ({ name, data: JSON.stringify(value) }))
const cellsOf = (rows) => {
  const out = {}
  rows.forEach((line, r) => {
    if (!line) return
    out[r] = {}
    line.forEach((value, c) => {
      if (value === null || value === undefined) return
      if (typeof value === 'string' && value.startsWith('=')) out[r][c] = { f: value.split('|')[0], v: Number(value.split('|')[1] ?? 0), t: 2 }
      else out[r][c] = { v: value, t: typeof value === 'number' ? 2 : 1 }
    })
  })
  return out
}

// The test password for 38 (type it into Excel yourself; it is also in tests/io/xlsx-encryption.test.ts).
const CHECK_PASSWORD = 'Check-Pass-2026'
await write('38-encrypted-password.xlsx', {
  sheetOrder: ['s'],
  sheets: { s: { id: 's', name: 'Budget', cellData: cellsOf([['Item', 'Cost'], ['Rent', 1200], ['Food', 450], ['Total', '=SUM(B2:B3)|1650']]) } },
}, [
  `Excel asks for a password before opening (File > Info shows "A password is required to open this workbook"). Type the test password: ${CHECK_PASSWORD}`,
  'A wrong password is refused ("The password you supplied is not correct").',
  'With the right one it opens without a repair prompt: Budget!B4 = SUM(B2:B3) = 1650.',
  'File > Info > Protect Workbook > Encrypt with Password shows the password is set (masked); removing it and saving gives a plain file.',
], { password: CHECK_PASSWORD })

{
  const rows = [['Region / Month', 'Jan', 'Feb', 'Mar', 'Q1'], ['North', 10, 20, 30, '=SUM(B2:D2)|60'], ['  Leeds', 4, 8, 12, '=SUM(B3:D3)|24'], ['  York', 6, 12, 18, '=SUM(B4:D4)|36'], ['South', 5, 5, 5, '=SUM(B5:D5)|15'], ['  Bath', 2, 2, 2, '=SUM(B6:D6)|6'], ['  Kent', 3, 3, 3, '=SUM(B7:D7)|9'], ['Total', '=B2+B5|15', '=C2+C5|25', '=D2+D5|35', '=E2+E5|75']]
  await write('39-outline-groups.xlsx', {
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Outline', cellData: cellsOf(rows), rowData: { 5: { hd: 1 }, 6: { hd: 1 } }, columnData: { 1: { hd: 1 }, 2: { hd: 1 }, 3: { hd: 1 } } } },
    resources: resourceList({
      SHEET_DATA_TOOLS_PLUGIN: {
        sheets: { s: { outline: {
          // Rows 3-4 and 6-7 are level 1 under their region (summary ABOVE); South's group (6-7) is collapsed.
          rows: { levels: [[2, 3, 1], [5, 6, 1]], collapsed: [[1, 5]], hidden: [[5, 6, 1]], summaryAfter: false },
          // Columns B-D grouped under Q1 (summary to the RIGHT), collapsed.
          columns: { levels: [[1, 3, 1]], collapsed: [[1, 1]], hidden: [[1, 3, 1]], summaryAfter: true },
        } } },
        customLists: [],
      },
    }),
  }, [
    'Opens without a repair prompt. Outline symbols show at the left (levels 1-2) and above the columns (levels 1-2).',
    'Rows: the "-" for North sits on row 2 (summary rows ABOVE their detail): Leeds and York show. South (row 5) shows "+": Bath and Kent (rows 6-7) are hidden; click "+" to show them.',
    'Columns: B-D (Jan-Mar) are hidden with a "+" above column E (Q1, summary to the RIGHT); clicking it shows them.',
    'Data > Outline > dialog launcher: "Summary rows below detail" is OFF, "Summary columns to right of detail" is ON.',
  ])
}

{
  // Model: B1 price, B2 quantity, B3 revenue = B1*B2. Cached values are what Excel would compute.
  const rows = [['Price', 10], ['Quantity', 100], ['Revenue', '=B1*B2|1000'], null, ['Qty', '=B3|1000', null, '=B3|1000', 8, 10, 12]]
  const qty = [50, 100, 150, 200]
  qty.forEach((q, i) => { rows[5 + i] = [q, q * 10, null, q, q * 8, q * 10, q * 12] })
  const ref = (row, column) => ({ sheetId: 's', row, column })
  await write('40-data-table-scenarios.xlsx', {
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Model', cellData: cellsOf(rows) } },
    resources: resourceList({
      SHEET_WHATIF_PLUGIN: {
        version: 1,
        tables: { s: [
          { id: 'dt-1', range: { startRow: 4, endRow: 8, startColumn: 0, endColumn: 1 }, columnInput: ref(1, 1) },
          { id: 'dt-2', range: { startRow: 4, endRow: 8, startColumn: 3, endColumn: 6 }, rowInput: ref(0, 1), columnInput: ref(1, 1) },
        ] },
        scenarios: { s: [
          { id: 'sc-1', name: 'High price', cells: [{ row: 0, column: 1, value: 12 }], comment: 'Upside case', createdAt: 0, modifiedAt: 0 },
          { id: 'sc-2', name: 'Big order', cells: [{ row: 0, column: 1, value: 9 }, { row: 1, column: 1, value: 250 }], comment: '', createdAt: 0, modifiedAt: 0 },
        ] },
      },
    }),
  }, [
    'Opens without a repair prompt. B6:B9 shows {=TABLE(,B2)} in the formula bar (one-variable data table, column input B2): 500, 1000, 1500, 2000.',
    'E6:G9 shows {=TABLE(B1,B2)} (two-variable: row input B1, column input B2): row 50 = 400, 500, 600; row 200 = 1600, 2000, 2400.',
    'Change B1 to 11: B6:B9 becomes 550, 1100, 1650, 2200 (Excel recalculates the tables; if calculation is "Automatic except for data tables", press F9).',
    'Data > What-If Analysis > Scenario Manager lists "High price" (B1 = 12, comment "Upside case") and "Big order" (B1 = 9, B2 = 250). Show on "Big order" makes B3 = 2250.',
  ])
}

{
  // Irregular dates in row 1 (Excel serials: 1, 2, 3, 10, 30 Jan 2026), data below.
  const dates = [46023, 46024, 46025, 46032, 46052]
  const rows = [['Date', ...dates], ['Steady', 5, 6, 7, 8, 9], ['Mixed', 3, -2, null, 4, -1], ['Wins', 1, -1, 1, 1, -1], ['Spiky', 2, 9, 1, 7, 3]]
  const line = (row, column, sourceRow) => ({ row, column, source: { sheetId: 's', range: { startRow: sourceRow, endRow: sourceRow, startColumn: 1, endColumn: 5 } } })
  const group = (extra) => ({
    type: 'line', colors: { series: '#1f6feb', negative: '#cf222e', axis: '#57606a', markers: '#1f6feb', high: '#1a7f37', low: '#cf222e', first: '#8250df', last: '#bc4c00' },
    markers: false, high: false, low: false, first: false, last: false, negative: false, axis: false, lineWeight: 1.5,
    emptyCells: 'gap', displayHidden: false, minAxis: 'individual', maxAxis: 'individual', manualMin: null, manualMax: null, rightToLeft: false, dateAxis: null, ...extra,
  })
  const cellData = cellsOf(rows)
  for (let c = 1; c <= 5; c++) cellData[0][c].s = 'date'
  await write('41-sparkline-extras.xlsx', {
    styles: { date: { n: { pattern: 'd mmm' } } },
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Sparks', cellData, columnData: { 6: { w: 160 } }, rowData: { 1: { h: 30 }, 2: { h: 30 }, 3: { h: 30 }, 4: { h: 30 } } } },
    resources: resourceList({
      SHEET_SPARKLINE_PLUGIN: { version: 1, sheets: { s: [
        group({ id: 'date', sparklines: [line(1, 6, 1)], markers: true, dateAxis: { sheetId: 's', range: { startRow: 0, endRow: 0, startColumn: 1, endColumn: 5 } }, minAxis: 'custom', manualMin: 0, maxAxis: 'custom', manualMax: 10 }),
        group({ id: 'mixed', type: 'column', sparklines: [line(2, 6, 2)], negative: true, first: true, last: true, axis: true, emptyCells: 'zero' }),
        group({ id: 'wins', type: 'winloss', sparklines: [line(3, 6, 3)], negative: true, axis: true }),
        group({ id: 'rtl', sparklines: [line(4, 6, 4)], high: true, low: true, rightToLeft: true, emptyCells: 'span' }),
      ] } },
    }),
  }, [
    'Opens without a repair prompt. G2:G5 hold four sparklines (one group each).',
    'G2 (line, markers): Sparkline > Axis > Date Axis Type is ticked with range Sparks!$B$1:$F$1; the last two points sit far to the right (10 and 30 Jan). Vertical axis min and max are Custom Value 0 and 10.',
    'G3 (column): negative bars red, first bar purple, last bar orange, the horizontal axis shows; Hidden & Empty Cells says "Zero".',
    'G4 (win/loss): up/down blocks, losses red, axis shown.',
    'G5 (line): Axis > Plot Data Right-to-Left is ticked (the 2 is at the right end); high point green, low point red; Hidden & Empty Cells says "Connect data points with line".',
  ])
}

{
  // 42-45: Excel's four stock charts (src/charts/options/stock.ts, charts-export.ts stockGroupsXml).
  // Ten trading days (2-15 Jan 2026, no weekends) with the columns in Excel's order for each.
  const days = [46024, 46025, 46028, 46029, 46030, 46031, 46032, 46035, 46036, 46037]
  const prices = days.map((date, i) => {
    const open = 100 + Math.round(6 * Math.sin(i / 1.7))
    const close = open + (i % 3 === 1 ? -3 : 4)
    return { Date: date, Volume: 12000 + ((i * 3700) % 9000), Open: open, High: Math.max(open, close) + 3, Low: Math.min(open, close) - 2, Close: close }
  })
  const stockFile = async (file, subtype, headers, title, lines) => {
    const cellData = cellsOf([headers, ...prices.map((p) => headers.map((h) => p[h]))])
    for (let r = 1; r <= days.length; r++) cellData[r][0].s = 'date'
    const spec = createSpec({ id: `stock-${subtype}`, type: 'stock', subtype, source: { sheetId: 's', range: { startRow: 0, endRow: days.length, startColumn: 0, endColumn: headers.length - 1 } } })
    spec.title = title
    if (subtype === 'ohlc') spec.options.stock = { up: '#2E9E5B', down: '#D64545' }
    await write(file, {
      styles: { date: { n: { pattern: 'd mmm' } } },
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'Stock', cellData, columnData: { 0: { w: 70 } } } },
      resources: resourceList({ SHEET_DRAWING_PLUGIN: { s: { data: { [spec.id]: { subUnitId: 's', drawingId: spec.id, drawingType: 8, componentKey: 'sheet-chart', allowTransform: true, data: { spec }, transform: { left: 520, top: 20, width: 520, height: 320 } } }, order: [spec.id] } } }),
    }, ['NOT YET OPENED IN EXCEL (added 2026-12-16 with the stock subtypes): check it opens without a repair prompt.', ...lines])
  }
  await stockFile('42-stock-hlc.xlsx', 'hlc', ['Date', 'High', 'Low', 'Close'], 'High-Low-Close', [
    'Sheet "Stock": Date, High, Low, Close for ten trading days in A1:D11. One chart "High-Low-Close"; Change Chart Type shows Stock > High-Low-Close.',
    'Each day is a black high-low line with the close as a short black dash; no up/down bars.',
  ])
  await stockFile('43-stock-ohlc.xlsx', 'ohlc', ['Date', 'Open', 'High', 'Low', 'Close'], 'Open-High-Low-Close', [
    'Sheet "Stock": Date, Open, High, Low, Close in A1:E11. One chart "Open-High-Low-Close"; Change Chart Type shows Stock > Open-High-Low-Close.',
    'Up bars (close above open) are green #2E9E5B, down bars red #D64545, both with a thin black outline; high-low lines are black.',
  ])
  await stockFile('44-stock-vhlc.xlsx', 'vhlc', ['Date', 'Volume', 'High', 'Low', 'Close'], 'Volume-High-Low-Close', [
    'Sheet "Stock": Date, Volume, High, Low, Close in A1:E11. One chart "Volume-High-Low-Close"; Change Chart Type shows Stock > Volume-High-Low-Close.',
    'Volume columns against the left axis (about 12,000-21,000), prices as high-low lines with close dashes against the right axis (about 92-112).',
  ])
  await stockFile('45-stock-vohlc.xlsx', 'vohlc', ['Date', 'Volume', 'Open', 'High', 'Low', 'Close'], 'Volume-Open-High-Low-Close', [
    'Sheet "Stock": Date, Volume, Open, High, Low, Close in A1:F11. One chart "Volume-Open-High-Low-Close"; Change Chart Type shows Stock > Volume-Open-High-Low-Close.',
    'Volume columns on the left axis; white up bars and black down bars with high-low lines on the right axis.',
  ])
}

writeFileSync(join(out, 'CHECKLIST.txt'), `What each file should show in Excel.\n\n${checklist.join('\n')}`)
console.log(`Wrote ${checklist.length} files and CHECKLIST.txt to ${out}`)
await server.close()
