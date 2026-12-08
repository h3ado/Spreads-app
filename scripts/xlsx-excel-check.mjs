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

async function write(file, workbook, expect) {
  const report = new io.FileReport()
  const bytes = await io.encodeFile('xlsx', complete(workbook), { report })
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
  const columns = type === 'stock' ? { startColumn: 0, endColumn: 4 } : type === 'scatter' || type === 'bubble' ? { startColumn: 1, endColumn: 3 } : type === 'pie' || type === 'waterfall' || type === 'funnel' || type === 'treemap' || type === 'sunburst' || type === 'histogram' ? { startColumn: 0, endColumn: 1 } : { startColumn: 0, endColumn: 2 }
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

writeFileSync(join(out, 'CHECKLIST.txt'), `What each file should show in Excel.\n\n${checklist.join('\n')}`)
console.log(`Wrote ${checklist.length} files and CHECKLIST.txt to ${out}`)
await server.close()
