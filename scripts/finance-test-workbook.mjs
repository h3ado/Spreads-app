/**
 * Writes an .xlsx that tests finance functions, to open in Spreads (or Excel) and read
 * the PASS / FAIL column.
 *
 * Sheet "Excel finance": every case in tests/parity/cases/finance.ts and finance-detail.ts,
 * the values from Microsoft's function reference. Each row has the formula as text, the live
 * formula, Excel's documented answer and a PASS/FAIL check. The fixture data the formulas
 * read (cash flows in T:U, dates in V, …) sits in rows 1–11 at the same addresses the parity
 * suite uses.
 * Sheet "Spreads extras": the app's own finance functions (BS.*, CAGR, TA.*, PERF.*, …). Excel shows #NAME?
 * there, which is expected.
 *
 * The file is written with ExcelJS, not the app's exporter, so opening it also tests import.
 * Usage: node scripts/finance-test-workbook.mjs [output.xlsx]
 */
import { mkdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import ExcelJS from 'exceljs'
import { createServer } from 'vite'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = resolve(process.argv[2] ?? join(root, 'examples', 'workbooks', 'finance-functions-test.xlsx'))
mkdirSync(dirname(out), { recursive: true })

const server = await createServer({ root, cacheDir: join(tmpdir(), 'spreads-finance-workbook-vite'), logLevel: 'error', server: { middlewareMode: true, hmr: false }, appType: 'custom', optimizeDeps: { noDiscovery: true } })
const { finance } = await server.ssrLoadModule('/tests/parity/cases/finance.ts')
const { financeDetail } = await server.ssrLoadModule('/tests/parity/cases/finance-detail.ts')
const { FIXTURE, DEFAULT_TOLERANCE } = await server.ssrLoadModule('/tests/parity/cases/types.ts')
const { knownDifferences } = { knownDifferences: (await import(join(root, 'tests/parity/known-differences.json'), { with: { type: 'json' } })).default }
await server.close()

const ERROR_CODES = { '#NULL!': 1, '#DIV/0!': 2, '#VALUE!': 3, '#REF!': 4, '#NAME?': 5, '#NUM!': 6, '#N/A': 7 }
const DATE_FUNCTIONS = /^=(COUPNCD|COUPPCD|EDATE|EOMONTH)\(/i
const known = new Set(knownDifferences.map((item) => item.formula))

const workbook = new ExcelJS.Workbook()
workbook.creator = 'Spreads'
workbook.calcProperties.fullCalcOnLoad = true

const header = (sheet, row, titles) => {
  sheet.getRow(row).values = titles
  sheet.getRow(row).font = { bold: true }
  sheet.getRow(row).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } }
}
const passFill = (sheet, ref) => {
  sheet.addConditionalFormatting({ ref, rules: [
    { type: 'containsText', operator: 'containsText', text: 'FAIL', priority: 1, style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } }, font: { color: { argb: 'FF9C0006' } } } },
    { type: 'containsText', operator: 'containsText', text: 'PASS', priority: 2, style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } }, font: { color: { argb: 'FF006100' } } } },
  ] })
}

/** The check formula for one row: numbers within a relative tolerance, errors by type, text exactly. */
function check(row, expected, tolerance) {
  const result = `C${row}`
  if (typeof expected === 'number') return `IF(ISNUMBER(${result}),IF(ABS(${result}-D${row})<=MAX(1E-12,ABS(D${row})*E${row}),"PASS","FAIL"),"FAIL")`
  if (typeof expected === 'string' && expected in ERROR_CODES) return `IF(IFERROR(ERROR.TYPE(${result}),0)=${ERROR_CODES[expected]},"PASS","FAIL")`
  return `IF(IFERROR(${result}=D${row},FALSE),"PASS","FAIL")`
}

function writeCases(sheet, firstRow, cases) {
  header(sheet, firstRow, ['#', 'Formula', 'Result', 'Expected', 'Tolerance', 'Check', 'Note'])
  cases.forEach((item, index) => {
    const row = firstRow + 1 + index
    const expected = item.expected
    const tolerance = item.tolerance ?? DEFAULT_TOLERANCE
    const isError = typeof expected === 'string' && expected in ERROR_CODES
    sheet.getCell(`A${row}`).value = index + 1
    sheet.getCell(`B${row}`).value = item.formula
    sheet.getCell(`C${row}`).value = { formula: item.formula.slice(1) }
    sheet.getCell(`D${row}`).value = expected
    if (isError) sheet.getCell(`D${row}`).alignment = { horizontal: 'right' }
    if (typeof expected === 'number') sheet.getCell(`E${row}`).value = tolerance
    sheet.getCell(`F${row}`).value = { formula: check(row, expected, tolerance) }
    if (item.note) sheet.getCell(`G${row}`).value = item.note
    else if (known.has(item.formula)) sheet.getCell(`G${row}`).value = 'Known difference from Excel (tests/parity/known-differences.json)'
    if (DATE_FUNCTIONS.test(item.formula)) {
      sheet.getCell(`C${row}`).numFmt = 'yyyy-mm-dd'
      sheet.getCell(`D${row}`).numFmt = 'yyyy-mm-dd'
    } else if (typeof expected === 'number') {
      sheet.getCell(`C${row}`).numFmt = '0.000000000'
      sheet.getCell(`D${row}`).numFmt = '0.000000000'
    }
    sheet.getCell(`E${row}`).numFmt = '0E+0'
  })
  const last = firstRow + cases.length
  passFill(sheet, `F${firstRow + 1}:F${last}`)
  return last
}

function summary(sheet, row, firstRow, last) {
  sheet.getCell(`A${row}`).value = 'Passed'
  sheet.getCell(`B${row}`).value = { formula: `COUNTIF(F${firstRow + 1}:F${last},"PASS")&" of "&COUNTA(F${firstRow + 1}:F${last})` }
  sheet.getCell(`A${row}`).font = { bold: true }
  sheet.getCell(`B${row}`).font = { bold: true, size: 14 }
}

// --- Sheet 1: Excel's own finance functions ---
const excel = workbook.addWorksheet('Excel finance', { views: [{ state: 'frozen', ySplit: 14 }] })
for (const [address, value] of Object.entries(FIXTURE)) {
  if (address === 'AE2') continue // a spill for the lookup cases, not used here
  const cell = excel.getCell(address)
  if (typeof value === 'string' && value.startsWith('=')) cell.value = { formula: value.slice(1) }
  else cell.value = value
  if (/^[EV]\d+$/.test(address) && typeof value === 'number') cell.numFmt = 'yyyy-mm-dd'
  cell.font = { color: { argb: 'FF808080' } }
}
excel.getCell('AG1').value = 'Rows 1–11: inputs the formulas below read (cash flows T:U, dates V, …).'
const cases = [...finance, ...financeDetail]
const firstRow = 14
const last = writeCases(excel, firstRow, cases)
summary(excel, 13, firstRow, last)
excel.getColumn('A').width = 8
excel.getColumn('B').width = 62
excel.getColumn('C').width = 20
excel.getColumn('D').width = 20
excel.getColumn('E').width = 12
excel.getColumn('F').width = 9
excel.getColumn('G').width = 40

// --- Sheet 2: Spreads' own finance functions (Excel shows #NAME? here) ---
// Values: Black-Scholes on the textbook inputs S=100, K=100, T=1, vol 20%, r=5% (closed form),
// and identities that hold whatever the inputs.
const extras = workbook.addWorksheet('Spreads extras', { views: [{ state: 'frozen', ySplit: 3 }] })
extras.getCell('A1').value = 'Spreads-only functions. Excel shows #NAME? on this sheet; that is expected.'
extras.getCell('A1').font = { italic: true }
const extraCases = [
  { formula: '=BS.PRICE("call",100,100,1,0.2,0.05)', expected: 10.450583572185565, tolerance: 1e-9 },
  { formula: '=BS.PRICE("put",100,100,1,0.2,0.05)', expected: 5.573526022256971, tolerance: 1e-9 },
  { formula: '=BS.DELTA("call",100,100,1,0.2,0.05)', expected: 0.6368306511756191, tolerance: 1e-9 },
  { formula: '=BS.DELTA("put",100,100,1,0.2,0.05)', expected: 0.6368306511756191 - 1, tolerance: 1e-9 },
  { formula: '=BS.GAMMA("call",100,100,1,0.2,0.05)', expected: 0.018762017345846895, tolerance: 1e-9 },
  { formula: '=BS.PRICE("call",100,100,1,0.2,0.05)-BS.PRICE("put",100,100,1,0.2,0.05)', expected: 100 - 100 * Math.exp(-0.05), tolerance: 1e-9, note: 'Put-call parity: S - K·e^(-rT)' },
  { formula: '=BS.IMPLIEDVOL("call",BS.PRICE("call",100,105,0.5,0.3,0.04),100,105,0.5,0.04)', expected: 0.3, tolerance: 1e-7, note: 'Round trip: price at 30% vol, then back to the vol' },
  { formula: '=CAGR(100,150,3)', expected: 1.5 ** (1 / 3) - 1, tolerance: 1e-12 },
  { formula: '=CAGR(100,150,3)-RRI(3,100,150)', expected: 0, tolerance: 1e-12, note: 'CAGR agrees with Excel\'s RRI' },
  { formula: '=CAGR.RANGE({100,110,121})', expected: 0.1, tolerance: 1e-12 },
  // TA.* / PERF.*: values from a separate plain-Python script written from the definitions.
  { formula: '=INDEX(TA.SMA({1,2,3,4,5},3),5)', expected: 4, tolerance: 1e-12, note: 'Mean of the last 3 prices' },
  { formula: '=INDEX(TA.EMA({1,2,3,4,5,6},3),6)', expected: 5, tolerance: 1e-12, note: 'Seeded with SMA(1,2,3) = 2, alpha 0.5' },
  { formula: '=INDEX(TA.RSI({1,2,3,2,3,4},3),6)', expected: 85.18518518518519, tolerance: 1e-9, note: 'Wilder smoothing after a simple first average' },
  { formula: '=INDEX(TA.MACD({1,2,3,4,5,6,7,8},2,4,2),8,1)', expected: 1, tolerance: 1e-9, note: 'MACD line on a straight-line series' },
  { formula: '=INDEX(TA.BOLLINGER({2,4,4,4,5,5,7,9},8,2),8,2)', expected: 9, tolerance: 1e-12, note: 'Upper band: mean 5 + 2 × population sd 2' },
  { formula: '=INDEX(TA.ATR({10,11,12,11},{8,9,10,9},{9,10,11,10},2),4)', expected: 2, tolerance: 1e-12, note: 'All true ranges are 2' },
  { formula: '=INDEX(TA.RETURNS({100,110,99}),3)', expected: -0.1, tolerance: 1e-12 },
  { formula: '=PERF.VOL({0.01,-0.02,0.03,0})', expected: 0.33045423283716613, tolerance: 1e-9, note: 'STDEV.S × SQRT(252)' },
  { formula: '=PERF.SHARPE({0.01,-0.02,0.03,0},0,12)', expected: 0.8320502943378436, tolerance: 1e-9 },
  { formula: '=PERF.SORTINO({0.01,-0.02,0.03,0},0,12)', expected: 1.7320508075688767, tolerance: 1e-9, note: 'Downside deviation over all periods' },
  { formula: '=PERF.MAXDRAWDOWN({100,120,90,110})', expected: -0.25, tolerance: 1e-12, note: '120 down to 90' },
  { formula: '=INDEX(PERF.DRAWDOWN({100,120,90,110}),4)', expected: 110 / 120 - 1, tolerance: 1e-12 },
  { formula: '=PERF.BETA({0.02,-0.01,0.03,0.01},{0.01,-0.01,0.02,0})', expected: 1.3, tolerance: 1e-9, note: 'Same as SLOPE(asset, market)' },
  { formula: '=PERF.VAR({-0.05,-0.02,0.01,0.03,0.04},0.8)', expected: 0.026, tolerance: 1e-9, note: '-PERCENTILE.INC(returns, 0.2)' },
  { formula: '=PERF.VAR({-0.05,-0.02,0.01,0.03,0.04},0.95,"normal")', expected: 0.058881807891279905, tolerance: 1e-9 },
  { formula: '=PERF.CVAR({-0.05,-0.02,0.01,0.03,0.04},0.8)', expected: 0.05, tolerance: 1e-9, note: 'Mean of the returns at or below the VaR threshold' },
  { formula: '=PERF.CVAR({-0.05,-0.02,0.01,0.03,0.04},0.95,"normal")', expected: 0.07434824328672922, tolerance: 1e-9 },
]
const extrasLast = writeCases(extras, 3, extraCases)
summary(extras, 2, 3, extrasLast)
extras.getColumn('B').width = 72
extras.getColumn('C').width = 20
extras.getColumn('D').width = 20
extras.getColumn('G').width = 44

await workbook.xlsx.writeFile(out)
console.log(`${out}\n  Excel finance: ${cases.length} cases\n  Spreads extras: ${extraCases.length} cases`)
