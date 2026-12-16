/**
 * Dated cash flows: a table of dates and amounts (an investment and what it paid
 * back), with XIRR, XNPV at a discount rate, MOIC, the payback date and a chart of
 * the cumulative cash position.
 *
 * Everything is standard Excel: the payback date is the first date whose cumulative
 * cash is zero or more (INDEX/MATCH over the cumulative column), and the table's own
 * discount factors reproduce XNPV, which one of the checks compares.
 */
import { createSpec } from '../../charts/model'
import { FMT, type TemplateInfo, WorkbookBuilder } from './builder'

const FIRST = 16
const FLOWS: Array<[number, number]> = [
  // [date serial, amount]: 2024-01-15 … 2028-06-30
  [45306, -1_000_000],
  [45382, -250_000],
  [45565, 50_000],
  [45747, 120_000],
  [45930, 150_000],
  [46112, 200_000],
  [46295, 250_000],
  [46477, 300_000],
  [46660, 350_000],
  [46934, 600_000],
]
const LAST = FIRST + FLOWS.length - 1

export const datedCashFlowsInfo: TemplateInfo = {
  id: 'dated-cash-flows',
  title: 'Dated cash flows (XIRR)',
  description: 'Cash flows on actual dates: XIRR, XNPV at a discount rate, MOIC, payback date and a cumulative cash chart.',
  checks: ['Cash flows!C9', 'Cash flows!C10', 'Cash flows!C11'],
}

/** Grid geometry the app draws with (row header, column header, default row height), for placing the chart. */
const ROW_HEADER = 46
const COLUMN_HEADER = 20
const ROW_HEIGHT = 24

export function buildDatedCashFlows() {
  const book = new WorkbookBuilder('Dated cash flows')
  const s = book.sheet('cash-flows', 'Cash flows')
  const widths: Record<string, number> = { A: 30, B: 190, C: 130, D: 130, E: 130, F: 110, G: 130 }
  for (const [column, px] of Object.entries(widths)) s.width(column, px)
  s.title('A1', 'Dated cash flows')
  s.note('A2', 'Blue cells are inputs. Negative amounts go out (investments), positive ones come back. Insert rows inside the table to add flows.')

  s.label('A4', 'Inputs', true)
  s.label('B5', 'Discount rate (XNPV)').input('C5', 0.1, FMT.percent)
  s.label('B6', 'Check tolerance').input('C6', 0.01, FMT.factor)
  book.name('DiscountRate', s, 'C5').name('Tolerance', s, 'C6')

  const dates = `$B$${FIRST}:$B$${LAST}`
  const amounts = `$C$${FIRST}:$C$${LAST}`
  const cumulative = `$D$${FIRST}:$D$${LAST}`

  s.label('E4', 'Results', true)
  s.label('E5', 'XIRR').formula('G5', `XIRR(${amounts},${dates})`, FMT.percent, true)
  s.label('E6', 'XNPV at discount rate').formula('G6', `XNPV(DiscountRate,${amounts},${dates})`, FMT.money0, true)
  s.label('E7', 'MOIC').formula('G7', 'G10/G9', FMT.multiple, true)
  s.label('E8', 'Payback date').formula('G8', `IFERROR(INDEX(${dates},MATCH(TRUE,${cumulative}>=0,0)),"Not paid back")`, FMT.date)
  s.label('E9', 'Invested').formula('G9', `-SUMIF(${amounts},"<0")`, FMT.money0)
  s.label('E10', 'Returned').formula('G10', `SUMIF(${amounts},">0")`, FMT.money0)
  s.label('E11', 'Net cash').formula('G11', `SUM(${amounts})`, FMT.money0)
  s.label('E12', 'Years to payback').formula('G12', `IFERROR(YEARFRAC(MIN(${dates}),G8),"n/a")`, FMT.money)
  s.label('E13', 'Holding period (years)').formula('G13', `YEARFRAC(MIN(${dates}),MAX(${dates}))`, FMT.money)

  s.label('A8', 'Checks', true)
  s.label('B9', 'XNPV at the XIRR is zero').check('C9', `ABS(XNPV(G5,${amounts},${dates}))<Tolerance`)
  s.label('B10', 'Table PV equals XNPV').check('C10', `ABS(G${LAST + 1}-G6)<Tolerance`)
  s.label('B11', 'Dates in order').check('C11', `SUMPRODUCT(--($B$${FIRST + 1}:$B$${LAST}<$B$${FIRST}:$B$${LAST - 1}))=0`)

  const headers = ['Date', 'Amount', 'Cumulative', 'Years from start', 'Discount factor', 'PV at rate']
  headers.forEach((text, i) => s.header(`${String.fromCharCode(66 + i)}${FIRST - 1}`, text))
  FLOWS.forEach(([date, amount], i) => {
    const r = FIRST + i
    s.input(`B${r}`, date, FMT.date)
    s.input(`C${r}`, amount, FMT.money0)
    s.formula(`D${r}`, i === 0 ? `C${r}` : `D${r - 1}+C${r}`, FMT.money0)
    // XNPV discounts by actual days over 365 from the first date.
    s.formula(`E${r}`, `(B${r}-$B$${FIRST})/365`, FMT.money)
    s.formula(`F${r}`, `1/(1+DiscountRate)^E${r}`, FMT.factor)
    s.formula(`G${r}`, `C${r}*F${r}`, FMT.money0)
  })
  s.label(`F${LAST + 1}`, 'Total PV', true)
  s.formula(`G${LAST + 1}`, `SUM(G${FIRST}:G${LAST})`, FMT.money0, true)
  s.freeze(0, 0)

  // Amounts as columns and the cumulative position as a line, over a date axis.
  const spec = {
    ...createSpec({ id: 'cash-flows-chart', type: 'combo', source: { sheetId: s.id, range: { startRow: FIRST - 2, endRow: LAST - 1, startColumn: 1, endColumn: 3 } } }),
    headers: true,
    categories: true,
    title: 'Cash flows and cumulative position',
  }
  const left = ROW_HEADER + widths.A + widths.B + widths.C + widths.D + widths.E + widths.F + widths.G + 24
  const top = COLUMN_HEADER + (FIRST - 2) * ROW_HEIGHT
  const box = { left, top, width: 520, height: 300 }
  const columns = ['A', 'B', 'C', 'D', 'E', 'F', 'G']
  const marker = (x: number, y: number) => {
    let column = 0
    let gx = x - ROW_HEADER
    while (column < columns.length && gx >= widths[columns[column]]) gx -= widths[columns[column++]]
    if (column >= columns.length) {
      // Past the sized columns every column is the default 88 px wide.
      column += Math.floor(gx / 88)
      gx %= 88
    }
    const gy = y - COLUMN_HEADER
    return { column, columnOffset: Math.round(gx), row: Math.floor(gy / ROW_HEIGHT), rowOffset: Math.round(gy % ROW_HEIGHT) }
  }
  book.resource('SHEET_DRAWING_PLUGIN', {
    [s.id]: {
      data: {
        [spec.id]: {
          subUnitId: s.id,
          drawingId: spec.id,
          drawingType: 8,
          componentKey: 'sheet-chart',
          // Alt text (the accessibility checker reads the drawing's description).
          description: 'Combo chart of the dated cash flows as columns and the cumulative cash position as a line, by date.',
          data: { spec },
          allowTransform: true,
          anchorType: '0',
          transform: { ...box, angle: 0, flipX: false, flipY: false },
          axisAlignSheetTransform: { from: marker(box.left, box.top), to: marker(box.left + box.width, box.top + box.height) },
        },
      },
      order: [spec.id],
    },
  })
  return book.build()
}
