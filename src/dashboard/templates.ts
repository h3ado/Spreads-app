/**
 * Dashboard templates for the template gallery: a sales dashboard and a
 * budget-vs-actual dashboard. Each is a data sheet with a Univer table, a
 * dashboard sheet with KPI cells, summary blocks, two charts and two slicers
 * that filter the table. Pure: workbook snapshots built in code.
 *
 * The summaries follow the slicers through a helper column in the table,
 * `=SUBTOTAL(103, <cell>)`, which is 1 for rows the table's filter shows and 0
 * for rows it hides; SUMIFS over that column add up only what the slicers keep
 * (the classic Excel dashboard pattern, so the same file works in Excel).
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { createSpec, type ChartSpec } from '../charts/model'
import { parseCell } from '../io/a1'
import type { SlicerSpec } from '../data/pivot/slicers'
import { DASHBOARD_RESOURCE, type DashboardSettings, DEFAULT_SETTINGS } from './model'

type Cell = string | number | { v?: string | number; f?: string; s?: IStyleData }

const TITLE: IStyleData = { bl: 1, fs: 20, cl: { rgb: '#1F3864' } }
const SUB: IStyleData = { it: 1, cl: { rgb: '#7F7F7F' } }
const KPI_LABEL: IStyleData = { cl: { rgb: '#595959' }, fs: 10, bg: { rgb: '#F2F5FA' } }
const KPI_VALUE: IStyleData = { bl: 1, fs: 18, cl: { rgb: '#1F3864' }, bg: { rgb: '#F2F5FA' } }
const HEAD: IStyleData = { bl: 1, cl: { rgb: '#FFFFFF' }, bg: { rgb: '#4472C4' } }
const INPUT: IStyleData = { cl: { rgb: '#3F3F76' }, bg: { rgb: '#FFF2CC' } }
const MONEY = '#,##0'
const money = (s: IStyleData = {}): IStyleData => ({ ...s, n: { pattern: MONEY } })
const pct = (s: IStyleData = {}): IStyleData => ({ ...s, n: { pattern: '0.0%' } })

const ROW_HEADER = 46
const COLUMN_HEADER = 20
const COLUMN_WIDTH = 88
const ROW_HEIGHT = 24

function sheet(id: string, name: string, cells: Record<string, Cell>, widths: Record<number, number> = {}): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  let maxRow = 0
  let maxColumn = 0
  for (const [address, spec] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    maxRow = Math.max(maxRow, row)
    maxColumn = Math.max(maxColumn, column)
    const cell: ICellData = {}
    const value = typeof spec === 'object' ? spec : { v: spec }
    if (value.f) {
      cell.f = value.f
      // A cached result, so the file shows (and exports) numbers before the first calculation.
      if (typeof value.v === 'number') {
        cell.v = value.v
        cell.t = 2
      }
    } else if (typeof value.v === 'number') {
      cell.v = value.v
      cell.t = 2
    } else if (value.v !== undefined) {
      cell.v = value.v
      cell.t = 1
    }
    if (typeof spec === 'object' && spec.s) cell.s = spec.s
    ;(cellData[row] ??= {})[column] = cell
  }
  return {
    id,
    name,
    rowCount: Math.max(100, maxRow + 50),
    columnCount: Math.max(26, maxColumn + 5),
    cellData,
    columnData: Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, { w }])),
  }
}

/** Pixel position (headers included, as drawings' `transform`) of a cell's top-left corner. */
function at(widths: Record<number, number>, column: number, row: number): { left: number; top: number } {
  let left = ROW_HEADER
  for (let c = 0; c < column; c++) left += widths[c] ?? COLUMN_WIDTH
  return { left, top: COLUMN_HEADER + row * ROW_HEIGHT }
}

function marker(widths: Record<number, number>, x: number, y: number) {
  let column = 0
  let gx = x - ROW_HEADER
  while (gx >= (widths[column] ?? COLUMN_WIDTH)) gx -= widths[column++] ?? COLUMN_WIDTH
  const gy = y - COLUMN_HEADER
  return { column, columnOffset: Math.round(gx), row: Math.floor(gy / ROW_HEIGHT), rowOffset: Math.round(gy % ROW_HEIGHT) }
}

/** A floating drawing; `description` is its alt text (the accessibility checker reads it). */
function floating(sheetId: string, id: string, componentKey: string, data: unknown, widths: Record<number, number>, box: { left: number; top: number; width: number; height: number }, description: string) {
  const from = marker(widths, box.left, box.top)
  const to = marker(widths, box.left + box.width, box.top + box.height)
  return {
    subUnitId: sheetId,
    drawingId: id,
    drawingType: 8,
    componentKey,
    description,
    data,
    allowTransform: true,
    anchorType: '0',
    transform: { ...box, angle: 0, flipX: false, flipY: false },
    axisAlignSheetTransform: { from, to },
  }
}

interface TableColumn { name: string }

function tableResource(sheetId: string, id: string, name: string, range: { startRow: number; endRow: number; startColumn: number; endColumn: number }, columns: TableColumn[]) {
  return {
    [sheetId]: {
      tables: [{
        id,
        name,
        range,
        options: { showHeader: true, showFooter: false, showAutoFilter: true, tableStyleId: 'table-default-0' },
        filters: { tableColumnFilterList: [] },
        columns: columns.map((column, i) => ({ id: `${id}-col-${i + 1}`, displayName: column.name, dataType: 'none', formula: '', meta: {}, style: {} })),
        meta: { excelStyle: 'TableStyleMedium2', showRowStripes: true },
      }],
      tableFilteredOutRows: [],
    },
  }
}

function slicer(id: string, column: string, tableId: string, title?: string, look: SlicerSpec['look'] = {}): SlicerSpec {
  return { id, pivotIds: [], column, kind: 'list', selected: null, source: { kind: 'table', tableId }, ...(title ? { title } : {}), look }
}

function chart(id: string, type: ChartSpec['type'], sheetId: string, range: { startRow: number; endRow: number; startColumn: number; endColumn: number }, title: string, extra: Partial<ChartSpec> = {}): ChartSpec {
  return { ...createSpec({ id, type, source: { sheetId, range } }), title, ...extra }
}

function workbook(name: string, sheets: Array<Partial<IWorksheetData>>, resources: Record<string, unknown>): Partial<IWorkbookData> {
  return {
    name,
    sheetOrder: sheets.map((s) => s.id!),
    sheets: Object.fromEntries(sheets.map((s) => [s.id!, s])) as IWorkbookData['sheets'],
    resources: Object.entries(resources).map(([key, value]) => ({ name: key, data: JSON.stringify(value) })),
  }
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun']
/** Serial dates of the first of each month, January to June 2026. */
const MONTH_SERIALS = [46023, 46054, 46082, 46113, 46143, 46174]

// ------------------------------------------------------------------ sales

export function salesDashboard(): Partial<IWorkbookData> {
  const DATA = 'sales-data'
  const DASH = 'sales-dashboard'
  const TABLE = 'sales-table'
  const regions = ['East', 'West', 'North', 'South']
  const products = ['Alpha', 'Beta']
  const data: Record<string, Cell> = {
    A1: 'Date', B1: 'Month', C1: 'Region', D1: 'Product', E1: 'Units', F1: 'Revenue', G1: 'Shown',
  }
  let row = 2
  const monthRevenue = MONTHS.map(() => 0)
  const monthUnits = MONTHS.map(() => 0)
  const regionRevenue = regions.map(() => 0)
  MONTHS.forEach((month, m) => {
    regions.forEach((region, r) => {
      products.forEach((product, p) => {
        const units = 20 + ((m * 7 + r * 11 + p * 5) % 23) + m * 2
        const price = product === 'Alpha' ? 45 : 70
        data[`A${row}`] = { v: MONTH_SERIALS[m], s: { n: { pattern: 'yyyy-mm-dd' } } }
        data[`B${row}`] = month
        data[`C${row}`] = region
        data[`D${row}`] = product
        data[`E${row}`] = units
        data[`F${row}`] = { v: units * price, s: money() }
        // 1 while the table's filter (the slicers) shows this row.
        data[`G${row}`] = { f: `=SUBTOTAL(103,C${row})`, v: 1 }
        monthRevenue[m] += units * price
        monthUnits[m] += units
        regionRevenue[r] += units * price
        row++
      })
    })
  })
  const last = row - 1
  const dataWidths = { 0: 96, 5: 96 }
  const revenue = monthRevenue.reduce((a, b) => a + b, 0)
  const unitsTotal = monthUnits.reduce((a, b) => a + b, 0)

  const dash: Record<string, Cell> = {
    A1: { v: 'Sales Dashboard', s: TITLE },
    A2: { v: 'Click the slicers to filter; Ctrl/Cmd-click picks several. View › Dashboard Mode shows it without the grid.', s: SUB },
    A4: { v: 'Revenue', s: KPI_LABEL }, A5: { f: `=SUBTOTAL(109,Data!F2:F${last})`, v: revenue, s: money(KPI_VALUE) },
    B4: { v: 'Units', s: KPI_LABEL }, B5: { f: `=SUBTOTAL(109,Data!E2:E${last})`, v: unitsTotal, s: money(KPI_VALUE) },
    C4: { v: 'Orders', s: KPI_LABEL }, C5: { f: `=SUBTOTAL(103,Data!C2:C${last})`, v: last - 1, s: KPI_VALUE },
    D4: { v: 'Avg price', s: KPI_LABEL }, D5: { f: '=IFERROR(A5/B5,0)', v: revenue / unitsTotal, s: { ...KPI_VALUE, n: { pattern: '#,##0.00' } } },
    A8: { v: 'Month', s: HEAD }, B8: { v: 'Revenue', s: HEAD }, C8: { v: 'Units', s: HEAD },
    A16: { v: 'Region', s: HEAD }, B16: { v: 'Revenue', s: HEAD },
  }
  MONTHS.forEach((month, i) => {
    const r = 9 + i
    dash[`A${r}`] = month
    dash[`B${r}`] = { f: `=SUMIFS(Data!$F$2:$F$${last},Data!$B$2:$B$${last},A${r},Data!$G$2:$G$${last},1)`, v: monthRevenue[i], s: money() }
    dash[`C${r}`] = { f: `=SUMIFS(Data!$E$2:$E$${last},Data!$B$2:$B$${last},A${r},Data!$G$2:$G$${last},1)`, v: monthUnits[i], s: money() }
  })
  regions.forEach((region, i) => {
    const r = 17 + i
    dash[`A${r}`] = region
    dash[`B${r}`] = { f: `=SUMIFS(Data!$F$2:$F$${last},Data!$C$2:$C$${last},A${r},Data!$G$2:$G$${last},1)`, v: regionRevenue[i], s: money() }
  })
  const dashWidths = { 0: 110, 1: 110, 2: 110, 3: 110 }

  const chart1 = chart('sales-chart-month', 'column', DASH, { startRow: 7, endRow: 13, startColumn: 0, endColumn: 1 }, 'Revenue by month')
  const chart2 = chart('sales-chart-region', 'pie', DASH, { startRow: 15, endRow: 19, startColumn: 0, endColumn: 1 }, 'Revenue by region', { subtype: 'doughnut' })
  const slicerAt = at(dashWidths, 3, 7)
  const left = { left: slicerAt.left + 240, top: slicerAt.top }
  const drawings = {
    [DASH]: {
      data: {
        'sales-chart-month': floating(DASH, 'sales-chart-month', 'sheet-chart', { spec: chart1 }, dashWidths, { left: left.left, top: left.top, width: 420, height: 250 }, 'Column chart of revenue by month, from the Sales table; follows the slicers.'),
        'sales-chart-region': floating(DASH, 'sales-chart-region', 'sheet-chart', { spec: chart2 }, dashWidths, { left: left.left, top: left.top + 262, width: 420, height: 250 }, 'Doughnut chart of each region’s share of revenue, from the Sales table; follows the slicers.'),
        'sales-slicer-region': floating(DASH, 'sales-slicer-region', 'sheet-data-slicer', { slicer: slicer('sales-slicer-region', 'Region', TABLE, undefined, { columns: 2, style: 'blue' }) }, dashWidths, { left: slicerAt.left + 12, top: slicerAt.top, width: 216, height: 130 }, 'Slicer that filters the Sales table and the charts by region.'),
        'sales-slicer-product': floating(DASH, 'sales-slicer-product', 'sheet-data-slicer', { slicer: slicer('sales-slicer-product', 'Product', TABLE, undefined, { style: 'green' }) }, dashWidths, { left: slicerAt.left + 12, top: slicerAt.top + 142, width: 216, height: 120 }, 'Slicer that filters the Sales table and the charts by product.'),
      },
      order: ['sales-chart-month', 'sales-chart-region', 'sales-slicer-region', 'sales-slicer-product'],
    },
  }
  const settings: DashboardSettings = { ...DEFAULT_SETTINGS, sheets: [DASH] }
  return workbook('Sales Dashboard', [sheet(DASH, 'Dashboard', dash, dashWidths), sheet(DATA, 'Data', data, dataWidths)], {
    SHEET_TABLE_PLUGIN: tableResource(DATA, TABLE, 'Sales', { startRow: 0, endRow: last - 1, startColumn: 0, endColumn: 6 }, ['Date', 'Month', 'Region', 'Product', 'Units', 'Revenue', 'Shown'].map((name) => ({ name }))),
    SHEET_DRAWING_PLUGIN: drawings,
    [DASHBOARD_RESOURCE]: settings,
  })
}

// ------------------------------------------------------------------ budget vs actual

export function budgetDashboard(): Partial<IWorkbookData> {
  const DATA = 'budget-data'
  const DASH = 'budget-dashboard'
  const TABLE = 'budget-table'
  const departments = ['Sales', 'Marketing', 'Engineering', 'Operations']
  const categories = ['Salaries', 'Travel', 'Software']
  const data: Record<string, Cell> = { A1: 'Department', B1: 'Category', C1: 'Budget', D1: 'Actual', E1: 'Variance', F1: 'Shown' }
  let row = 2
  const deptBudget = departments.map(() => 0)
  const deptActual = departments.map(() => 0)
  const categoryVariance = categories.map(() => 0)
  departments.forEach((department, d) => {
    categories.forEach((category, c) => {
      const budget = category === 'Salaries' ? 120000 + d * 30000 : category === 'Travel' ? 15000 + d * 2500 : 20000 + d * 4000
      const actual = Math.round(budget * (0.86 + ((d * 5 + c * 7) % 9) * 0.035))
      data[`A${row}`] = department
      data[`B${row}`] = category
      data[`C${row}`] = { v: budget, s: money(INPUT) }
      data[`D${row}`] = { v: actual, s: money(INPUT) }
      data[`E${row}`] = { f: `=C${row}-D${row}`, v: budget - actual, s: money() }
      data[`F${row}`] = { f: `=SUBTOTAL(103,A${row})`, v: 1 }
      deptBudget[d] += budget
      deptActual[d] += actual
      categoryVariance[c] += budget - actual
      row++
    })
  })
  const last = row - 1
  const totalBudget = deptBudget.reduce((a, b) => a + b, 0)
  const totalActual = deptActual.reduce((a, b) => a + b, 0)
  const dash: Record<string, Cell> = {
    A1: { v: 'Budget vs Actual', s: TITLE },
    A2: { v: 'Slicers filter the budget table; the yellow cell is an input that stays editable in dashboard mode.', s: SUB },
    A4: { v: 'Budget', s: KPI_LABEL }, A5: { f: `=SUBTOTAL(109,Data!C2:C${last})`, v: totalBudget, s: money(KPI_VALUE) },
    B4: { v: 'Actual', s: KPI_LABEL }, B5: { f: `=SUBTOTAL(109,Data!D2:D${last})`, v: totalActual, s: money(KPI_VALUE) },
    C4: { v: 'Variance', s: KPI_LABEL }, C5: { f: '=A5-B5', v: totalBudget - totalActual, s: money(KPI_VALUE) },
    D4: { v: '% used', s: KPI_LABEL }, D5: { f: '=IFERROR(B5/A5,0)', v: totalActual / totalBudget, s: pct(KPI_VALUE) },
    E4: { v: 'Alert at', s: KPI_LABEL }, E5: { v: 0.95, s: pct({ ...KPI_VALUE, ...INPUT }) },
    F4: { v: 'Status', s: KPI_LABEL }, F5: { f: '=IF(D5>E5,"Over threshold","On track")', s: KPI_VALUE },
    A8: { v: 'Department', s: HEAD }, B8: { v: 'Budget', s: HEAD }, C8: { v: 'Actual', s: HEAD },
    A14: { v: 'Category', s: HEAD }, B14: { v: 'Variance', s: HEAD },
  }
  departments.forEach((department, i) => {
    const r = 9 + i
    dash[`A${r}`] = department
    dash[`B${r}`] = { f: `=SUMIFS(Data!$C$2:$C$${last},Data!$A$2:$A$${last},A${r},Data!$F$2:$F$${last},1)`, v: deptBudget[i], s: money() }
    dash[`C${r}`] = { f: `=SUMIFS(Data!$D$2:$D$${last},Data!$A$2:$A$${last},A${r},Data!$F$2:$F$${last},1)`, v: deptActual[i], s: money() }
  })
  categories.forEach((category, i) => {
    const r = 15 + i
    dash[`A${r}`] = category
    dash[`B${r}`] = { f: `=SUMIFS(Data!$E$2:$E$${last},Data!$B$2:$B$${last},A${r},Data!$F$2:$F$${last},1)`, v: categoryVariance[i], s: money() }
  })
  const dashWidths = { 0: 110, 1: 110, 2: 110, 3: 110, 4: 110, 5: 130 }
  const chart1 = chart('budget-chart-dept', 'column', DASH, { startRow: 7, endRow: 11, startColumn: 0, endColumn: 2 }, 'Budget vs actual by department')
  const chart2 = chart('budget-chart-variance', 'bar', DASH, { startRow: 13, endRow: 16, startColumn: 0, endColumn: 1 }, 'Variance by category (under budget is positive)')
  const slicerAt = at(dashWidths, 3, 7)
  const left = { left: slicerAt.left + 232, top: slicerAt.top }
  const drawings = {
    [DASH]: {
      data: {
        'budget-chart-dept': floating(DASH, 'budget-chart-dept', 'sheet-chart', { spec: chart1 }, dashWidths, { left: left.left, top: left.top, width: 440, height: 260 }, 'Column chart comparing budget and actual spend for each department; follows the slicers.'),
        'budget-chart-variance': floating(DASH, 'budget-chart-variance', 'sheet-chart', { spec: chart2 }, dashWidths, { left: left.left, top: left.top + 272, width: 440, height: 220 }, 'Bar chart of the variance for each category, under budget shown as positive; follows the slicers.'),
        'budget-slicer-dept': floating(DASH, 'budget-slicer-dept', 'sheet-data-slicer', { slicer: slicer('budget-slicer-dept', 'Department', TABLE, undefined, { style: 'purple' }) }, dashWidths, { left: slicerAt.left + 12, top: slicerAt.top, width: 208, height: 170 }, 'Slicer that filters the spend table and the charts by department.'),
        'budget-slicer-category': floating(DASH, 'budget-slicer-category', 'sheet-data-slicer', { slicer: slicer('budget-slicer-category', 'Category', TABLE, undefined, { style: 'orange' }) }, dashWidths, { left: slicerAt.left + 12, top: slicerAt.top + 182, width: 208, height: 140 }, 'Slicer that filters the spend table and the charts by category.'),
      },
      order: ['budget-chart-dept', 'budget-chart-variance', 'budget-slicer-dept', 'budget-slicer-category'],
    },
  }
  const settings: DashboardSettings = { ...DEFAULT_SETTINGS, sheets: [DASH], inputCells: { [DASH]: [{ startRow: 4, endRow: 4, startColumn: 4, endColumn: 4 }] } }
  return workbook('Budget vs Actual', [sheet(DASH, 'Dashboard', dash, dashWidths), sheet(DATA, 'Data', data, { 0: 110 })], {
    SHEET_TABLE_PLUGIN: tableResource(DATA, TABLE, 'Budget', { startRow: 0, endRow: last - 1, startColumn: 0, endColumn: 5 }, ['Department', 'Category', 'Budget', 'Actual', 'Variance', 'Shown'].map((name) => ({ name }))),
    SHEET_DRAWING_PLUGIN: drawings,
    [DASHBOARD_RESOURCE]: settings,
  })
}

export interface DashboardTemplate {
  id: string
  title: string
  description: string
  build(): Partial<IWorkbookData>
}

export const DASHBOARD_TEMPLATES: DashboardTemplate[] = [
  { id: 'dashboard:sales', title: 'Sales dashboard', description: 'A sales table, KPI cells, revenue by month and by region, slicers for region and product.', build: salesDashboard },
  { id: 'dashboard:budget', title: 'Budget vs actual dashboard', description: 'Budget and actual spend by department and category, variance KPIs with an alert threshold input, two slicers.', build: budgetDashboard },
]
