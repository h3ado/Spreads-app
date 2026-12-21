/**
 * Writes a portfolio tracker (./plan.ts) into the open workbook as ONE undo step named
 * "Insert portfolio <name>": the Holdings, Portfolio and (optional) Performance sheets, their
 * cells, the Pf_* names, red highlights on failing checks, the lots table with a filter, the
 * Buy/Sell list on Side and the weights pie chart. Tables, lists, conditional formats and charts
 * are added only where those features run (not in the headless test engine).
 *
 * No UI imports: runs headless (tests/finance/portfolio.test.ts). Holds no workbook state of its
 * own: everything lives in cells, names and the usual feature resources.
 */
import type { FUniver, IDisposable, IMutationInfo, IWorksheetData } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, type ISetRangeValuesMutationParams, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import { columnLabel } from '../../audit/formula/parse'
import { WORKBOOK_SCOPE } from '../../audit/names/logic'
import { CHART_COMPONENT_KEY } from '../../charts/catalog'
import { createSpec, type ChartSpec } from '../../charts/model'
import { ADD_TABLE_MUTATION, DELETE_TABLE_MUTATION, tableManager } from '../../connections/sheet'
import { nameUndoEntry } from '../../history/undo/recorder'
import { CHECK_FAIL_STYLE, freeNames, injectorOf, newSheetId, workbookOf } from '../templates/valuation-kit'
import { lotsOf, NAME_STEMS, planPortfolio, portfolioOptionsProblem, type PortfolioOptions, type PortfolioPlan, undoLabel } from './plan'

export interface PortfolioModel {
  unitId: string
  sheets: { holdings: { id: string; name: string }; portfolio: { id: string; name: string }; performance: { id: string; name: string } | null }
  /** Defined names by key: weights, rows, totals, value, oversold (+ totalReturn, volatility, sharpe, maxDrawdown, beta). */
  names: Record<string, string>
  tableId: string | null
  chartId: string | null
  lots: number
  plan: PortfolioPlan
}

const SET_NAME_MUTATION = 'formula.mutation.set-defined-name'
const REMOVE_NAME_MUTATION = 'formula.mutation.remove-defined-name'
const ADD_CF_MUTATION = 'sheet.mutation.add-conditional-rule'
const DELETE_CF_MUTATION = 'sheet.mutation.delete-conditional-rule'
const ROW_HEADER = 46
const COLUMN_HEADER = 20

let runs = 0

/** The weights pie: tickers (with their header) and market values, Ctrl-select style. */
export function weightsChartSpec(id: string, sheetId: string, plan: PortfolioPlan, title: string): ChartSpec {
  const { categories, values } = plan.chart
  const base = createSpec({ id, type: 'pie', source: { sheetId, range: { startRow: categories.startRow, endRow: categories.endRow, startColumn: categories.column, endColumn: categories.column } } })
  return {
    ...base,
    title,
    headers: true,
    categories: true,
    orientation: 'columns',
    dataLabels: true,
    legend: { show: true, position: 'right' },
    extraRanges: [{ startRow: values.startRow, endRow: values.endRow, startColumn: values.column, endColumn: values.column }],
  }
}

export async function buildPortfolio(api: FUniver, options: PortfolioOptions): Promise<PortfolioModel> {
  const problem = portfolioOptionsProblem(options)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const commands = injector.get(ICommandService)
  const undo = injector.get(IUndoRedoService)
  const run = ++runs
  const runId = `${Date.now().toString(36)}${run}`
  const free = freeNames(injector, workbook, { holdings: 'Holdings', portfolio: 'Portfolio', performance: 'Performance' }, NAME_STEMS)
  const plan = planPortfolio(options, free.sheetNames as { holdings: string; portfolio: string; performance: string }, free.suffix)
  const sheetIds: Record<string, string> = { holdings: newSheetId('pf', 'holdings'), portfolio: newSheetId('pf', 'portfolio'), performance: newSheetId('pf', 'performance') }
  const name = options.name.trim()

  let group: IDisposable | null = null
  try {
    group = undo.beginUndoRedoGroup(unitId, `portfolio-${run}`, 'append')
  } catch {
    group = null // inside an outer group (an AI proposal): join it
  }
  let first = true
  const push = (redos: IMutationInfo[], undos: IMutationInfo[]) => {
    for (const redo of redos) if (!commands.syncExecuteCommand(redo.id, redo.params)) throw new Error('The portfolio could not be written (is the workbook protected?).')
    const item = { unitID: unitId, undoMutations: undos, redoMutations: redos }
    undo.pushUndoRedo(item)
    if (first) nameUndoEntry(item, undoLabel(name))
    first = false
  }
  let tableId: string | null = null
  let chartId: string | null = null
  try {
    let index = workbook.getSheets().length
    for (const sheet of plan.sheets) {
      const snapshot = mergeWorksheetSnapshotWithDefault({
        id: sheetIds[sheet.key],
        name: sheet.name,
        rowCount: sheet.rowCount,
        columnCount: sheet.columnCount,
        columnData: Object.fromEntries(Object.entries(sheet.widths).map(([c, w]) => [c, { w }])),
        rowData: Object.fromEntries(Object.entries(sheet.heights).map(([r, h]) => [r, { h }])),
        freeze: { xSplit: sheet.freeze.columns, ySplit: sheet.freeze.rows, startRow: sheet.freeze.rows, startColumn: sheet.freeze.columns },
        showGridlines: 1,
      } as Partial<IWorksheetData>)
      const params = { unitId, index: index++, sheet: snapshot }
      push([{ id: InsertSheetMutation.id, params }], [{ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(injector, params) }])
    }
    for (const sheet of plan.sheets) {
      const params: ISetRangeValuesMutationParams = { unitId, subUnitId: sheetIds[sheet.key], cellValue: sheet.cells as ISetRangeValuesMutationParams['cellValue'] }
      const undoParams = injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
      push([{ id: SetRangeValuesMutation.id, params }], [{ id: SetRangeValuesMutation.id, params: undoParams }])
    }
    for (const def of plan.names) {
      const params = { unitId, id: `pf-name-${runId}-${Math.random().toString(36).slice(2, 10)}`, name: def.name, formulaOrRefString: def.ref, localSheetId: WORKBOOK_SCOPE, comment: def.comment, hidden: false }
      push([{ id: SET_NAME_MUTATION, params }], [{ id: REMOVE_NAME_MUTATION, params }])
    }
    // Red when a check fails (only where conditional formatting is installed: not headless).
    if (commands.hasCommand(ADD_CF_MUTATION)) {
      plan.highlights.forEach((h, i) => {
        const subUnitId = sheetIds[h.sheet]
        const cfId = `pf-cf-${runId}-${i}`
        const rule = {
          cfId,
          ranges: [{ startRow: h.startRow, endRow: h.endRow, startColumn: h.startColumn, endColumn: h.endColumn }],
          stopIfTrue: false,
          rule: h.when === 'nonzero'
            ? { type: 'highlightCell', subType: 'number', operator: 'notEqual', value: 0, style: CHECK_FAIL_STYLE }
            : { type: 'highlightCell', subType: 'formula', value: `=${columnLabel(h.startColumn)}${h.startRow + 1}=FALSE`, style: CHECK_FAIL_STYLE },
        }
        push([{ id: ADD_CF_MUTATION, params: { unitId, subUnitId, rule } }], [{ id: DELETE_CF_MUTATION, params: { unitId, subUnitId, cfId } }])
      })
    }
    // The lots as an Excel-style table with a filter (only where tables run).
    const manager = tableManager(injector)
    if (manager && commands.hasCommand(ADD_TABLE_MUTATION)) {
      tableId = `pf-table-${runId}`
      const t = plan.table
      const params = {
        unitId, subUnitId: sheetIds.holdings, tableId, name: manager.getUniqueTableName(unitId, 'Lots'),
        range: { startRow: t.startRow, endRow: t.endRow, startColumn: t.startColumn, endColumn: t.endColumn }, header: t.header, options: { showAutoFilter: true },
      }
      push([{ id: ADD_TABLE_MUTATION, params }], [{ id: DELETE_TABLE_MUTATION, params: { unitId, subUnitId: sheetIds.holdings, tableId } }])
    }
    // Side: a Buy/Sell drop-down, through the facade (only where data validation is loaded).
    const facade = api as unknown as { newDataValidation?: () => { requireValueInList(values: string[], multiple?: boolean, dropdown?: boolean): { setOptions(o: object): { build(): unknown } } } }
    const holdings = api.getWorkbook(unitId)?.getSheetBySheetId(sheetIds.holdings)
    if (facade.newDataValidation && holdings) {
      const v = plan.sideList
      const range = holdings.getRange(v.startRow, v.column, v.endRow - v.startRow + 1, 1) as unknown as { setDataValidation?: (rule: unknown) => unknown }
      if (range.setDataValidation) {
        const rule = facade.newDataValidation().requireValueInList(v.values, false, true).setOptions({ allowBlank: true, showErrorMessage: true, error: 'Choose Buy or Sell.' }).build()
        await range.setDataValidation(rule)
      }
    }
    // The weights chart: a live pie over the tickers and their market values (not headless).
    const portfolio = api.getWorkbook(unitId)?.getSheetBySheetId(sheetIds.portfolio)
    const add = portfolio ? (portfolio as unknown as { addFloatDomToPosition?: (layer: object, id?: string) => unknown }).addFloatDomToPosition : undefined
    if (portfolio && typeof add === 'function') {
      const id = `pf-chart-${runId}`
      const title = `${name}: weights by market value`
      const spec = weightsChartSpec(id, sheetIds.portfolio, plan, title)
      const sheet = portfolio.getSheet()
      let x = ROW_HEADER
      for (let c = 0; c < plan.chart.anchor.column; c++) x += sheet.getColumnWidth(c)
      let y = COLUMN_HEADER
      for (let r = 0; r < plan.chart.anchor.row; r++) y += sheet.getRowHeight(r)
      const tickers = [...new Set(lotsOf(options).map((l) => l.ticker.toUpperCase()))].sort()
      const altText = `${title} (pie chart): the share of each ticker${tickers.length ? ` (${tickers.slice(0, 8).join(', ')}${tickers.length > 8 ? '…' : ''})` : ''} in the portfolio’s market value. It follows the Portfolio sheet as lots and prices change.`
      const added = add.call(portfolio, {
        componentKey: CHART_COMPONENT_KEY,
        initPosition: { startX: x + 4, endX: x + 4 + 520, startY: y + 4, endY: y + 4 + 320 },
        data: { spec, altText },
        allowTransform: true,
      }, id)
      if (added) chartId = id
    }
    commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetIds[plan.activeSheet] })
  } finally {
    group?.dispose()
  }
  const sheet = (key: 'holdings' | 'portfolio' | 'performance') => {
    const planned = plan.sheets.find((s) => s.key === key)
    return planned ? { id: sheetIds[key], name: planned.name } : null
  }
  return {
    unitId,
    sheets: { holdings: sheet('holdings')!, portfolio: sheet('portfolio')!, performance: sheet('performance') },
    names: Object.fromEntries(plan.names.map((n) => [n.key, n.name])),
    tableId,
    chartId,
    lots: lotsOf(options).length,
    plan,
  }
}
