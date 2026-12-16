/**
 * The assistant's access to the app's other features, through their controllers'
 * public methods. Each feature loads lazily; a tool that needs one that has not
 * loaded yet starts it the way its menu would, or says it is unavailable.
 */
import type { FUniver, ICommandService } from '@univerjs/presets'
import { getController as getAudit } from '../audit/current'
import { chartAltText, withChartAltText } from '../charts/alt-text'
import type { ChartType } from '../charts/catalog'
import { getController as getCharts } from '../charts/current'
import { getController as getData } from '../data/current'
import type { Aggregate } from '../data/pivot/model'
import { getQueryController } from '../query/current'
import type { Features, SheetRange } from './tools/features'
import { ToolError } from './tools/workbook'
import { formatRange } from './a1'

async function waitFor<T>(get: () => T | null | undefined, timeoutMs = 8000): Promise<T | null> {
  const start = Date.now()
  for (;;) {
    const value = get()
    if (value) return value
    if (Date.now() - start > timeoutMs) return null
    await new Promise((resolve) => setTimeout(resolve, 50))
  }
}

/**
 * `restorePanel` brings the assistant back after a feature opened its own side panel in its place
 * (inserting a chart opens the chart editor; a pivot opens its field list).
 */
export function appFeatures(api: FUniver, commands: ICommandService, restorePanel: () => void = () => {}): Features {
  const unitId = () => api.getActiveWorkbook()?.getId() ?? ''

  const dataController = async () => {
    if (!getData()) {
      // Starts the data feature without opening any panel (there are no pivots to refresh yet).
      await commands.executeCommand('sheet-data.refresh-all')
    }
    const controller = await waitFor(getData)
    if (!controller) throw new ToolError('The data feature could not be started.')
    return controller
  }

  const selectRange = (range: SheetRange) => {
    const workbook = api.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(range.sheetId)
    if (!workbook || !sheet) throw new ToolError('That sheet no longer exists.')
    workbook.setActiveSheet(sheet)
    workbook.setActiveRange(sheet.getRange(range.startRow, range.startColumn, range.endRow - range.startRow + 1, range.endColumn - range.startColumn + 1))
  }

  return {
    charts() {
      return (getCharts()?.charts(unitId()) ?? []).map((chart) => ({
        sheetId: chart.sheetId,
        type: chart.spec.type,
        title: chart.spec.title ?? '',
        source: { sheetId: chart.spec.source.sheetId, ...chart.spec.source.range },
      }))
    },
    pivots() {
      return (getData()?.pivots.list(unitId()) ?? []).map((def) => ({ sheetId: def.anchor.sheetId, name: def.name, row: def.anchor.row, column: def.anchor.column }))
    },
    tables() {
      // Univer's formatted tables are not listed yet.
      return []
    },
    async dataTables() {
      // The data feature loads itself whenever a workbook holds data tables, so none loaded means none exist.
      return (getData()?.tables(unitId()) ?? []).map(({ table }) => ({ name: table.name, rowCount: table.rowCount, columns: table.columns.map((c) => ({ name: c.name, type: c.type })) }))
    },
    async dataModel() {
      const model = getData()?.model.describe(unitId())
      return model && (model.relationships.length || model.measures.length || model.tables.some((table) => table.columns.some((column) => column.calculated))) ? model : null
    },
    async query(sql, limit) {
      const controller = getData()
      if (!controller || !controller.tables(unitId()).length) throw new ToolError('This workbook has no data tables.')
      const { columns, rows } = await controller.select(sql, limit)
      return { columns: columns.map((c) => c.name), rows }
    },
    async related(cell, direction, allLevels) {
      const audit = getAudit() ?? await waitFor(getAudit, 3000)
      if (!audit) throw new ToolError('Formula auditing is still loading; try again in a moment.')
      return audit.trace.related({ ...cell, unitId: unitId() }, direction, allLevels)
    },
    async evaluateSteps(ref) {
      const audit = getAudit() ?? await waitFor(getAudit, 3000)
      if (!audit) throw new ToolError('Formula auditing is still loading; try again in a moment.')
      const { steps, text } = await audit.api.evaluateSteps(ref)
      return { steps, text }
    },
    async createChart(type, source, title) {
      // A chart is inserted for the selection, so select the source first, as a user would.
      selectRange(source)
      let controller = getCharts()
      let id: string | null = null
      // Alt text for the accessibility checker (src/charts/alt-text.ts).
      const sheetName = api.getActiveWorkbook()?.getSheetBySheetId(source.sheetId)?.getSheetName() ?? null
      const altText = chartAltText(type as ChartType, title ?? '', `the data in ${formatRange({ ...source, sheet: sheetName })}.`)
      await withChartAltText(altText, async () => {
        if (controller) id = controller.insertChart({ type: type as ChartType })
        else {
          // The chart chunk is not loaded yet: the menu command loads it and inserts the chart.
          await commands.executeCommand(`sheet-chart.ribbon.${type}`)
          controller = await waitFor(getCharts)
          const charts = await waitFor(() => controller?.charts(unitId()).at(-1))
          id = charts?.id ?? null
        }
      })
      if (!controller || !id) throw new ToolError('The chart could not be inserted.')
      if (title) controller.updateChart(id, { title })
      controller.closeEditor()
      restorePanel()
      return id
    },
    async createPivot(request) {
      const controller = await dataController()
      const id = await controller.pivots.create(
        { kind: 'range', sheetId: request.source.sheetId, range: { startRow: request.source.startRow, endRow: request.source.endRow, startColumn: request.source.startColumn, endColumn: request.source.endColumn } },
        request.destination ?? undefined,
        {
          rows: request.rows.map((column) => ({ column })),
          columns: request.columns.map((column) => ({ column })),
          values: request.values.map((v) => ({ column: v.column, aggregate: v.aggregate as Aggregate })),
        },
      )
      if (!id) throw new ToolError('The pivot table could not be created.')
      restorePanel()
      return `pivot ${id}`
    },
    queries() {
      return getQueryController()
    },
  }
}
