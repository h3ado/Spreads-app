/**
 * The slicer runtime on a real headless Univer (sheets, tables, AutoFilter,
 * drawings): selections reaching tables, AutoFilters on other sheets and charts,
 * Report Connections, undo, and viewers whose slicer clicks stay local.
 */
import type { Injector, IWorkbookData } from '@univerjs/presets'
import { createUniver, ICommandService, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverDrawingPlugin } from '@univerjs/drawing'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetsFilterService, UniverSheetsFilterPlugin } from '@univerjs/sheets-filter'
import { TableManager, UniverSheetsTablePlugin } from '@univerjs/sheets-table'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, describe, expect, it } from 'vitest'
import { chartRowFilter } from '../../src/charts/row-filters'
import { UniverReplica } from '../../src/collab/replica'
import type { SlicerSpec } from '../../src/data/pivot/slicers'
import { SlicerRuntime } from '../../src/dashboard/slicers'

import '@univerjs/sheets/facade'

const UNIT = 'shared-doc1'
const regions = ['East', 'West', 'North', 'South', 'East', 'West']
const products = ['A', 'B', 'A', 'B', 'B', 'A']

function cells(rows: Array<Array<string | number>>) {
  const out: Record<number, Record<number, { v: string | number; t: number }>> = {}
  rows.forEach((row, r) => row.forEach((v, c) => {
    ;(out[r] ??= {})[c] = { v, t: typeof v === 'number' ? 2 : 1 }
  }))
  return out
}

function slicerDrawing(sheetId: string, id: string, spec: Partial<SlicerSpec>) {
  return {
    subUnitId: sheetId, unitId: UNIT, drawingId: id, drawingType: 8, componentKey: 'sheet-data-slicer', allowTransform: true,
    data: { slicer: { id, pivotIds: [], kind: 'list', selected: null, ...spec } },
    transform: { left: 600, top: 40, width: 180, height: 200, angle: 0, flipX: false, flipY: false },
    axisAlignSheetTransform: { from: { column: 7, columnOffset: 0, row: 1, rowOffset: 0 }, to: { column: 9, columnOffset: 0, row: 9, rowOffset: 0 } },
  }
}

function workbook(): Partial<IWorkbookData> {
  const data = [['Region', 'Product', 'Units'], ...regions.map((region, i) => [region, products[i], (i + 1) * 10])]
  const other = [['Region', 'Target'], ['East', 1], ['West', 2], ['North', 3], ['South', 4]]
  const chart = {
    subUnitId: 'dash', unitId: UNIT, drawingId: 'chart1', drawingType: 8, componentKey: 'sheet-chart', allowTransform: true,
    data: { spec: { version: 2, id: 'chart1', type: 'column', source: { sheetId: 'data', range: { startRow: 0, endRow: 6, startColumn: 1, endColumn: 2 } } } },
    transform: { left: 100, top: 100, width: 300, height: 200, angle: 0, flipX: false, flipY: false },
  }
  return {
    id: UNIT,
    name: 'Dashboard',
    sheetOrder: ['dash', 'data', 'other'],
    sheets: {
      dash: { id: 'dash', name: 'Dash', rowCount: 50, columnCount: 20 },
      data: { id: 'data', name: 'Data', rowCount: 50, columnCount: 20, cellData: cells(data) as never },
      other: { id: 'other', name: 'Other', rowCount: 50, columnCount: 20, cellData: cells(other) as never },
    },
    resources: [
      {
        name: 'SHEET_TABLE_PLUGIN',
        data: JSON.stringify({ data: { tables: [{ id: 'tbl', name: 'Sales', range: { startRow: 0, endRow: 6, startColumn: 0, endColumn: 2 }, options: { showHeader: true, showAutoFilter: true }, filters: { tableColumnFilterList: [] }, columns: ['Region', 'Product', 'Units'].map((name, i) => ({ id: `c${i}`, displayName: name, dataType: 'none', formula: '', meta: {}, style: {} })), meta: {} }], tableFilteredOutRows: [] } }),
      },
      { name: 'SHEET_FILTER_PLUGIN', data: JSON.stringify({ other: { ref: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 }, filterColumns: [], cachedFilteredOut: [] } }) },
      {
        name: 'SHEET_DRAWING_PLUGIN',
        data: JSON.stringify({
          dash: {
            data: {
              region: slicerDrawing('dash', 'region', { column: 'Region', source: { kind: 'table', tableId: 'tbl' } }),
              product: slicerDrawing('dash', 'product', { column: 'Product', source: { kind: 'table', tableId: 'tbl' } }),
              chart1: chart,
            },
            order: ['region', 'product', 'chart1'],
          },
        }),
      },
    ],
  }
}

interface Rig {
  injector: Injector
  runtime: SlicerRuntime
  viewer: { on: boolean }
  dispose(): void
}

function rig(): Rig {
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [UniverSheetsPlugin, UniverFormulaEnginePlugin, UniverDrawingPlugin, UniverSheetsDrawingPlugin, UniverSheetsFilterPlugin, UniverSheetsTablePlugin],
  })
  univerAPI.createWorkbook(workbook())
  const injector = univer.__getInjector()
  injector.get(IUniverInstanceService).focusUnit(UNIT)
  // The drawing commands end by refreshing the drawing transformer on screen; headless there is no renderer.
  injector.add([IRenderManagerService, { useValue: { getRenderUnitById: () => null } as unknown as IRenderManagerService }])
  const viewer = { on: false }
  const runtime = new SlicerRuntime({
    injector,
    activeUnitId: () => UNIT,
    isViewer: () => viewer.on,
    dataController: async () => null,
    peekDataController: () => null,
    notify: () => {},
  })
  runtime.loaded(UNIT)
  return { injector, runtime, viewer, dispose: () => { runtime.dispose(); univerAPI.dispose() } }
}

const tick = () => new Promise((resolve) => setTimeout(resolve, 5))

function tableHidden(injector: Injector): number[] {
  const table = injector.get(TableManager).getTable(UNIT, 'tbl')!
  return [...table.getTableFilters().getFilterOutRows()].sort((a, b) => a - b)
}

let current: Rig | null = null
afterEach(() => {
  current?.dispose()
  current = null
})

describe('slicer runtime', () => {
  it('filters its table, combines slicers, greys items, and follows undo and clear', async () => {
    const { injector, runtime } = (current = rig())
    expect(runtime.slicers().map((s) => s.id).sort()).toEqual(['product', 'region'])
    expect(runtime.setSelection('region', { selected: ['East', 'North'] })).toBe(true)
    await tick()
    // Rows 2 (West), 4 (South), 6 (West) are hidden.
    expect(tableHidden(injector)).toEqual([2, 4, 6])

    runtime.setSelection('product', { selected: ['B'] })
    await tick()
    expect(tableHidden(injector)).toEqual([1, 2, 3, 4, 6])
    // Products left by the region slicer: rows 1 (A), 3 (A), 5 (B): both have data. Regions left by product B: West, South, East.
    const regionItems = await runtime.items('region')
    expect(regionItems.items.map((i) => [i.label, i.hasData])).toEqual([['East', true], ['North', false], ['South', true], ['West', true]])

    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await tick()
    expect(runtime.slicer('product')?.spec.selected).toBeNull()
    expect(tableHidden(injector)).toEqual([2, 4, 6])

    runtime.setSelection('region', { selected: null })
    await tick()
    expect(tableHidden(injector)).toEqual([])
  })

  it('filters a chart in memory and an AutoFilter on another sheet through Report Connections', async () => {
    const { injector, runtime } = (current = rig())
    const keys = runtime.candidates('region').map((c) => c.key).sort()
    expect(keys).toEqual(['chart:chart1', 'range:other', 'table:tbl'])
    expect(runtime.candidates('region').find((c) => c.key === 'range:other')?.sheetName).toBe('Other')
    expect(runtime.setConnections('region', ['chart:chart1', 'range:other'])).toBe(true)
    runtime.setSelection('region', { selected: ['West'] })
    await tick()
    // The table is no longer connected: nothing hidden there.
    expect(tableHidden(injector)).toEqual([])
    // The chart plots rows 2 and 6 only (sheet rows of the Data sheet).
    expect([...(chartRowFilter('chart1') ?? [])].sort()).toEqual([1, 3, 4, 5])
    const filter = injector.get(SheetsFilterService).getFilterModel(UNIT, 'other')!
    expect(filter.getFilterColumn(0)?.getColumnData()).toEqual({ colId: 0, filters: { filters: ['West'] } })
    expect([...filter.filteredOutRows].sort()).toEqual([1, 3, 4])

    runtime.setSelection('region', { selected: null })
    await tick()
    expect(chartRowFilter('chart1')).toBeUndefined()
    expect(filter.getFilterColumn(0)).toBeFalsy()
  })

  it('keeps a viewer\'s slicer choices local: no shared mutation, nothing for collaborators', async () => {
    const { injector, runtime, viewer } = (current = rig())
    viewer.on = true
    const commands = injector.get(ICommandService)
    const seen: Array<{ id: string; onlyLocal: boolean }> = []
    const listener = commands.onCommandExecuted((info, options) => {
      if (info.type === 2) seen.push({ id: info.id, onlyLocal: !!options?.onlyLocal })
    })
    const sent: unknown[] = []
    const replica = new UniverReplica(injector, UNIT, { load: () => {} }, { onLocal: (muts) => sent.push(...muts) })

    expect(runtime.setSelection('region', { selected: ['South'] })).toBe(true)
    await tick()
    replica.flushBatch()
    expect(tableHidden(injector)).toEqual([1, 2, 3, 5, 6])
    expect(runtime.slicer('region')?.spec.selected).toEqual(['South'])
    expect(runtime.slicer('region')?.stored.selected).toBeNull()
    expect(runtime.isLocal('region')).toBe(true)
    expect(seen.length).toBeGreaterThan(0)
    expect(seen.every((m) => m.onlyLocal)).toBe(true)
    expect(seen.some((m) => m.id === 'sheet.mutation.set-drawing-apply')).toBe(false)
    expect(sent).toEqual([])
    // Viewers cannot change what a slicer is connected to.
    expect(runtime.update('region', { title: 'x' })).toBe(false)

    runtime.resetOverlay()
    await tick()
    expect(tableHidden(injector)).toEqual([])
    expect(runtime.isLocal('region')).toBe(false)
    listener.dispose()
    replica.dispose()
  })
})
