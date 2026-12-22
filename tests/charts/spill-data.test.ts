/**
 * A chart over a dynamic array reads the spilled values. A cell inside a spill holds nothing
 * itself: the formula engine keeps the values (FormulaDataModel), and the chart used to read
 * the raw cells only, so a chart of FILTER, SORT or SEQUENCE results drew nothing.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { createUniver, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverDrawingPlugin } from '@univerjs/drawing'
import { FormulaDataModel, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, beforeAll, describe, expect, it } from 'vitest'

import '@univerjs/sheets/facade'

const UNIT = 'spills'

beforeAll(() => {
  // The controller listens for keys on the window; headless there is none.
  const g = globalThis as unknown as { window?: unknown; requestAnimationFrame?: unknown; cancelAnimationFrame?: unknown }
  g.window ??= { addEventListener() {}, removeEventListener() {} }
  g.requestAnimationFrame ??= (fn: () => void) => setTimeout(fn, 0)
  g.cancelAnimationFrame ??= (id: number) => clearTimeout(id)
})

const SOURCE = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }

function workbook(): Partial<IWorkbookData> {
  const spec = { version: 3, id: 'c1', type: 'line', title: 'Spilled', source: { sheetId: 'a', range: SOURCE } }
  return {
    id: UNIT,
    sheetOrder: ['a'],
    sheets: {
      a: {
        id: 'a', name: 'A', rowCount: 20, columnCount: 10,
        cellData: {
          0: { 0: { v: 'Day', t: 1 }, 1: { v: 'Close', t: 2 }, 2: { v: 'Average', t: 1 } },
          // Column B is typed in; column C is one formula in C2 that spills to C5. Its first two results are "" (a warm-up).
          1: { 0: { v: 'Mon', t: 1 }, 1: { v: 10, t: 2 }, 2: { f: '=IFERROR(TA.SMA(B2:B5,3),"")', v: '', t: 1 } },
          2: { 0: { v: 'Tue', t: 1 }, 1: { v: 20, t: 2 } },
          3: { 0: { v: 'Wed', t: 1 }, 1: { v: 30, t: 2 } },
          4: { 0: { v: 'Thu', t: 1 }, 1: { v: 40, t: 2 } },
        },
      },
    },
    resources: [{
      name: 'SHEET_DRAWING_PLUGIN',
      data: JSON.stringify({ a: { data: { c1: { subUnitId: 'a', unitId: UNIT, drawingId: 'c1', drawingType: 8, componentKey: 'sheet-chart', allowTransform: true, data: { spec }, transform: { left: 100, top: 100, width: 300, height: 200, angle: 0, flipX: false, flipY: false } } }, order: ['c1'] } }),
    }],
  }
}

let dispose: (() => void) | null = null
afterEach(() => {
  dispose?.()
  dispose = null
})

async function rig() {
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [UniverSheetsPlugin, UniverFormulaEnginePlugin, UniverDrawingPlugin, UniverSheetsDrawingPlugin],
  })
  univerAPI.createWorkbook(workbook())
  const injector = univer.__getInjector()
  injector.get(IUniverInstanceService).focusUnit(UNIT)
  injector.add([IRenderManagerService, { useValue: { getRenderUnitById: () => null } as unknown as IRenderManagerService }])
  const { ChartController } = await import('../../src/charts/controller')
  const controller = new ChartController(univer, univerAPI)
  dispose = () => {
    controller.dispose()
    univerAPI.dispose()
  }
  return { controller, model: injector.get(FormulaDataModel) }
}

describe('charts over dynamic arrays', () => {
  // One headless Univer per file (the chart controller's imports need a renderer), so one test.
  it('plots the values a formula spills, with gaps where it spills blanks, and keeps typed cells', async () => {
    const { controller, model } = await rig()
    const spec = controller.charts(UNIT)[0].spec
    // Before the engine has any spill: the Average column is empty and is not a series.
    expect(controller.getData(UNIT, spec).table.series.map((s) => s.name)).toEqual(['Close'])

    // What the engine holds after calculating C2: the spill range and each cell's value.
    model.setArrayFormulaRange({ [UNIT]: { a: { 1: { 2: { startRow: 1, endRow: 4, startColumn: 2, endColumn: 2 } } } } })
    model.setArrayFormulaCellData({ [UNIT]: { a: { 1: { 2: { v: '', t: 1 } }, 2: { 2: { v: '', t: 1 } }, 3: { 2: { v: 20, t: 2 } }, 4: { 2: { v: 30, t: 2 } } } } })
    controller.forget('c1')
    const table = controller.getData(UNIT, spec).table
    expect(table.categories).toEqual(['Mon', 'Tue', 'Wed', 'Thu'])
    expect(table.series.map((s) => s.name)).toEqual(['Close', 'Average'])
    expect(table.series[0].values).toEqual([10, 20, 30, 40])
    expect(table.series[1].values).toEqual([null, null, 20, 30])

    // A spill record under a typed cell (B3 holds 20) must not replace what the cell says.
    model.setArrayFormulaCellData({ [UNIT]: { a: { 2: { 1: { v: 999, t: 2 } }, 3: { 2: { v: 20, t: 2 } }, 4: { 2: { v: 30, t: 2 } } } } })
    controller.forget('c1')
    expect(controller.getData(UNIT, spec).table.series[0].values).toEqual([10, 20, 30, 40])
  })
})
