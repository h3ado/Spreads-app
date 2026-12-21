/**
 * Applying a chart style to many charts on a real headless Univer: one undo step for
 * charts on several sheets, only the look changes, and undo/redo restore it all.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { createUniver, IUndoRedoService, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverDrawingPlugin } from '@univerjs/drawing'
import { IRenderManagerService } from '@univerjs/engine-render'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, beforeAll, describe, expect, it } from 'vitest'
import { builtInStyle } from '../../src/charts/styles/model'

import '@univerjs/sheets/facade'

// One headless Univer per file: the chart controller's imports add facade parts that need a renderer.
const UNIT = 'book'

beforeAll(() => {
  // The controller listens for keys on the window; headless there is none.
  const g = globalThis as unknown as { window?: unknown; requestAnimationFrame?: unknown; cancelAnimationFrame?: unknown }
  g.window ??= { addEventListener() {}, removeEventListener() {} }
  g.requestAnimationFrame ??= (fn: () => void) => setTimeout(fn, 0)
  g.cancelAnimationFrame ??= (id: number) => clearTimeout(id)
})

function chart(sheet: string, id: string, extra: Record<string, unknown> = {}) {
  return {
    subUnitId: sheet, unitId: UNIT, drawingId: id, drawingType: 8, componentKey: 'sheet-chart', allowTransform: true,
    data: { spec: { version: 2, id, type: 'column', title: `Chart ${id}`, source: { sheetId: 'a', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 } }, ...extra } },
    transform: { left: 100, top: 100, width: 300, height: 200, angle: 0, flipX: false, flipY: false },
  }
}

function workbook(): Partial<IWorkbookData> {
  return {
    id: UNIT,
    sheetOrder: ['a', 'b'],
    sheets: { a: { id: 'a', name: 'A', rowCount: 20, columnCount: 10 }, b: { id: 'b', name: 'B', rowCount: 20, columnCount: 10 } },
    resources: [{
      name: 'SHEET_DRAWING_PLUGIN',
      data: JSON.stringify({
        a: { data: { c1: chart('a', 'c1'), c2: chart('a', 'c2', { palette: 'aqua' }) }, order: ['c1', 'c2'] },
        b: { data: { c3: chart('b', 'c3') }, order: ['c3'] },
      }),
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
  return { controller, univerAPI, undo: injector.get(IUndoRedoService) }
}

describe('applying a style to many charts', () => {
  it('styles every chart in the workbook in one undo step, and undo puts them all back', async () => {
    const { controller, univerAPI, undo } = await rig()
    const terminal = builtInStyle('terminal')!
    const before = controller.charts(UNIT).map((c) => c.spec)
    expect(controller.chartIdsIn('workbook').sort()).toEqual(['c1', 'c2', 'c3'])
    expect(controller.chartIdsIn({ sheetId: 'a' }).sort()).toEqual(['c1', 'c2'])

    const undoCount = () => (undo as unknown as { _undoStacks: Map<string, unknown[]> })._undoStacks.get(UNIT)?.length ?? 0
    const steps = undoCount()
    expect(controller.applyChartStyle(controller.chartIdsIn('workbook'), terminal, { label: 'Chart style: Terminal' })).toBe(3)
    expect(undoCount()).toBe(steps + 1)

    const after = controller.charts(UNIT).map((c) => c.spec)
    expect(after.map((s) => s.style?.id)).toEqual(['terminal', 'terminal', 'terminal'])
    // Only the look changed.
    after.forEach((spec, i) => {
      expect(spec.type).toBe(before[i].type)
      expect(spec.source).toEqual(before[i].source)
      expect(spec.title).toBe(before[i].title)
      expect(spec.series).toEqual(before[i].series)
    })

    await univerAPI.undo()
    expect(controller.charts(UNIT).map((c) => c.spec.style?.id)).toEqual(before.map((s) => s.style?.id))
    expect(controller.charts(UNIT).map((c) => c.spec.style?.values.palette[0])).toEqual(['#257de0', '#00b894', '#257de0'])

    await univerAPI.redo()
    expect(controller.charts(UNIT).map((c) => c.spec.style?.id)).toEqual(['terminal', 'terminal', 'terminal'])

    // Charts that already have the style: nothing to do, and no empty undo step.
    const now = undoCount()
    expect(controller.applyChartStyle(controller.chartIdsIn({ sheetId: 'a' }), terminal)).toBe(0)
    expect(undoCount()).toBe(now)
  })
})
