/**
 * The checker on a real headless Univer: the snapshot it builds from the live
 * workbook, and each quick fix as one undo step.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { createUniver, ICommandService, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverDrawingPlugin } from '@univerjs/drawing'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsDrawingPlugin } from '@univerjs/sheets-drawing'
import { UniverSheetsTablePlugin } from '@univerjs/sheets-table'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, describe, expect, it } from 'vitest'
import { AccessibilityRuntime, snapshotOf, summaryText } from '../../src/a11y/runtime'
import { checkWorkbook } from '../../src/a11y/rules'

import '@univerjs/sheets/facade'

const UNIT = 'a11y-book'

function workbook(): Partial<IWorkbookData> {
  const chart = {
    subUnitId: 'main', unitId: UNIT, drawingId: 'chart1', drawingType: 8, componentKey: 'sheet-chart', allowTransform: true,
    data: { spec: { version: 2, id: 'chart1', type: 'column', title: 'Revenue', source: { sheetId: 'main', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 } } } },
    transform: { left: 300, top: 40, width: 300, height: 200, angle: 0, flipX: false, flipY: false },
  }
  return {
    id: UNIT,
    name: 'Book',
    sheetOrder: ['main', 'other'],
    styles: { faint: { cl: { rgb: '#aaaaaa' } } },
    sheets: {
      main: {
        id: 'main', name: 'Sheet1', rowCount: 50, columnCount: 20,
        cellData: { 0: { 0: { v: 'Month', t: 1 }, 1: { v: 'Revenue', t: 1 } }, 1: { 0: { v: 'Jan', t: 1, s: 'faint' }, 1: { v: 10, t: 2 } }, 5: { 0: { v: 'Merged title', t: 1 } } } as never,
        mergeData: [{ startRow: 5, endRow: 5, startColumn: 0, endColumn: 2 }],
      },
      other: { id: 'other', name: 'Notes', rowCount: 20, columnCount: 5, cellData: { 0: { 0: { v: 'x', t: 1 } } } as never },
    },
    resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ main: { data: { chart1: chart }, order: ['chart1'] } }) }],
  }
}

function rig() {
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [UniverSheetsPlugin, UniverFormulaEnginePlugin, UniverDrawingPlugin, UniverSheetsDrawingPlugin, UniverSheetsTablePlugin],
  })
  univerAPI.createWorkbook(workbook())
  const injector = univer.__getInjector()
  injector.get(IUniverInstanceService).focusUnit(UNIT)
  injector.add([IRenderManagerService, { useValue: { getRenderUnitById: () => null } as unknown as IRenderManagerService }])
  const said: string[] = []
  const runtime = new AccessibilityRuntime({ univer, univerAPI }, { say: (text) => said.push(text), onResult: () => {} })
  const undo = () => injector.get(ICommandService).executeCommand('univer.command.undo')
  return { univer, univerAPI, runtime, said, undo, dispose: () => { runtime.dispose(); univerAPI.dispose() } }
}

let current: ReturnType<typeof rig> | null = null
afterEach(() => {
  current?.dispose()
  current = null
})

const rules = (r: ReturnType<typeof rig>) => r.runtime.runNow()!.issues.map((i) => i.rule)

describe('checker on the live workbook', () => {
  it('builds a snapshot the rules read: cells, styles, merges, drawings', () => {
    const r = (current = rig())
    const snapshot = snapshotOf({ univer: r.univer, univerAPI: r.univerAPI })!
    expect(snapshot.sheetOrder).toEqual(['main', 'other'])
    const result = checkWorkbook(snapshot)
    expect(result.issues.map((i) => `${i.rule}:${i.target}`)).toEqual(['alt-text:Revenue', 'merged-cells:A6:C6', 'contrast:A2', 'sheet-name:Sheet1'])
    expect(summaryText(result)).toBe('1 error, 2 warnings, 1 tip')
  })

  it('adds alt text to a chart as one undo step', async () => {
    const r = (current = rig())
    const issue = r.runtime.runNow()!.issues.find((i) => i.rule === 'alt-text')!
    expect(r.runtime.setAltText(issue, '  Revenue rose from January to March  ')).toBe(true)
    expect(r.runtime.altText(issue)).toBe('Revenue rose from January to March')
    expect(rules(r)).not.toContain('alt-text')
    expect(r.said.at(-1)).toMatch(/^Alternative text added\./)
    await r.undo()
    expect(rules(r)).toContain('alt-text')
    // Decorative also clears it.
    expect(r.runtime.setAltText(issue, '', true)).toBe(true)
    expect(rules(r)).not.toContain('alt-text')
  })

  it('unmerges, renames a sheet and uses the suggested colour, each undoable', async () => {
    const r = (current = rig())
    let issues = r.runtime.runNow()!.issues
    r.runtime.unmerge(issues.find((i) => i.rule === 'merged-cells')!)
    expect(rules(r)).not.toContain('merged-cells')
    await r.undo()
    expect(rules(r)).toContain('merged-cells')

    issues = r.runtime.runNow()!.issues
    const sheetIssue = issues.find((i) => i.rule === 'sheet-name')!
    expect(r.runtime.renameSheet(sheetIssue, 'Notes')).toBe('Another sheet has that name.')
    expect(r.runtime.renameSheet(sheetIssue, 'Bad/name')).toMatch(/up to 31 characters/)
    expect(r.runtime.renameSheet(sheetIssue, 'Revenue')).toBeNull()
    expect(r.univerAPI.getActiveWorkbook()!.getSheetBySheetId('main')!.getSheetName()).toBe('Revenue')
    expect(rules(r)).not.toContain('sheet-name')
    await r.undo()
    expect(r.univerAPI.getActiveWorkbook()!.getSheetBySheetId('main')!.getSheetName()).toBe('Sheet1')

    issues = r.runtime.runNow()!.issues
    const contrast = issues.find((i) => i.rule === 'contrast')!
    expect(contrast.fix?.kind).toBe('fontColor')
    r.runtime.setFontColor(contrast, (contrast.fix as { color: string }).color)
    expect(rules(r)).not.toContain('contrast')
    await r.undo()
    expect(rules(r)).toContain('contrast')
  })
})
