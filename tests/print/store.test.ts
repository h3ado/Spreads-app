import type { Injector, IWorkbookData } from '@univerjs/presets'
import { CommandType, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import type { PrintResource } from '../../src/io/xlsx/print'
import { fitTo, insertBreak, removeBreak } from '../../src/print/edits'
import { liveMetrics } from '../../src/print/metrics'
import { normalizeSettings } from '../../src/print/model'
import { paginate } from '../../src/print/paginate'
import { PRINT_RESOURCE, PrintStore, SET_PRINT_SETTINGS_MUTATION } from '../../src/print/store'
import { exportWorkbook, importBytes } from '../io/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const workbookData = (): Partial<IWorkbookData> => ({
  id: 'book',
  name: 'Book',
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: { id: 's1', name: 'Report', rowCount: 200, columnCount: 20 },
    s2: { id: 's2', name: 'Other', rowCount: 50, columnCount: 10 },
  },
})

describe('print settings store', () => {
  let engine: HeadlessEngine
  let injector: Injector
  let store: PrintStore
  let dirty: boolean
  let off: { dispose(): void }

  beforeEach(() => {
    engine = createHeadlessEngine({ workbook: workbookData() })
    injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    store = new PrintStore(injector)
    dirty = false
    // The same test the app shell uses to mark a document unsaved (src/app/App.tsx).
    const api = engine.univerAPI
    off = api.addEvent(api.Event.CommandExecuted, ({ type, params, options }) => {
      if (type !== CommandType.MUTATION || options?.onlyLocal) return
      if ((params as { unitId?: string } | undefined)?.unitId === 'book') dirty = true
    })
  })

  afterEach(() => {
    off.dispose()
    store.dispose()
    engine.dispose()
  })

  it('applies a change as a mutation that marks the workbook unsaved', () => {
    expect(store.update('book', 's1', { orientation: 'landscape', gridLines: true })).toBe(true)
    expect(store.settings('book', 's1')).toEqual({ orientation: 'landscape', gridLines: true })
    expect(dirty).toBe(true)
  })

  it('records nothing when nothing changes', () => {
    store.update('book', 's1', { orientation: 'landscape' })
    dirty = false
    expect(store.update('book', 's1', { orientation: 'landscape' })).toBe(false)
    expect(store.update('book', 's2', { orientation: 'portrait', scale: 100 })).toBe(false)
    expect(dirty).toBe(false)
  })

  it('undoes and redoes each change', async () => {
    store.update('book', 's1', { margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 } })
    store.update('book', 's1', (current) => insertBreak(current, 30, 0))
    expect(store.settings('book', 's1').rowBreaks).toEqual([30])
    await engine.univerAPI.undo()
    expect(store.settings('book', 's1').rowBreaks).toBeUndefined()
    expect(store.settings('book', 's1').margins?.left).toBe(1)
    await engine.univerAPI.undo()
    expect(store.settings('book', 's1')).toEqual({})
    await engine.univerAPI.redo()
    await engine.univerAPI.redo()
    expect(store.settings('book', 's1').rowBreaks).toEqual([30])
  })

  it('keeps settings per sheet and normalises them', () => {
    store.update('book', 's2', { printArea: ['$B$2:$A$1'], printTitles: { rows: '$2:$1' }, rowBreaks: [5, 3, 5, 0], scale: 1000 })
    expect(store.settings('book', 's2')).toEqual({ printArea: ['A1:B2'], printTitles: { rows: '1:2' }, rowBreaks: [3, 5], scale: 400 })
    expect(store.settings('book', 's1')).toEqual({})
  })

  it('is saved with the workbook and read back when one is opened', () => {
    store.update('book', 's1', { paperSize: 9, headerFooter: { oddFooter: '&CPage &P' } })
    const snapshot = engine.univerAPI.getWorkbook('book')!.save()
    const saved = snapshot.resources?.find((r) => r.name === PRINT_RESOURCE)
    expect(JSON.parse(saved!.data)).toEqual({ version: 1, sheets: { s1: { paperSize: 9, headerFooter: { oddFooter: '&CPage &P' } } } })
    engine.univerAPI.createWorkbook({ ...snapshot, id: 'copy' })
    expect(store.settings('copy', 's1')).toEqual({ paperSize: 9, headerFooter: { oddFooter: '&CPage &P' } })
  })

  it('round-trips edited settings through .xlsx', async () => {
    store.update('book', 's1', {
      orientation: 'landscape',
      paperSize: 9,
      margins: { left: 0.5, right: 0.4, top: 1, bottom: 0.9, header: 0.2, footer: 0.25 },
      headerFooter: { oddHeader: '&L&BReport&R&D', oddFooter: '&CPage &P of &N', differentFirst: true, firstFooter: '&CCover' },
      printArea: ['A1:H120'],
      printTitles: { rows: '1:2', columns: 'A:A' },
      gridLines: true,
      headings: true,
      horizontalCentered: true,
      verticalCentered: true,
      rowBreaks: [40, 80],
      colBreaks: [5],
      pageOrder: 'overThenDown',
      firstPageNumber: 3,
    })
    store.update('book', 's2', { fitToPage: true, fitToWidth: 1, fitToHeight: 0 })
    const snapshot = engine.univerAPI.getWorkbook('book')!.save()
    const bytes = await exportWorkbook(snapshot)
    const back = await importBytes('again.xlsx', bytes)
    const sheets = back.resource<PrintResource>(PRINT_RESOURCE)!.sheets
    expect(sheets[back.sheet('Report').id as string]).toEqual(store.settings('book', 's1'))
    // Export states Excel's default margins on every sheet; they read back as the defaults they are.
    expect(normalizeSettings(sheets[back.sheet('Other').id as string])).toEqual(store.settings('book', 's2'))
  })

  it('makes "Fit to" and breaks the way the ribbon does', () => {
    expect(fitTo({}, 'fitToWidth', 1)).toMatchObject({ fitToPage: true, fitToWidth: 1, fitToHeight: 0 })
    expect(fitTo({ fitToPage: true, fitToWidth: 1, fitToHeight: 0 }, 'fitToWidth', 0)).toMatchObject({ fitToPage: false })
    expect(insertBreak({}, 0, 3)).toEqual({ colBreaks: [3] })
    expect(removeBreak({ rowBreaks: [4, 9], colBreaks: [2] }, 9, 2)).toEqual({ rowBreaks: [4], colBreaks: [] })
  })

  it('reads row heights, hidden rows and the used range from a live sheet', () => {
    const fSheet = engine.univerAPI.getWorkbook('book')!.getSheetBySheetId('s1')!
    fSheet.getRange('C10').setValue('x')
    fSheet.setRowHeight(2, 40)
    fSheet.hideRows(4, 2)
    const metrics = liveMetrics(injector, fSheet.getSheet())
    expect(metrics.usedRange).toEqual({ startRow: 9, endRow: 9, startColumn: 2, endColumn: 2 })
    expect(metrics.rowHeight(2)).toBe(30)
    expect(metrics.rowHeight(4)).toBe(0)
    const pages = paginate(metrics, {}).pages
    expect(pages[0].rows).toEqual({ start: 0, end: 9 })
    expect(SET_PRINT_SETTINGS_MUTATION).toBe('print.mutation.set-sheet-settings')
  })
})
