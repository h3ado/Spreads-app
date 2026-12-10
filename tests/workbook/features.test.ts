import type { Injector, IStyleData, IWorkbookData } from '@univerjs/presets'
import { CommandType, IUniverInstanceService, IUndoRedoService } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { installPrintSettings } from '../../src/io/print-settings'
import { EXTRAS_RESOURCE } from '../../src/io/xlsx/extras'
import { ProtectionFeature } from '../../src/workbook/protection/feature'
import { setLocked } from '../../src/workbook/protection/model'
import { CellStylesFeature } from '../../src/workbook/styles/feature'
import { themeById } from '../../src/workbook/themes/catalog'
import { ThemeFeature } from '../../src/workbook/themes/feature'
import { importFixture } from '../io/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const workbookData = (): Partial<IWorkbookData> => ({
  id: 'book',
  name: 'Book',
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: { id: 's1', name: 'One', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { v: 1, t: 2 }, 1: { v: 'x', t: 1, s: { bg: { rgb: '#4472C4' } } } } } },
    s2: { id: 's2', name: 'Two', rowCount: 50, columnCount: 10 },
  },
})

function setup(data: Partial<IWorkbookData>) {
  const engine = createHeadlessEngine({ workbook: data })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  const unitId = data.id as string
  injector.get(IUniverInstanceService).focusUnit(unitId)
  return { engine, injector, unitId }
}

describe('cell styles, themes and protection on a live workbook', () => {
  let engine: HeadlessEngine
  let injector: Injector
  let dirty: boolean
  let off: { dispose(): void }
  let themes: ThemeFeature
  let styles: CellStylesFeature
  let protection: ProtectionFeature
  const notices: string[] = []
  const workbook = () => engine.univerAPI.getWorkbook('book')!.getWorkbook()
  const styleAt = (sheet: string, row: number, column: number): IStyleData | null => {
    const ws = workbook().getSheetBySheetId(sheet)!
    const cell = ws.getCellRaw(row, column)
    return (cell?.s ? workbook().getStyles().getStyleByCell(cell) : null) as IStyleData | null
  }

  beforeEach(() => {
    ;({ engine, injector } = setup(workbookData()))
    themes = new ThemeFeature(injector, () => workbook())
    styles = new CellStylesFeature(injector, () => workbook(), (unitId) => themes.current(unitId))
    protection = new ProtectionFeature(injector, {
      activeUnitId: () => 'book',
      activeSheetId: () => 's1',
      selection: () => [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }],
      notify: (text) => notices.push(text),
      askRangePassword: () => notices.push('password'),
    })
    dirty = false
    const api = engine.univerAPI
    off = api.addEvent(api.Event.CommandExecuted, ({ type, params, options }) => {
      if (type !== CommandType.MUTATION || options?.onlyLocal) return
      if ((params as { unitId?: string } | undefined)?.unitId === 'book') dirty = true
    })
  })

  afterEach(() => {
    off.dispose()
    protection.dispose()
    styles.dispose()
    themes.dispose()
    engine.dispose()
  })

  it('applies a named style as one undoable step that marks the workbook unsaved', async () => {
    const changed = styles.apply('book', 's1', [{ sheetId: 's1', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 }], 'Good')
    expect(changed).toBe(4)
    expect(styleAt('s1', 0, 0)).toMatchObject({ cl: { rgb: '#006100' }, bg: { rgb: '#C6EFCE' } })
    expect(styles.store.get('book').used).toEqual(['Good'])
    expect(dirty).toBe(true)
    await engine.univerAPI.undo()
    expect(styleAt('s1', 0, 0)).toBeNull()
    expect(styleAt('s1', 0, 1)).toMatchObject({ bg: { rgb: '#4472C4' } })
    expect(styles.store.get('book').used).toEqual([])
    await engine.univerAPI.redo()
    expect(styleAt('s1', 1, 1)).toMatchObject({ bg: { rgb: '#C6EFCE' } })
  })

  it('creates a custom style from a cell and lists it first', () => {
    styles.create('book', 'Mine', { sheetId: 's1', row: 0, column: 1 })
    const list = styles.list('book')
    expect(list[0]).toMatchObject({ name: 'Mine', category: 'custom', style: { bg: { rgb: '#4472C4' } } })
    // Saved with the workbook.
    const saved = engine.univerAPI.getWorkbook('book')!.save()
    expect(saved.resources?.find((r) => r.name === 'SHEET_CELL_STYLES_PLUGIN')?.data).toContain('Mine')
  })

  it('switches theme and re-colours theme-coloured cells in one undo step', async () => {
    const count = themes.apply('book', 'green')
    expect(count).toBe(1)
    expect(styleAt('s1', 0, 1)?.bg?.rgb).toBe(`#${themeById('green').palette[4]}`)
    expect(themes.current('book').id).toBe('green')
    const undo = injector.get(IUndoRedoService)
    expect(undo).toBeTruthy()
    await engine.univerAPI.undo()
    expect(styleAt('s1', 0, 1)?.bg?.rgb).toBe('#4472C4')
    expect(themes.current('book').id).toBe('office-2013')
  })

  it('refuses edits to locked cells on a protected sheet and allows unlocked cells', async () => {
    protection.setLocked('book', 's1', [{ startRow: 5, endRow: 5, startColumn: 0, endColumn: 0 }], false, setLocked)
    await protection.protectSheet('book', 's1', { formatColumns: true }, undefined)
    const set = (row: number) => engine.univerAPI.executeCommand('sheet.command.set-range-values', { unitId: 'book', subUnitId: 's1', range: { startRow: row, endRow: row, startColumn: 0, endColumn: 0 }, value: { v: 42 } })
    expect(await set(0)).toBe(false)
    expect(workbook().getSheetBySheetId('s1')!.getCellRaw(0, 0)?.v).toBe(1)
    expect(notices.at(-1)).toMatch(/protected/)
    expect(await set(5)).toBe(true)
    expect(workbook().getSheetBySheetId('s1')!.getCellRaw(5, 0)?.v).toBe(42)
    // Other sheets are not protected.
    expect(await engine.univerAPI.executeCommand('sheet.command.set-range-values', { unitId: 'book', subUnitId: 's2', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, value: { v: 1 } })).toBe(true)
    expect(await protection.unprotectSheet('book', 's1')).toBeNull()
    expect(await set(0)).toBe(true)
  })

  it('protects with an Excel SHA-512 hash, never the password, and checks it to unprotect', async () => {
    await protection.protectSheet('book', 's1', {}, 'test')
    const attrs = protection.sheet('book', 's1').attrs!
    expect(attrs).toMatchObject({ sheet: '1', algorithmName: 'SHA-512', spinCount: '100000' })
    expect(JSON.stringify(engine.univerAPI.getWorkbook('book')!.save())).not.toContain('"test"')
    expect(await protection.unprotectSheet('book', 's1', 'wrong')).toMatch(/not correct/)
    expect(protection.isSheetProtected('book', 's1')).toBe(true)
    expect(await protection.unprotectSheet('book', 's1', 'test')).toBeNull()
    expect(protection.isSheetProtected('book', 's1')).toBe(false)
    await engine.univerAPI.undo()
    expect(protection.isSheetProtected('book', 's1')).toBe(true)
  }, 30_000)

  it('blocks structure changes while the workbook is protected', async () => {
    await protection.protectWorkbook('book')
    expect(await engine.univerAPI.executeCommand('sheet.command.set-worksheet-name', { unitId: 'book', subUnitId: 's2', name: 'Renamed' })).toBe(false)
    expect(await protection.unprotectWorkbook('book')).toBeNull()
    expect(await engine.univerAPI.executeCommand('sheet.command.set-worksheet-name', { unitId: 'book', subUnitId: 's2', name: 'Renamed' })).toBe(true)
  })
})

describe('protection imported from Excel', () => {
  it('is enforced and lifted with the original passwords (legacy hashes)', async () => {
    const imported = await importFixture('protection.xlsx')
    const data = { ...imported.workbook, id: 'xl' }
    const { engine, injector } = setup(workbookData())
    // The app keeps the importer's extras through this hook (registered before a workbook loads).
    const offExtras = installPrintSettings({ univer: { __getInjector: () => injector } as never, univerAPI: engine.univerAPI })
    engine.univerAPI.createWorkbook(data)
    injector.get(IUniverInstanceService).focusUnit('xl')
    const locked = Object.values(data.sheets ?? {}).find((s) => s?.name === 'Locked')!
    const protection = new ProtectionFeature(injector, { activeUnitId: () => 'xl', activeSheetId: () => locked.id!, selection: () => [], notify: () => undefined, askRangePassword: () => undefined })
    expect(imported.resource(EXTRAS_RESOURCE)).toBeTruthy()
    expect(protection.isSheetProtected('xl', locked.id!)).toBe(true)
    expect(protection.isWorkbookProtected('xl')).toBe(true)
    // B1 is unlocked in the file, A1 is not.
    const set = (column: number) => engine.univerAPI.executeCommand('sheet.command.set-range-values', { unitId: 'xl', subUnitId: locked.id, range: { startRow: 0, endRow: 0, startColumn: column, endColumn: column }, value: { v: 'edit' } })
    expect(await set(0)).toBe(false)
    expect(await set(1)).toBe(true)
    expect(await protection.unprotectSheet('xl', locked.id!, 'nope')).toMatch(/not correct/)
    expect(await protection.unprotectSheet('xl', locked.id!, 'secret')).toBeNull()
    expect(await protection.unprotectWorkbook('xl', 'book')).toBeNull()
    expect(await set(0)).toBe(true)
    protection.dispose()
    offExtras()
    engine.dispose()
  })
})
