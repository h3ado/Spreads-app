import { describe, expect, it } from 'vitest'
import { fuzzyFilter, fuzzyScore } from '../../src/workbook/fuzzy'
import { allowedActions, allows, cellAccess, emptySheet, fromImported, parseProtectedRanges, protectedRangesXml, protectionAttrs, setLocked, subtract } from '../../src/workbook/protection/model'
import { requirementOf } from '../../src/workbook/protection/rules'
import { SHORTCUTS } from '../../src/workbook/shortcuts'
import { newGuid, readViews, runsOf } from '../../src/workbook/views/model'

describe('protection model', () => {
  it('writes Excel’s attributes for the allowed actions and reads them back', () => {
    const attrs = protectionAttrs({ formatColumns: true, sort: true, selectLockedCells: false })
    expect(attrs).toEqual({ sheet: '1', selectLockedCells: '1', formatColumns: '0', sort: '0', objects: '1', scenarios: '1' })
    expect(allows(attrs, 'formatColumns')).toBe(true)
    expect(allows(attrs, 'formatCells')).toBe(false)
    expect(allows(attrs, 'selectUnlockedCells')).toBe(true)
    expect(allowedActions(attrs).sort).toBe(true)
    expect(allows(null, 'deleteRows')).toBe(true)
  })

  it('decides cell access from unlocked cells and allow-edit ranges', () => {
    const sheet = { ...emptySheet(), attrs: { sheet: '1' }, unlocked: ['B2:C3'], ranges: [{ name: 'Open', sqref: 'E1:E5' }, { name: 'Secret', sqref: 'F1', hash: { password: 'CBEB' } }] }
    expect(cellAccess(sheet, 0, 0).editable).toBe(false)
    expect(cellAccess(sheet, 1, 2).editable).toBe(true)
    expect(cellAccess(sheet, 3, 4).editable).toBe(true)
    const secret = cellAccess(sheet, 0, 5)
    expect(secret).toMatchObject({ editable: false, range: { name: 'Secret' } })
    expect(cellAccess(sheet, 0, 5, new Set(['Secret'])).editable).toBe(true)
    expect(cellAccess({ ...sheet, attrs: null }, 0, 0).editable).toBe(true)
  })

  it('locks and unlocks rectangles', () => {
    expect(subtract({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 }, { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 })).toHaveLength(4)
    const unlocked = setLocked([], [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }], false)
    expect(unlocked).toEqual(['A1:B3'])
    expect(setLocked(unlocked, [{ startRow: 1, endRow: 1, startColumn: 0, endColumn: 1 }], true).sort()).toEqual(['A1:B1', 'A3:B3'])
  })

  it('reads and writes allow-edit ranges and imported protection', () => {
    const xml = protectedRangesXml([{ name: 'A & B', sqref: 'A1:B2 D4', hash: { algorithmName: 'SHA-512', hashValue: 'x', saltValue: 'y', spinCount: '100000' } }])
    expect(parseProtectedRanges(xml)).toEqual([{ name: 'A & B', sqref: 'A1:B2 D4', hash: { algorithmName: 'SHA-512', hashValue: 'x', saltValue: 'y', spinCount: '100000' } }])
    const state = fromImported({ sheets: { s1: { protection: { sheet: '1', password: 'DAA7' }, unlocked: ['B1'], protectedRanges: xml } }, workbook: { protection: { lockStructure: '1', workbookPassword: 'CAFF' } } })
    expect(state.sheets.s1.attrs?.password).toBe('DAA7')
    expect(state.sheets.s1.ranges[0].name).toBe('A & B')
    expect(state.workbook?.lockStructure).toBe('1')
  })

  it('classifies commands', () => {
    expect(requirementOf('sheet.command.set-range-values')).toEqual({ kind: 'edit' })
    expect(requirementOf('sheet.command.set-bold')).toEqual({ kind: 'format' })
    expect(requirementOf('sheet.command.insert-row-before')).toEqual({ kind: 'action', action: 'insertRows' })
    expect(requirementOf('sheet.command.remove-col-confirm')).toEqual({ kind: 'action', action: 'deleteColumns' })
    expect(requirementOf('sheet.command.sort-range-asc')).toEqual({ kind: 'action', action: 'sort' })
    expect(requirementOf('sheet.command.insert-sheet')).toEqual({ kind: 'structure' })
    expect(requirementOf('sheet.operation.set-selections')).toBeNull()
  })
})

describe('custom views model', () => {
  it('reads views defensively and keeps GUIDs in Excel’s form', () => {
    const state = readViews({ views: [{ name: ' A ', guid: '{aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee}', activeSheetId: 's1', sheets: { s1: { zoom: 9, hiddenRows: [1, -2, 'x', 3], frozen: { rows: 1, columns: 0 } } } }, { name: '' }, null] })
    expect(state.views).toHaveLength(1)
    expect(state.views[0]).toMatchObject({ name: 'A', guid: '{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}', sheets: { s1: { hiddenRows: [1, 3], frozen: { rows: 1, columns: 0, startRow: 1, startColumn: 0 } } } })
    expect(state.views[0].sheets.s1.zoom).toBeUndefined()
    expect(newGuid()).toMatch(/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/)
    expect(runsOf([5, 1, 2, 3, 7, 8])).toEqual([[1, 3], [5, 1], [7, 2]])
  })
})

describe('command palette matching', () => {
  it('prefers substrings and word starts, and matches scattered letters', () => {
    expect(fuzzyScore('bold', 'Bold')).toBeGreaterThan(fuzzyScore('bold', 'Paste Besides Border Styles') ?? -Infinity)
    expect(fuzzyScore('xyz', 'Bold')).toBeNull()
    const items = ['Insert Row', 'Protect Sheet', 'Print…', 'Page Setup', 'Go to sheet: Data']
    expect(fuzzyFilter(items, 'prs', (s) => s)[0]).toBe('Protect Sheet')
    expect(fuzzyFilter(items, 'sheet data', (s) => s)[0]).toBe('Go to sheet: Data')
    expect(fuzzyFilter(items, '', (s) => s)).toEqual(items)
  })
})

describe('shortcut table', () => {
  it('lists about eighty Excel shortcuts without duplicate bindings for different actions', () => {
    expect(SHORTCUTS.length).toBeGreaterThanOrEqual(80)
    const seen = new Map<number, string>()
    for (const entry of SHORTCUTS) {
      if (entry.binding === null || entry.add === 'palette') continue
      const other = seen.get(entry.binding)
      // The same key may appear twice only for the editor / non-editor F4 pair.
      if (other && !(other.startsWith('F4') && entry.keys.startsWith('F4'))) throw new Error(`${entry.keys} and ${other} share a binding`)
      seen.set(entry.binding, entry.keys)
    }
  })
})

describe('macKeys: the keys that work on a Mac here', () => {
  it('reads them from the binding: ⌘ for Ctrl, ⌃ where the Mac binding uses Control, symbols for shifted keys', async () => {
    const { macKeys } = await import('../../src/workbook/shortcuts')
    const byAction = (action: string) => macKeys(SHORTCUTS.find((e) => e.action === action)!)
    expect(byAction('Fill down')).toBe('⌘D')
    expect(byAction('AutoSum')).toBe('⌥=')
    expect(byAction('Select the entire column')).toBe('⌃Space')
    expect(byAction('Select the current region')).toBe('⇧⌘*')
    // The number formats use Control on a Mac: ⇧⌘3/4/5 are macOS screenshot keys.
    expect(byAction('Currency format')).toBe('⌃⇧$')
    expect(byAction('Percent format')).toBe('⌃⇧%')
    expect(byAction('Date format')).toBe('⌃⇧#')
    expect(byAction('Move one cell')).toBe('Arrow keys')
  })
})
