import { describe, expect, it } from 'vitest'
import { moveChecks } from '../../src/checks/follow'
import type { ChecksState } from '../../src/checks/model'
import { movePrintSettings } from '../../src/print/follow'
import type { MoverContext, RefChange } from '../../src/refs/mover'

const sheets = [{ id: 's1', name: 'Model' }, { id: 's2', name: 'Inputs' }]
const context = (home: string | null): MoverContext => ({ homeSheetId: home, sheets })
const insertRows = (sheetId: string, at: number, count = 1): RefChange => ({ kind: 'insert', axis: 'row', sheetId, at, count })

describe('spreadsheet tests follow the sheet', () => {
  const state: ChecksState = {
    version: 1,
    rules: [
      { id: 'c1', name: 'Balances', kind: 'equals', severity: 'error', sheetId: 's1', range: 'B2:B9', other: 'Inputs!C2:C9' },
      { id: 'c2', name: 'Custom', kind: 'formula', severity: 'warning', sheetId: 's2', formula: '=SUM(A1:A3)=Model!B10' },
    ],
  }

  it('moves unqualified references on the rule sheet and qualified ones on theirs', () => {
    const next = moveChecks(state, [insertRows('s1', 0)], context)
    expect(next.rules[0]).toMatchObject({ range: 'B3:B10', other: 'Inputs!C2:C9' })
    expect(next.rules[1].formula).toBe('=SUM(A1:A3)=Model!B11')
    expect(moveChecks(state, [insertRows('s1', 50)], context)).toBe(state)
  })

  it('renames sheets in rule references', () => {
    const next = moveChecks(state, [{ kind: 'rename-sheet', sheetId: 's2', oldName: 'Inputs', newName: 'Assumptions' }], context)
    expect(next.rules[0].other).toBe('Assumptions!C2:C9')
  })
})

describe('print settings follow the sheet', () => {
  it('moves print areas, titles and manual breaks; drops deleted ones', () => {
    const settings = { printArea: ['A1:D20', '$F$1:$G$5'], printTitles: { rows: '$1:$2', columns: '$A:$A' }, rowBreaks: [10, 30], colBreaks: [2] }
    const moved = movePrintSettings(settings, 's1', [insertRows('s1', 0, 2)], context('s1'))
    expect(moved).toEqual({ printArea: ['A3:D22', '$F$3:$G$7'], printTitles: { rows: '$3:$4', columns: '$A:$A' }, rowBreaks: [12, 32], colBreaks: [2] })
    const removed = movePrintSettings(settings, 's1', [{ kind: 'remove', axis: 'column', sheetId: 's1', at: 0, count: 1 }], context('s1'))
    expect(removed.printTitles).toEqual({ rows: '$1:$2' })
    expect(removed.printArea).toEqual(['A1:C20', '$E$1:$F$5'])
    expect(removed.colBreaks).toEqual([1])
    expect(movePrintSettings(settings, 's1', [insertRows('s2', 0)], context('s1'))).toBe(settings)
  })
})
