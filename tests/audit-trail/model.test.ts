import { describe, expect, it } from 'vitest'
import { buildInputIndex, classifyEdit, listInputs } from '../../src/audit-trail/inputs'
import {
  applyKeyed, chains, compaction, emptyAuditState, filterRows, type InputEdit, isMaterial, isTracking, logRows, readAuditState, readSignOff, shouldAsk, type SignOff, signOffStatus,
} from '../../src/audit-trail/model'
import { plainWorkbook } from '../../src/finance/integrity/plain'

const SHA = (c: string) => c.repeat(64)
const signoff = (id: string, at: number, role: SignOff['role'], contentSha = SHA('a')): SignOff => ({
  id, at, label: 'Q3 forecast — signed off', reviewer: 'Ann', role, note: '', sha256: SHA('b'), contentSha, size: 10, versionId: 'v1', docName: 'Q3 forecast',
})
const edit = (id: string, at: number, cells: InputEdit['cells'], extra: Partial<InputEdit> = {}): InputEdit => ({ id, at, sheetId: 's1', sheetName: 'Model', who: { name: 'You' }, cells, ...extra })

describe('sign-off states', () => {
  it('signed until the content changes, then superseded; verified after a good check; mismatch wins', () => {
    const s = signoff('a', 1, 'preparer')
    expect(signOffStatus(s, SHA('a'))).toBe('signed')
    expect(signOffStatus(s, SHA('a'), { at: 2, result: 'ok' })).toBe('verified')
    expect(signOffStatus(s, SHA('c'), { at: 2, result: 'ok' })).toBe('superseded')
    expect(signOffStatus(s, SHA('c'))).toBe('superseded')
    expect(signOffStatus(s, SHA('a'), { at: 2, result: 'mismatch' })).toBe('mismatch')
    expect(signOffStatus(s, SHA('a'), { at: 2, result: 'missing' })).toBe('signed')
  })

  it('chains sign-offs of the same content (preparer → reviewer → approver)', () => {
    let state = emptyAuditState()
    state = applyKeyed(state, 'signoff:a', signoff('a', 1, 'preparer'))
    state = applyKeyed(state, 'signoff:b', signoff('b', 2, 'reviewer'))
    state = applyKeyed(state, 'signoff:c', signoff('c', 3, 'approver', SHA('d')))
    expect(chains(state).map((g) => g.map((s) => s.role))).toEqual([['preparer', 'reviewer'], ['approver']])
    expect(isTracking(state)).toBe(true)
    expect(isTracking(applyKeyed(state, 'settings', { ...state.settings, tracking: false }))).toBe(false)
  })

  it('reads records defensively', () => {
    expect(readSignOff({ ...signoff('a', 1, 'preparer'), sha256: 'nope' }, 'a')).toBeNull()
    expect(readSignOff({ ...signoff('a', 1, 'preparer'), role: 'boss' }, 'a')).toBeNull()
    expect(readSignOff({ ...signoff('a', 1, 'preparer'), reviewer: 'A‮B' }, 'a')?.reviewer).toBe('AB')
    expect(readSignOff(signoff('a', 1, 'preparer'), 'bad id!')).toBeNull()
    const state = readAuditState({ signoffs: { a: signoff('a', 1, 'reviewer') }, edits: { e1: edit('e1', 5, [{ row: 0, col: 1, a1: 'B1', old: 1, new: 2 }]), bad: { at: 'x' } }, settings: { ask: 'nonsense', materialPct: -4 } })
    expect(Object.keys(state.edits)).toEqual(['e1'])
    expect(state.settings).toMatchObject({ ask: 'material', materialPct: 0 })
  })
})

describe('reasons and material changes', () => {
  it('asks per setting: off, every change, or |Δ%| ≥ threshold', () => {
    const small = edit('e', 1, [{ row: 0, col: 0, a1: 'A1', old: 100, new: 105 }])
    const big = edit('e', 1, [{ row: 0, col: 0, a1: 'A1', old: 100, new: 115 }])
    const base = emptyAuditState().settings
    expect(shouldAsk({ ...base, ask: 'off' }, big)).toBe(false)
    expect(shouldAsk({ ...base, ask: 'ask' }, small)).toBe(true)
    expect(shouldAsk({ ...base, ask: 'material', materialPct: 10 }, small)).toBe(false)
    expect(shouldAsk({ ...base, ask: 'material', materialPct: 10 }, big)).toBe(true)
    expect(isMaterial({ old: 100, new: 90 }, 10)).toBe(true)
    expect(isMaterial({ old: 0, new: 1 }, 10)).toBe(true)
    expect(isMaterial({ old: 'Base', new: 'Upside' }, 50)).toBe(true)
    expect(isMaterial({ old: 5, new: 5 }, 0)).toBe(false)
  })

  it('a reason attaches to the entry; rows filter by sheet, user, date and text', () => {
    let state = emptyAuditState()
    state = applyKeyed(state, 'edit:e1', edit('e1', 1000, [{ row: 0, col: 1, a1: 'B1', old: 0.05, new: 0.07 }]))
    state = applyKeyed(state, 'edit:e2', edit('e2', 5000, [{ row: 4, col: 2, a1: 'C5', old: 10, new: 12 }], { sheetId: 's2', sheetName: 'Debt', who: { id: 'u', name: 'Bob' } }))
    state = applyKeyed(state, 'edit:e1', { ...state.edits.e1, reason: 'Board guidance' })
    const rows = logRows(state)
    expect(rows.map((r) => r.a1)).toEqual(['C5', 'B1'])
    expect(filterRows(rows, { sheetId: 's1' }).map((r) => r.a1)).toEqual(['B1'])
    expect(filterRows(rows, { who: 'Bob' }).map((r) => r.a1)).toEqual(['C5'])
    expect(filterRows(rows, { from: 2000 }).map((r) => r.a1)).toEqual(['C5'])
    expect(filterRows(rows, { text: 'board' }).map((r) => r.reason)).toEqual(['Board guidance'])
    expect(applyKeyed(state, 'edit:e2', null).edits.e2).toBeUndefined()
  })
})

describe('cap and compression', () => {
  it('folds the oldest edits into the archive once the log passes the cap', () => {
    let state = emptyAuditState()
    for (let i = 0; i < 30; i++) state = applyKeyed(state, `edit:e${i}`, edit(`e${i}`, i * 10, [{ row: 0, col: 1, a1: 'B1', old: i, new: i + 1 }, { row: 1, col: 1, a1: 'B2', old: i, new: i + 2 }]))
    expect(compaction(state, 100)).toBeNull()
    const result = compaction(state, 50)!
    // 60 cells > 50: down to 40 (80 %), so the 10 oldest edits go.
    expect(result.remove).toEqual(['e0', 'e1', 'e2', 'e3', 'e4', 'e5', 'e6', 'e7', 'e8', 'e9'])
    expect(result.archive).toMatchObject({ edits: 10, cells: 20, from: 0, to: 90 })
    expect(result.archive.byCell.find((c) => c.a1 === 'B1')).toMatchObject({ changes: 10, firstOld: 0, lastNew: 10 })
  })
})

describe('input detection', () => {
  const view = plainWorkbook({
    sheets: {
      Model: { A1: 'Growth', B1: 0.05, A2: 'Revenue', B2: '=B3*(1+B1)', B3: 100, C3: 7, D1: 'unused label', B5: '=SUM(Data!A1:A3)', B6: '=Rate*2', E1: 3 },
      Data: { A1: 1, A2: 2, A3: 3, B1: 'label' },
    },
    names: [{ name: 'Rate', ref: 'Model!$E$1' }, { name: 'Tax', ref: 'Model!$F$1' }],
  })
  const index = buildInputIndex(view, { marked: [{ sheetId: 'Model', startRow: 9, endRow: 9, startColumn: 0, endColumn: 0 }] })

  it('typed constants that formulas read are inputs; labels, unused numbers and formula cells are not', () => {
    const at = (sheet: string, a1: string) => listInputs(view, index).find((i) => i.sheetId === sheet && `${'ABCDEF'[i.col]}${i.row + 1}` === a1)
    expect(at('Model', 'B1')?.kinds).toEqual(['referenced'])
    expect(at('Model', 'B3')?.kinds).toEqual(['referenced'])
    expect(at('Data', 'A2')?.kinds).toEqual(['referenced'])
    expect(at('Model', 'E1')?.kinds).toEqual(['referenced', 'named'])
    expect(at('Model', 'C3')).toBeUndefined()
    expect(at('Model', 'A1')).toBeUndefined()
    expect(at('Data', 'B1')).toBeUndefined()
    expect(at('Model', 'B2')).toBeUndefined()
  })

  it('classifies edits: formula cells are never inputs; marked, named and blue cells are', () => {
    expect(classifyEdit(index, 'Model', 0, 1, { v: 0.05, f: null }, { v: 0.06, f: null })).toEqual(['referenced'])
    expect(classifyEdit(index, 'Model', 1, 1, { v: 105, f: '=B3*(1+B1)' }, { v: 5, f: null })).toBeNull()
    expect(classifyEdit(index, 'Model', 2, 2, { v: 7, f: null }, { v: 8, f: null })).toBeNull()
    expect(classifyEdit(index, 'Model', 2, 2, { v: 7, f: null }, { v: 8, f: null }, true)).toEqual(['coloured'])
    expect(classifyEdit(index, 'Model', 9, 0, null, { v: 1, f: null })).toEqual(['marked'])
    expect(classifyEdit(index, 'Model', 0, 5, null, { v: 0.2, f: null })).toEqual(['named'])
    expect(classifyEdit(index, 'Model', 0, 1, null, null)).toBeNull()
  })

  it('scenario inputs come from their defined names', () => {
    const scenarioIndex = buildInputIndex(view, { scenarioNames: ['Tax'] })
    expect(classifyEdit(scenarioIndex, 'Model', 0, 5, { v: 0.2, f: null }, { v: 0.25, f: null })).toEqual(['named', 'scenario'])
  })
})
