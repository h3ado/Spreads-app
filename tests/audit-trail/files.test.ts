import type { Injector } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { writeReport } from '../../src/audit-trail/apply-report'
import { AUDIT_TRAIL_RESOURCE, type AuditState, type InputEdit, type SignOff } from '../../src/audit-trail/model'
import { buildChangeReport, reportCells } from '../../src/audit-trail/report'
import { AuditTrailStore } from '../../src/audit-trail/store'
import { backupKindOf, historyKindOf, parseVersionFileName, versionFileName } from '../../src/backup/layout'
import { backupsToPrune } from '../../src/backup/prune'
import { versionsToDropTagged } from '../../src/workbook/versions/thinning'
import { decodeFile, encodeFile, FileReport } from '../../src/io'
import { NotebookStore } from '../../src/notebook/store'
import type { Snapshot } from '../../src/workbook/diff'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const signoff: SignOff = { id: 's1x', at: 1000, label: 'Q3 forecast — signed off', reviewer: 'Ann', role: 'preparer', note: 'ok', sha256: 'a'.repeat(64), contentSha: 'b'.repeat(64), size: 10, versionId: 'v1', docName: 'Q3 forecast' }
const edit: InputEdit = { id: 'e1', at: 2000, sheetId: 'm1', sheetName: 'Model', who: { name: 'You' }, cells: [{ row: 0, col: 1, a1: 'B1', old: 0.05, new: 0.07 }], reason: 'Board' }

let engine: HeadlessEngine | null = null
let store: AuditTrailStore | null = null
afterEach(() => {
  store?.dispose()
  engine?.dispose()
  store = null
  engine = null
})

function setup() {
  engine = createHeadlessEngine({ workbook: { id: 'book', sheetOrder: ['m1', 'd1'], sheets: { m1: { id: 'm1', name: 'Model', rowCount: 50, columnCount: 10 }, d1: { id: 'd1', name: 'Data', rowCount: 50, columnCount: 10 } } } })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  store = new AuditTrailStore(injector)
  store.set('book', 'signoff:s1x', signoff)
  store.set('book', 'edit:e1', edit)
  store.set('book', 'settings', { ...store.get('book').settings, keyOutputs: ['DCF_ValuePerShare'], marked: [{ sheetId: 'd1', startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }] })
  return { engine, injector, store }
}

const resourceOf = (data: { resources?: Array<{ name?: string; data?: string }> }): AuditState | null => {
  const entry = data.resources?.find((r) => r.name === AUDIT_TRAIL_RESOURCE)
  return entry?.data ? (JSON.parse(entry.data) as AuditState) : null
}

describe('files', () => {
  it('a .sheet carries the sign-off chain and the log (not the snapshots)', async () => {
    const { engine } = setup()
    const back = await decodeFile('q3.sheet', await encodeFile('sheet', engine.snapshot()))
    const state = resourceOf(back)!
    expect(state.signoffs.s1x).toMatchObject({ reviewer: 'Ann', sha256: 'a'.repeat(64) })
    expect(state.edits.e1).toMatchObject({ reason: 'Board' })
  })

  it('round-trips through .xlsx in the app part, naming sheets by name', async () => {
    const { engine } = setup()
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', engine.snapshot(), { report })
    expect(report.items.map((i) => i.message).join('\n')).toMatch(/sign-off chain \(1 sign-off\).*Sign-off history is complete only in .sheet files/s)
    const back = await decodeFile('q3.xlsx', bytes)
    const state = resourceOf(back)!
    const ids = Object.fromEntries(Object.values(back.sheets ?? {}).map((s) => [s!.name, s!.id]))
    expect(state.signoffs.s1x).toEqual(signoff)
    expect(state.edits.e1).toMatchObject({ sheetId: ids.Model, sheetName: 'Model', reason: 'Board', cells: [{ a1: 'B1', old: 0.05, new: 0.07 }] })
    expect(state.settings).toMatchObject({ keyOutputs: ['DCF_ValuePerShare'], marked: [{ sheetId: ids.Data, startRow: 0, endRow: 2 }] })
  })

  it('writes the change report as one undo step (sheet + notebook page)', async () => {
    const { engine, injector, store } = setup()
    const notebooks = new NotebookStore(injector)
    const r = buildChangeReport({ before: null, after: engine.snapshot() as unknown as Snapshot, state: store.get('book'), from: { label: 'P', at: 0 }, to: { label: 'Now', at: 9000 } })
    const written = writeReport(injector, 'book', reportCells(r), { notebook: true })
    const workbook = engine.univerAPI.getActiveWorkbook()!
    const sheet = workbook.getSheetBySheetId(written.sheetId)!
    expect(sheet.getSheet().getName()).toBe('Change Report')
    expect(sheet.getRange('A1').getValue()).toBe('Change Report')
    expect(written.notebookId).toBeTruthy()
    expect(notebooks.get('book').notebooks.map((n) => n.id)).toEqual([written.notebookId])
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(workbook.getSheetBySheetId(written.sheetId)).toBeNull()
    expect(notebooks.get('book').notebooks).toEqual([])
    notebooks.dispose()
  })
})

describe('signed versions are kept', () => {
  it('Version History never thins them; backups name them "signed" and never prune them', () => {
    const hour = 3_600_000
    const now = 100 * 24 * hour
    const versions = Array.from({ length: 80 }, (_, i) => ({ id: `a${i}`, savedAt: now - i * hour * 30 }))
    const drop = versionsToDropTagged([...versions, { id: 'signed', savedAt: 0, pinned: true }], now)
    expect(drop).not.toContain('signed')
    expect(backupKindOf('signoff')).toBe('signed')
    expect(historyKindOf('signed')).toBe('signoff')
    const file = versionFileName(5000, 'signed')
    expect(parseVersionFileName(file)).toMatchObject({ kind: 'signed', savedAt: 5000 })
    const entries = [{ file, savedAt: 1, kind: 'signed' as const }, ...Array.from({ length: 5 }, (_, i) => ({ file: `x${i}`, savedAt: 10 + i, kind: 'save' as const }))]
    expect(backupsToPrune(entries, 1)).not.toContain(file)
  })
})
