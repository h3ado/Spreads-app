import { describe, expect, it } from 'vitest'
import { applyKeyed, emptyAuditState, type SignOff } from '../../src/audit-trail/model'
import { buildChangeReport, reportCells } from '../../src/audit-trail/report'
import { createSignOff, type SignOffStorage, verifySignOff } from '../../src/audit-trail/signoff'
import { contentSha256, fileSha256 } from '../../src/audit-trail/snapshot'
import type { VersionRecord } from '../../src/workbook/versions/feature'
import { encodeNativeJson } from '../../src/io'

type Cells = Record<number, Record<number, { v?: unknown; f?: string; t?: number }>>
const names = (map: Record<string, string>) => ({
  name: 'SHEET_DEFINED_NAME_PLUGIN',
  data: JSON.stringify(Object.fromEntries(Object.entries(map).map(([name, ref], i) => [`n${i}`, { id: `n${i}`, name, formulaOrRefString: ref }]))),
})
const book = (cells: Cells, extra: { names?: Record<string, string>; resources?: Array<{ name: string; data: string }>; zoom?: number } = {}) => ({
  id: 'book',
  sheetOrder: ['s1'],
  sheets: { s1: { id: 's1', name: 'Model', cellData: cells, ...(extra.zoom ? { zoomRatio: extra.zoom } : {}) } },
  styles: {},
  resources: [...(extra.names ? [names(extra.names)] : []), ...(extra.resources ?? [])],
})

// A small model: growth input B1, revenue B3, forecast B4 = B3*(1+B1), value B6 = B4*8.
const BEFORE: Cells = {
  0: { 0: { v: 'Growth' }, 1: { v: 0.05, t: 2 } },
  2: { 0: { v: 'Revenue' }, 1: { v: 100, t: 2 } },
  3: { 0: { v: 'Forecast' }, 1: { f: '=B3*(1+B1)', v: 105 } },
  5: { 0: { v: 'Value' }, 1: { f: '=B4*8', v: 840 } },
}
const AFTER: Cells = {
  0: { 0: { v: 'Growth' }, 1: { v: 0.07, t: 2 } },
  2: { 0: { v: 'Revenue' }, 1: { v: 120, t: 2 } },
  3: { 0: { v: 'Forecast' }, 1: { f: '=B3*(1+B1)', v: 128.4 } },
  5: { 0: { v: 'Value' }, 1: { f: '=B4*10', v: 1284 } },
  6: { 0: { v: 'Note' } },
}

function memoryStorage(): SignOffStorage & { records: Map<string, VersionRecord> } {
  const records = new Map<string, VersionRecord>()
  return {
    records,
    get: async (id) => records.get(id),
    put: async (record) => void records.set(record.id, record),
    all: async (docKey) => [...records.values()].filter((r) => r.docKey === docKey),
  }
}

describe('sign-off record and hash', () => {
  it('stores a pinned signoff version and records the SHA-256 of its .sheet bytes; a second sign-off on the same content chains', async () => {
    const storage = memoryStorage()
    const emitted: string[] = []
    const snapshot = book(BEFORE, { names: { DCF_ValuePerShare: 'Model!$B$6' } })
    const first = await createSignOff({ snapshot, docKey: 'doc:Q3', docName: 'Q3 forecast', label: '', reviewer: 'Ann', role: 'preparer', note: 'First cut', now: 1000 }, emptyAuditState(), storage, (r) => void emitted.push(r.kind))
    const record = storage.records.get(first.versionId)!
    expect(record).toMatchObject({ kind: 'signoff', pinned: true, keep: true, label: 'Q3 forecast — signed off', docKey: 'doc:Q3' })
    expect(emitted).toEqual(['signoff'])
    const bytes = encodeNativeJson(JSON.stringify(snapshot))
    const expected = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes as BufferSource))].map((b) => b.toString(16).padStart(2, '0')).join('')
    expect(first.sha256).toBe(expected)
    expect(first).toMatchObject({ reviewer: 'Ann', role: 'preparer', note: 'First cut', at: 1000, label: 'Q3 forecast — signed off' })

    // The record itself, a zoom change and new audit data do not change the content hash.
    let state = applyKeyed(emptyAuditState(), `signoff:${first.id}`, first)
    const signed = book(BEFORE, { names: { DCF_ValuePerShare: 'Model!$B$6' }, zoom: 1.5, resources: [{ name: 'SHEET_AUDIT_TRAIL_PLUGIN', data: JSON.stringify(state) }] })
    expect(await contentSha256(signed)).toBe(first.contentSha)
    const second = await createSignOff({ snapshot: signed, docKey: 'doc:Q3', docName: 'Q3 forecast', label: '', reviewer: 'Bob', role: 'reviewer', note: '', now: 2000 }, state, storage)
    expect(second).toMatchObject({ prev: first.id, versionId: first.versionId, sha256: first.sha256, contentSha: first.contentSha })
    expect(storage.records.size).toBe(1)
    state = applyKeyed(state, `signoff:${second.id}`, second)

    // New content: a new version, no chain.
    const third = await createSignOff({ snapshot: book(AFTER), docKey: 'doc:Q3', docName: 'Q3 forecast', label: 'Q3 v2', reviewer: 'Cy', role: 'approver', note: '', now: 3000 }, state, storage)
    expect(third.prev).toBeUndefined()
    expect(third.contentSha).not.toBe(first.contentSha)
    expect(storage.records.size).toBe(2)
    await expect(createSignOff({ snapshot, docKey: 'd', docName: 'x', label: '', reviewer: '  ', role: 'preparer', note: '' }, state, storage)).rejects.toThrow(/reviewer/)
  })

  it('verify re-hashes the stored bytes: ok, mismatch after tampering, missing when not on this computer (found by hash when re-imported)', async () => {
    const storage = memoryStorage()
    const s = await createSignOff({ snapshot: book(BEFORE), docKey: 'doc:Q3', docName: 'Q3', label: '', reviewer: 'Ann', role: 'preparer', note: '' }, emptyAuditState(), storage)
    expect((await verifySignOff(s, 'doc:Q3', storage)).result).toBe('ok')
    const record = storage.records.get(s.versionId)!
    storage.records.set(s.versionId, { ...record, data: record.data.replace('0.05', '0.06') })
    expect((await verifySignOff(s, 'doc:Q3', storage)).result).toBe('mismatch')
    storage.records.delete(s.versionId)
    expect((await verifySignOff(s, 'doc:Q3', storage)).result).toBe('missing')
    // Restored from a backup folder: a new id, the same bytes.
    storage.records.set('restored', { ...record, id: 'restored' })
    expect((await verifySignOff(s, 'doc:Q3', storage)).result).toBe('ok')
    expect(await fileSha256(record.data)).toBe(s.sha256)
  })
})

describe('change report', () => {
  const preparer: SignOff = { id: 'p', at: 1000, label: 'Q3 — signed off', reviewer: 'Ann', role: 'preparer', note: '', sha256: 'a'.repeat(64), contentSha: 'c'.repeat(64), size: 1, versionId: 'v1', docName: 'Q3' }
  const reviewer: SignOff = { ...preparer, id: 'r', at: 5000, reviewer: 'Bob', role: 'reviewer', contentSha: 'd'.repeat(64), versionId: 'v2' }
  let state = emptyAuditState()
  state = applyKeyed(state, 'signoff:p', preparer)
  state = applyKeyed(state, 'signoff:r', reviewer)
  state = applyKeyed(state, 'edit:e1', { id: 'e1', at: 2000, sheetId: 's1', sheetName: 'Model', who: { name: 'Ann' }, cells: [{ row: 0, col: 1, a1: 'B1', old: 0.05, new: 0.07 }], reason: 'Board guidance' })
  state = applyKeyed(state, 'edit:e2', { id: 'e2', at: 2500, sheetId: 's1', sheetName: 'Model', who: { name: 'Ann' }, cells: [{ row: 2, col: 1, a1: 'B3', old: 100, new: 90 }], undone: true })
  state = applyKeyed(state, 'edit:e0', { id: 'e0', at: 500, sheetId: 's1', sheetName: 'Model', who: { name: 'Ann' }, cells: [{ row: 0, col: 1, a1: 'B1', old: 0.04, new: 0.05 }] })

  const before = book(BEFORE, { names: { DCF_ValuePerShare: 'Model!$B$6', Growth: 'Model!$B$1' } })
  const afterBook = book(AFTER, { names: { DCF_ValuePerShare: 'Model!$B$6', Growth: 'Model!$B$1', Extra: 'Model!$A$7' } })
  const report = buildChangeReport({
    before, after: afterBook, state,
    from: { label: 'Preparer', at: preparer.at, signoff: preparer }, to: { label: 'Reviewer', at: reviewer.at, signoff: reviewer },
    keyOutputs: ['Model!B4', 'Missing_Name'],
    statusOf: (s) => (s.id === 'p' ? 'superseded' : 'signed'),
    now: 9000,
  })

  it('lists input changes from the log (with reason) and from the diff when not logged', () => {
    expect(report.inputs).toEqual([
      { sheet: 'Model', cell: 'B1', old: 0.05, new: 0.07, who: 'Ann', at: 2000, reason: 'Board guidance', source: 'log' },
      expect.objectContaining({ sheet: 'Model', cell: 'B3', old: 100, new: 120, source: 'diff', reason: expect.stringMatching(/Not in the log/) }),
    ])
    expect(report.undone).toBe(1)
  })

  it('lists formula changes, structure and key outputs moved', () => {
    expect(report.formulas).toEqual([{ sheet: 'Model', cell: 'B6', before: '=B4*8', after: '=B4*10' }])
    expect(report.structure.some((s) => s.change === 'Defined name' && String(s.detail).includes('Extra'))).toBe(true)
    const value = report.outputs.find((o) => o.name === 'DCF_ValuePerShare')!
    expect(value).toMatchObject({ ref: 'Model!B6', before: 840, after: 1284, delta: 444, listed: false })
    expect(value.deltaPct).toBeCloseTo(52.857, 2)
    expect(report.outputs.find((o) => o.name === 'Model!B4')).toMatchObject({ before: 105, after: 128.4, listed: true })
    expect(report.outputs.find((o) => o.name === 'Missing_Name')).toMatchObject({ ref: '(not found)' })
    expect(report.outputs.some((o) => o.name === 'Growth')).toBe(false)
  })

  it('lists the sign-off chain with status, and lays out the sheet in sections', () => {
    expect(report.chain.map((c) => `${c.role}:${c.reviewer}:${c.status}`)).toEqual(['Preparer:Ann:Superseded', 'Reviewer:Bob:Signed'])
    const layout = reportCells(report)
    expect(layout.rows[0]).toEqual(['Change Report'])
    expect(Object.keys(layout.sections)).toEqual(['Inputs changed', 'Formulas changed', 'Structure', 'Key outputs moved', 'Sign-off chain'])
    const inputs = layout.sections['Inputs changed']
    expect(layout.rows[inputs.start]).toEqual(['Inputs changed (2)'])
    // Numbers are numbers (no number-stored-as-text triangles); text stays text.
    expect(layout.rows[inputs.start + 2]).toEqual(['Model', 'B1', 0.05, 0.07, 'Ann', new Date(2000).toLocaleString(), 'Board guidance'])
    expect(layout.rows[inputs.start + 3].slice(0, 4)).toEqual(['Model', 'B3', 100, 120])
    const r = layout.rows.findIndex((row) => row[0] === 'DCF_ValuePerShare')
    expect(layout.rows[r].slice(2, 5)).toEqual([840, 1284, 444])
    expect(layout.rows[r][5]).toBeCloseTo(0.52857, 4)
    expect(layout.formats[r][5]).toMatch(/0\.0%/)
    const structure = layout.sections.Structure
    for (const row of layout.rows.slice(structure.start + 2, structure.end + 1)) {
      if (/inserted|deleted/.test(String(row[1]))) expect(typeof row[2]).toBe('number')
    }
  })

  it('without the starting version, reports the log only and says so', () => {
    const logOnly = buildChangeReport({ before: null, after: afterBook, state, from: { label: 'P', at: 1000 }, to: { label: 'Now', at: 9000 } })
    expect(logOnly.inputs.map((i) => i.cell)).toEqual(['B1'])
    expect(logOnly.formulas).toEqual([])
    expect(logOnly.notes.join(' ')).toMatch(/not in Version History/)
  })
})
