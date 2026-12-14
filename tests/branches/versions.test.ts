import type { IWorkbookData } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { parseVersionFileName, versionFileName } from '../../src/backup/layout'
import { parseIndex } from '../../src/backup/manifest'
import { BRANCHES_RESOURCE, readBranches, referencedVersions, withBranches } from '../../src/branches/model'
import { BranchVersions, sha256, type VersionStorage } from '../../src/branches/versions'
import { decodeFile, encodeFile, FileReport } from '../../src/io'
import { BRANCH_EMBED_LIMIT, clearEmbeddedSnapshots, embeddedSnapshot, lastBranchEmbed, setBranchEmbedProvider } from '../../src/io/branch-embed'
import type { AddedVersion } from '../../src/workbook/versions/events'
import type { VersionRecord } from '../../src/workbook/versions/feature'
import { versionsToDropTagged } from '../../src/workbook/versions/thinning'

function memory(): VersionStorage & { records: Map<string, VersionRecord> } {
  const records = new Map<string, VersionRecord>()
  return {
    records,
    get: async (id) => records.get(id),
    put: async (record) => void records.set(record.id, structuredClone(record)),
    all: async (docKey) => [...records.values()].filter((r) => r.docKey === docKey),
  }
}

describe('branch snapshots in Version History', () => {
  it('tags versions with the branch, pins them, and reports them to backups', async () => {
    const storage = memory()
    const emitted: AddedVersion[] = []
    const versions = new BranchVersions(storage, (v) => emitted.push(v))
    const main = await versions.save({ docKey: 'doc:Book', name: 'Book', line: 'main', lineName: 'main', data: '{"a":1}' })
    const branch = await versions.save({ docKey: 'doc:Book', name: 'Book', line: 'b-1', lineName: 'what-if', data: '{"a":2}', label: 'Before switching to main' })
    expect(main.record).toMatchObject({ kind: 'save', keep: true, pinned: true })
    expect(main.record.branch).toBeUndefined()
    expect(branch.record).toMatchObject({ branch: 'b-1', branchName: 'what-if', pinned: true, label: 'Before switching to main' })
    expect(branch.sha256).toBe(await sha256('{"a":2}'))
    expect(emitted.map((v) => v.branch)).toEqual([undefined, 'b-1'])
  })

  it('loads only versions of this document and line, checking the base hash', async () => {
    const storage = memory()
    const versions = new BranchVersions(storage, () => {})
    const saved = await versions.save({ docKey: 'doc:Book', name: 'Book', line: 'b-1', lineName: 'x', data: '{"x":1}' })
    expect(await versions.load(saved.record.id, 'doc:Book', 'b-1')).toBe('{"x":1}')
    expect(await versions.load(saved.record.id, 'doc:Book', 'main')).toBeNull()
    expect(await versions.load(saved.record.id, 'doc:Other', 'any')).toBeNull()
    expect(await versions.load(saved.record.id, 'doc:Book', 'any', saved.sha256)).toBe('{"x":1}')
    expect(await versions.load(saved.record.id, 'doc:Book', 'any', 'f'.repeat(64))).toBeNull()
  })

  it('unpins snapshots the metadata no longer names', async () => {
    const storage = memory()
    const versions = new BranchVersions(storage, () => {})
    const a = await versions.save({ docKey: 'doc:Book', name: 'Book', line: 'main', lineName: 'main', data: '{}' })
    const b = await versions.save({ docKey: 'doc:Book', name: 'Book', line: 'b-1', lineName: 'x', data: '{}' })
    expect(await versions.repin('doc:Book', new Set([a.record.id]))).toBe(1)
    expect(storage.records.get(a.record.id)?.pinned).toBe(true)
    expect(storage.records.get(b.record.id)?.pinned).toBeUndefined()
  })

  it('moves snapshots to the new name when the document is saved under one', async () => {
    const storage = memory()
    const versions = new BranchVersions(storage, () => {})
    const a = await versions.save({ docKey: 'doc:Untitled', name: 'Untitled', line: 'main', lineName: 'main', data: '{}' })
    expect(await versions.adopt([a.record.id, 'missing'], 'doc:Untitled', 'doc:Budget')).toBe(1)
    expect(await versions.load(a.record.id, 'doc:Budget', 'main')).toBe('{}')
    expect(await versions.load(a.record.id, 'doc:Untitled', 'main')).toBeNull()
  })

  it('thins each line on its own and never drops pinned versions', () => {
    const hour = 3_600_000
    const now = 100 * 24 * hour
    // Two autosaves in the same old hour on main and on a branch; one pinned old version.
    const versions = [
      { id: 'm1', savedAt: now - 5 * hour }, { id: 'm2', savedAt: now - 5 * hour + 60_000 },
      { id: 'b1', savedAt: now - 5 * hour, branch: 'b-1' }, { id: 'b2', savedAt: now - 5 * hour + 60_000, branch: 'b-1' },
      { id: 'p', savedAt: now - 50 * 24 * hour, pinned: true, branch: 'b-1' }, { id: 'p2', savedAt: now - 50 * 24 * hour + 1, branch: 'b-1' },
    ]
    expect(versionsToDropTagged(versions, now).sort()).toEqual(['b1', 'm1'])
    // Limits count per line: two per line keeps both lines' newest two.
    expect(versionsToDropTagged([{ id: 'x1', savedAt: now - 1 }, { id: 'x2', savedAt: now - 2 }, { id: 'x3', savedAt: now - 3 }, { id: 'y1', savedAt: now - 1, branch: 'b' }, { id: 'y2', savedAt: now - 2, branch: 'b' }], now, 2)).toEqual(['x3'])
  })
})

describe('branches in .sheet files', () => {
  afterEach(() => {
    setBranchEmbedProvider(null)
    clearEmbeddedSnapshots()
  })

  const state = readBranches({ version: 1, current: 'main', mainHeadVersionId: undefined, branches: [{ id: 'b-1', name: 'what-if', baseVersionId: 'v-base', baseSha256: '', createdAt: 1, headVersionId: 'v-head' }] })
  const workbook = () => withBranches({ id: 'wb', name: 'Book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'S', cellData: { 0: { 0: { v: 1 } } } } }, resources: [] as Array<{ name: string; data: string }> }, state) as unknown as IWorkbookData
  const snapshot = (value: number, colour = '#ff0000') => JSON.stringify({ id: 'wb', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'S', cellData: { 0: { 0: { v: value, s: { bg: { rgb: colour } } } } } } } })

  it('round-trips branch metadata and the snapshots it names', async () => {
    expect([...referencedVersions(state)].sort()).toEqual(['v-base', 'v-head'])
    setBranchEmbedProvider(async () => [
      { id: 'v-base', savedAt: 5, data: snapshot(1) },
      { id: 'v-head', branch: 'b-1', branchName: 'what-if', savedAt: 6, data: snapshot(2, 'url(javascript:alert(1))') },
    ])
    const bytes = await encodeFile('sheet', workbook())
    const text = new TextDecoder().decode(bytes)
    expect(text.startsWith('{"app":"spreadsheet-app","formatVersion":1,"workbook":')).toBe(true)
    expect(JSON.parse(text).branchSnapshots['v-head']).toMatchObject({ branch: 'b-1', branchName: 'what-if', savedAt: 6 })
    expect(lastBranchEmbed()).toMatchObject({ embedded: true })

    const decoded = await decodeFile('Book.sheet', bytes)
    const meta = decoded.resources?.find((r) => r.name === BRANCHES_RESOURCE)
    expect(readBranches(JSON.parse(meta!.data))).toEqual(state)
    expect(JSON.parse(embeddedSnapshot('v-base')!.data).sheets.s1.cellData[0][0].v).toBe(1)
    // Embedded workbooks are untrusted input, cleaned like the main one.
    const head = JSON.parse(embeddedSnapshot('v-head')!.data)
    expect(head.sheets.s1.cellData[0][0].v).toBe(2)
    expect(JSON.stringify(head)).not.toContain('javascript')
    expect(embeddedSnapshot('v-head')!.branch).toBe('b-1')
  })

  it('keeps branch history out of the file over 20 MB', async () => {
    const big = 'x'.repeat(BRANCH_EMBED_LIMIT)
    setBranchEmbedProvider(async () => [{ id: 'v-base', savedAt: 1, data: JSON.stringify({ sheets: {}, big }) }])
    const bytes = await encodeFile('sheet', workbook())
    expect(JSON.parse(new TextDecoder().decode(bytes)).branchSnapshots).toBeUndefined()
    expect(lastBranchEmbed()).toMatchObject({ embedded: false })
  })

  it('reports that other formats hold only the current branch', async () => {
    const report = new FileReport()
    await encodeFile('csv', workbook(), { report })
    expect(report.items.map((item) => item.message).join(' ')).toMatch(/Branches are not saved in \.csv: only the current branch \("main"\)/)
  })

  it('a file without snapshots clears those of an earlier file', async () => {
    setBranchEmbedProvider(async () => [{ id: 'v-base', savedAt: 5, data: snapshot(1) }])
    await decodeFile('Book.sheet', await encodeFile('sheet', workbook()))
    expect(embeddedSnapshot('v-base')).not.toBeNull()
    setBranchEmbedProvider(null)
    await decodeFile('Book.sheet', await encodeFile('sheet', workbook()))
    expect(embeddedSnapshot('v-base')).toBeNull()
  })
})

describe('branch versions in backups', () => {
  it('names files with the branch and reads them back', () => {
    const file = versionFileName(Date.UTC(2026, 11, 14, 10, 0, 0), 'save', new Set(), 'what-if: Q1/Q2')
    expect(file).toBe('2026-12-14T10-00-00.000Z--save--what-if- Q1-Q2.sheet')
    expect(parseVersionFileName(file)).toEqual({ savedAt: Date.UTC(2026, 11, 14, 10, 0, 0), kind: 'save', branch: 'what-if- Q1-Q2' })
    expect(parseVersionFileName('2026-12-14T10-00-00.000Z--autosave-2.sheet')).toEqual({ savedAt: Date.UTC(2026, 11, 14, 10, 0, 0), kind: 'autosave' })
  })

  it('keeps the branch in index.json (an optional field; format version 1)', () => {
    const index = {
      format: 'spreadsheet-app-backup-index', formatVersion: 1, id: '0123abcd', docKey: 'doc:Book', name: 'Book', updatedAt: '2026-12-14T10:00:00.000Z',
      versions: [
        { file: '2026-12-14T10-00-00.000Z--save--what-if.sheet', savedAt: '2026-12-14T10:00:00.000Z', kind: 'save', size: 10, sha256: 'a'.repeat(64), branch: { id: 'b-1', name: 'what-if' } },
        { file: '2026-12-14T10-00-01.000Z--save.sheet', savedAt: '2026-12-14T10:00:01.000Z', kind: 'save', size: 10, sha256: 'b'.repeat(64), branch: { id: '../x', name: 'bad' } },
      ],
    }
    const parsed = parseIndex(JSON.stringify(index), 'index.json')
    expect(parsed.value?.versions.map((v) => v.branch)).toEqual([{ id: 'b-1', name: 'what-if' }, undefined])
  })
})
