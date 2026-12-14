import { describe, expect, it } from 'vitest'
import {
  emptyIndex, finishIndex, manifestEntry, manifestTotals, MAX_JSON_BYTES, parseIndex, parseManifest, toJson, updateManifest, type WorkbookIndex,
} from '../../src/backup/manifest'
import { backupsToPrune, clampKeep, DEFAULT_KEEP, type PruneEntry } from '../../src/backup/prune'

const SHA = 'a'.repeat(64)
const T = Date.UTC(2026, 11, 13, 10, 0, 0)

function sampleIndex(): WorkbookIndex {
  const index = emptyIndex('0123abcd', 'doc:Budget', 'Budget', T)
  index.versions.push(
    { file: '2026-12-13T10-05-00.000Z--save.sheet', savedAt: '2026-12-13T10:05:00.000Z', kind: 'save', size: 120, sha256: SHA },
    { file: '2026-12-13T10-01-00.000Z--autosave.sheet', savedAt: '2026-12-13T10:01:00.000Z', kind: 'autosave', size: 100, sha256: 'b'.repeat(64) },
  )
  return finishIndex(index, T + 1000)
}

describe('index.json', () => {
  it('round-trips and sorts oldest first', () => {
    const index = sampleIndex()
    expect(index.versions.map((v) => v.kind)).toEqual(['autosave', 'save'])
    const parsed = parseIndex(toJson(index), 'x/index.json')
    expect(parsed.problems).toEqual([])
    expect(parsed.value).toEqual(index)
  })

  it('also reads bytes (UTF-8)', () => {
    expect(parseIndex(new TextEncoder().encode(toJson(sampleIndex())), 'i').value?.name).toBe('Budget')
  })

  it('refuses what is not an index, a newer format, or too large', () => {
    for (const text of ['', 'null', '[]', '42', '"x"', '{', '{"format":"other","formatVersion":1}', '{"format":"spreadsheet-app-backup-index"}']) {
      const parsed = parseIndex(text, 'i')
      expect(parsed.value, text).toBeNull()
      expect(parsed.problems.length, text).toBe(1)
    }
    expect(parseIndex(JSON.stringify({ ...sampleIndex(), formatVersion: 2 }), 'i').problems[0].message).toMatch(/newer version/)
    expect(parseIndex(' '.repeat(MAX_JSON_BYTES + 1), 'i').problems[0].message).toMatch(/too large/)
    expect(parseIndex(new Uint8Array([0xff, 0xfe, 0x00]), 'i').problems[0].message).toMatch(/not valid JSON/)
  })

  it('drops version entries of the wrong shape and reports each', () => {
    const good = sampleIndex().versions[0]
    const bad: unknown[] = [
      null, 1, 'x', [], {},
      { ...good, file: '../escape.sheet' },
      { ...good, file: 'sub/dir.sheet' },
      { ...good, file: 'x.exe' },
      { ...good, file: '.hidden.sheet' },
      { ...good, savedAt: 'yesterday' },
      { ...good, savedAt: 12 },
      { ...good, kind: 'deleted' },
      { ...good, size: -1 },
      { ...good, size: 1.5 },
      { ...good, size: '10' },
      { ...good, sha256: 'xyz' },
      { ...good, sha256: SHA.toUpperCase() },
    ]
    const parsed = parseIndex(JSON.stringify({ ...sampleIndex(), versions: [good, ...bad, good] }), 'i')
    expect(parsed.value?.versions).toEqual([good])
    // Every bad entry, plus the duplicate.
    expect(parsed.problems).toHaveLength(bad.length + 1)
  })

  it('refuses a bad id, a missing name or no version list; ignores unknown fields; cleans control characters', () => {
    expect(parseIndex(JSON.stringify({ ...sampleIndex(), id: '../../x' }), 'i').value).toBeNull()
    expect(parseIndex(JSON.stringify({ ...sampleIndex(), name: 7 }), 'i').value).toBeNull()
    expect(parseIndex(JSON.stringify({ ...sampleIndex(), versions: {} }), 'i').value).toBeNull()
    const parsed = parseIndex(JSON.stringify({ ...sampleIndex(), extra: { deep: true }, name: 'Bud\u0000get‮' }), 'i')
    expect(parsed.value?.name).toBe('Budget')
    expect(parsed.value && 'extra' in parsed.value).toBe(false)
  })

  it('never throws on fuzzed input', () => {
    let seed = 1
    const next = () => (seed = (seed * 16807) % 2147483647) / 2147483647
    const pieces = ['{', '}', '[', ']', '"format"', ':', ',', '"spreadsheet-app-backup-index"', '"versions"', '1', 'null', '"x"', 'true', '"formatVersion"', '1e999', '-0', '"\\u0000"']
    const base = toJson(sampleIndex())
    for (let i = 0; i < 2000; i++) {
      let text: string
      if (i % 2) text = Array.from({ length: Math.floor(next() * 40) }, () => pieces[Math.floor(next() * pieces.length)]).join('')
      else {
        // Mutate a valid index: cut it, or splice in junk.
        const at = Math.floor(next() * base.length)
        text = base.slice(0, at) + pieces[Math.floor(next() * pieces.length)] + base.slice(at + Math.floor(next() * 5))
      }
      expect(() => parseIndex(text, 'i')).not.toThrow()
      expect(() => parseManifest(text, 'm')).not.toThrow()
    }
  })
})

describe('manifest.json', () => {
  it('adds, replaces and totals workbooks', () => {
    const index = sampleIndex()
    let manifest = updateManifest(null, manifestEntry(index, 'Budget--0123abcd'), 'Budget--0123abcd', '0.1.0', T)
    expect(manifest.workbooks).toEqual([{ id: '0123abcd', name: 'Budget', folder: 'Budget--0123abcd', versions: 2, bytes: 220, lastSavedAt: '2026-12-13T10:05:00.000Z' }])
    manifest = updateManifest(manifest, { ...manifest.workbooks[0], versions: 3, bytes: 300 }, 'Budget--0123abcd', '0.1.0', T)
    expect(manifest.workbooks).toHaveLength(1)
    manifest = updateManifest(manifest, { ...manifest.workbooks[0], id: '99999999', name: 'Accounts', folder: 'Accounts--99999999' }, 'Accounts--99999999', '0.1.0', T)
    expect(manifest.workbooks.map((w) => w.name)).toEqual(['Accounts', 'Budget'])
    expect(manifestTotals(manifest)).toEqual({ workbooks: 2, versions: 6, bytes: 600 })
    const parsed = parseManifest(toJson(manifest), 'm')
    expect(parsed.value).toEqual(manifest)
  })

  it('drops bad workbook entries (folder names that escape, wrong types)', () => {
    const good = { id: '0123abcd', name: 'B', folder: 'B--0123abcd', versions: 1, bytes: 1, lastSavedAt: '2026-12-13T10:05:00.000Z' }
    const json = { format: 'spreadsheet-app-backup', formatVersion: 1, appVersion: '1', updatedAt: '2026-12-13T10:05:00.000Z', workbooks: [good, { ...good, folder: '..' }, { ...good, folder: 'a/b' }, { ...good, versions: 'many' }, 5] }
    const parsed = parseManifest(JSON.stringify(json), 'm')
    expect(parsed.value?.workbooks).toEqual([good])
    expect(parsed.problems).toHaveLength(4)
  })
})

describe('pruning a workbook folder', () => {
  const v = (n: number, kind: PruneEntry['kind']): PruneEntry => ({ file: `${String(n).padStart(3, '0')}-${kind}.sheet`, savedAt: n * 1000, kind })

  it('keeps everything up to the limit', () => {
    expect(backupsToPrune([v(1, 'autosave'), v(2, 'save')], 2)).toEqual([])
  })

  it('deletes the oldest autosaves and recovery copies first', () => {
    const list = [v(1, 'autosave'), v(2, 'save'), v(3, 'recovery'), v(4, 'autosave'), v(5, 'save')]
    expect(backupsToPrune(list, 3)).toEqual(['001-autosave.sheet', '003-recovery.sheet'])
  })

  it('keeps explicit saves up to twice the limit, then deletes the oldest of them', () => {
    const saves = Array.from({ length: 7 }, (_, i) => v(i + 1, 'save'))
    expect(backupsToPrune(saves, 3)).toEqual(['001-save.sheet'])
    expect(backupsToPrune([...saves, v(10, 'autosave')], 3)).toEqual(['010-autosave.sheet', '001-save.sheet'])
    expect(backupsToPrune(saves.slice(0, 6), 3)).toEqual([])
  })

  it('clamps the limit', () => {
    expect(clampKeep('x')).toBe(DEFAULT_KEEP)
    expect(clampKeep(0)).toBe(1)
    expect(clampKeep(99999)).toBe(1000)
    expect(clampKeep(7.4)).toBe(7)
  })
})
