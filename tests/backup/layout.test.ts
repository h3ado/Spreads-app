import { describe, expect, it } from 'vitest'
import * as core from '../../electron/core.cjs'
import {
  backupKindOf, fileTimestamp, formatAgo, formatBytes, historyKindOf, isSafeSegment, parseFileTimestamp, parseVersionFileName, readmeText,
  sanitiseName, shortId, versionFileName, workbookFolder,
} from '../../src/backup/layout'

/** A small deterministic random source for the fuzz cases. */
function rng(seed: number) {
  let s = seed >>> 0
  return () => {
    s = (Math.imul(s ^ (s >>> 15), 0x2c1b3c6d) + 0x9e3779b9) >>> 0
    return s / 2 ** 32
  }
}

const NASTY = ['/', '\\', ':', '*', '?', '"', '<', '>', '|', '\u0000', '\u0007', '\n', '\t', '‮', '⁦', '.', ' ', '..', 'é', 'é', '😀', '👩‍👩‍👧', '中', 'CON', 'nul', 'COM1', 'a', 'Z', '9', '-', '_']

function randomName(next: () => number): string {
  const length = Math.floor(next() * 30)
  let out = ''
  for (let i = 0; i < length; i++) out += NASTY[Math.floor(next() * NASTY.length)]
  return out
}

describe('backup folder and file names', () => {
  it('replaces slashes, colons and other reserved characters', () => {
    expect(sanitiseName('Q3/Q4: plan?')).toBe('Q3-Q4- plan-')
    expect(sanitiseName('a\\b|c*d"e<f>g')).toBe('a-b-c-d-e-f-g')
  })

  it('drops control and bidi characters, collapses spaces, trims dots and spaces', () => {
    expect(sanitiseName('  ..hidden  name.. ')).toBe('hidden name')
    expect(sanitiseName('tab\there\nnew')).toBe('tab-here-new')
    expect(sanitiseName('evil‮txt.exe')).toBe('evil-txt.exe')
  })

  it('keeps emoji and other scripts, normalised to NFC', () => {
    expect(sanitiseName('Budget 😀 2026')).toBe('Budget 😀 2026')
    expect(sanitiseName('Café')).toBe('Café')
    expect(sanitiseName('预算')).toBe('预算')
  })

  it('never returns an empty name or a Windows device name', () => {
    expect(sanitiseName('')).toBe('Untitled')
    expect(sanitiseName('...')).toBe('Untitled')
    expect(sanitiseName('CON')).toBe('_CON')
    expect(sanitiseName('nul.txt')).toBe('_nul.txt')
    expect(sanitiseName('com1')).toBe('_com1')
    expect(sanitiseName('Console')).toBe('Console')
  })

  it('shortens long names without splitting emoji', () => {
    const name = sanitiseName('😀'.repeat(100))
    expect(Array.from(name)).toHaveLength(48)
    expect(name).toBe('😀'.repeat(48))
  })

  it('gives workbooks whose names clean up the same their own folder', () => {
    const a = workbookFolder('a/b', 'doc:a/b')
    const b = workbookFolder('a:b', 'doc:a:b')
    expect(a).not.toBe(b)
    expect(a.startsWith('a-b--')).toBe(true)
    expect(b.startsWith('a-b--')).toBe(true)
    expect(shortId('doc:x')).toMatch(/^[0-9a-f]{8}$/)
    expect(shortId('doc:x')).toBe(shortId('doc:x'))
    expect(shortId('doc:😀')).not.toBe(shortId('doc:😁'))
  })

  it('names version files by UTC time and kind, without colons, unique in the folder', () => {
    const t = Date.UTC(2026, 11, 13, 10, 15, 30, 123)
    expect(fileTimestamp(t)).toBe('2026-12-13T10-15-30.123Z')
    expect(versionFileName(t, 'save')).toBe('2026-12-13T10-15-30.123Z--save.sheet')
    const taken = new Set(['2026-12-13T10-15-30.123Z--save.sheet', '2026-12-13T10-15-30.123Z--save-2.sheet'])
    expect(versionFileName(t, 'save', taken)).toBe('2026-12-13T10-15-30.123Z--save-3.sheet')
    expect(parseVersionFileName('2026-12-13T10-15-30.123Z--save-3.sheet')).toEqual({ savedAt: t, kind: 'save' })
    expect(parseVersionFileName('2026-12-13T10-15-30.123Z--autosave.sheet')).toEqual({ savedAt: t, kind: 'autosave' })
    expect(parseVersionFileName('notes.sheet')).toBeNull()
    expect(parseVersionFileName('2026-12-13T10-15-30.123Z--other.sheet')).toBeNull()
    expect(parseFileTimestamp(fileTimestamp(0))).toBe(0)
    expect(fileTimestamp(Number.NaN)).toBe('1970-01-01T00-00-00.000Z')
  })

  it('maps Version History kinds to backup kinds and back', () => {
    expect(backupKindOf('auto')).toBe('autosave')
    expect(backupKindOf('save')).toBe('save')
    expect(backupKindOf('before-restore')).toBe('recovery')
    for (const kind of ['auto', 'save', 'before-restore'] as const) expect(historyKindOf(backupKindOf(kind))).toBe(kind)
  })

  it('every cleaned name is a safe segment, for the page and the desktop shell alike (fuzzed)', () => {
    const next = rng(42)
    for (let i = 0; i < 3000; i++) {
      const raw = randomName(next)
      const folder = workbookFolder(raw, `doc:${raw}`)
      expect(isSafeSegment(folder, 'dir'), JSON.stringify(raw)).toBe(true)
      expect(core.validBackupSegment(folder, 'dir'), JSON.stringify(raw)).toBe(true)
    }
  })

  it('the page and the desktop shell agree on every name (fuzzed)', () => {
    const next = rng(7)
    const samples = ['index.json', 'manifest.json', 'README.txt', 'x.sheet', 'x.exe', '.hidden.sheet', 'a/b.sheet', '..', 'CON.sheet', 'a .sheet', 'a.sheet.', 'ok--12345678']
    for (let i = 0; i < 3000; i++) samples.push(randomName(next) + (next() < 0.5 ? '.sheet' : ''))
    for (const name of samples) {
      for (const kind of ['dir', 'file'] as const) expect(isSafeSegment(name, kind), `${kind} ${JSON.stringify(name)}`).toBe(core.validBackupSegment(name, kind))
    }
  })

  it('formats sizes and ages for the status line', () => {
    expect(formatBytes(37 * 1024 * 1024)).toBe('37 MB')
    expect(formatBytes(1536)).toBe('2 KB')
    expect(formatBytes(0)).toBe('0 KB')
    expect(formatAgo(0, 120_000)).toBe('2 min ago')
    expect(formatAgo(0, 10_000)).toBe('just now')
    expect(readmeText('1.2.3')).toContain('Spreadsheet 1.2.3')
  })
})
