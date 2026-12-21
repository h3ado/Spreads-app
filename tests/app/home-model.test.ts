import { describe, expect, it } from 'vitest'
import * as shell from '../../electron/home.cjs'
import { entriesFor, extensionOf, fileTone, formatModified, formatSize, nextRow, searchEntries, skipFolder, sortEntries, visibleEntries, type HomeEntry } from '../../src/app/home/model'
import { walkFolder, type WalkDir, type WalkFile } from '../../src/app/home/walk'

/** The Home page's list logic (src/app/home/model.ts) and the browser's folder walker (walk.ts). */

const entry = (key: string, extra: Partial<HomeEntry> = {}): HomeEntry => ({
  key,
  name: key.split('/').pop() ?? key,
  ext: extensionOf(key),
  folder: '',
  modified: null,
  size: null,
  exists: true,
  canOpen: true,
  recent: false,
  inFolder: false,
  ...extra,
})

describe('Home lists', () => {
  const recent = [entry('/d/Budget.sheet', { modified: 300, recent: true }), entry('/x/Report.xlsx', { modified: 100, recent: true }), entry('/x/Gone.csv', { exists: false, canOpen: false, recent: true })]
  const folder = [entry('/d/Budget.sheet', { modified: 300, size: 12, folder: '~/d', inFolder: true }), entry('/d/Plan 10.sheet', { modified: 200, inFolder: true }), entry('/d/Plan 2.sheet', { modified: 50, inFolder: true })]

  it('Recent, Spreads folder, and All with each file once', () => {
    expect(entriesFor('recent', recent, folder).map((e) => e.key)).toEqual(['/d/Budget.sheet', '/x/Report.xlsx', '/x/Gone.csv'])
    expect(entriesFor('recent', recent, folder)[0].inFolder).toBe(true)
    expect(entriesFor('folder', recent, folder).map((e) => [e.key, e.recent])).toEqual([['/d/Budget.sheet', true], ['/d/Plan 10.sheet', false], ['/d/Plan 2.sheet', false]])
    const all = entriesFor('all', recent, folder)
    expect(all.map((e) => e.key)).toEqual(['/d/Budget.sheet', '/x/Report.xlsx', '/x/Gone.csv', '/d/Plan 10.sheet', '/d/Plan 2.sheet'])
    // The merged entry is in both lists and takes the folder's details where the recent one has none.
    expect(all[0]).toMatchObject({ recent: true, inFolder: true, size: 12, folder: '~/d' })
  })

  it('searches names by every word, ignoring case and accents', () => {
    const list = [entry('/a/Résumé 2026.sheet'), entry('/a/Budget plan.xlsx'), entry('/a/plan-old.csv')]
    expect(searchEntries(list, 'resume').map((e) => e.name)).toEqual(['Résumé 2026.sheet'])
    expect(searchEntries(list, 'PLAN').map((e) => e.name)).toEqual(['Budget plan.xlsx', 'plan-old.csv'])
    expect(searchEntries(list, 'plan budget').map((e) => e.name)).toEqual(['Budget plan.xlsx'])
    expect(searchEntries(list, '  ')).toHaveLength(3)
    expect(searchEntries(list, 'nothing')).toEqual([])
  })

  it('sorts by last modified (undated last, in list order) or by name (natural order)', () => {
    const list = [entry('/a/b.sheet', { modified: null }), entry('/a/Plan 10.sheet', { modified: 5 }), entry('/a/a.sheet', { modified: null }), entry('/a/Plan 2.sheet', { modified: 9 })]
    expect(sortEntries(list, 'modified').map((e) => e.name)).toEqual(['Plan 2.sheet', 'Plan 10.sheet', 'b.sheet', 'a.sheet'])
    expect(sortEntries(list, 'name').map((e) => e.name)).toEqual(['a.sheet', 'b.sheet', 'Plan 2.sheet', 'Plan 10.sheet'])
    expect(visibleEntries('all', recent, folder, 'plan', 'name').map((e) => e.name)).toEqual(['Plan 2.sheet', 'Plan 10.sheet'])
  })

  it('colours file icons by type', () => {
    expect(fileTone('sheet')).toBe('blue')
    expect(fileTone('xlsx')).toBe('green')
    expect(fileTone('xlsm')).toBe('green')
    expect(fileTone('csv')).toBe('teal')
    expect(fileTone('ods')).toBe('orange')
    expect(fileTone('parquet')).toBe('purple')
    expect(fileTone('sheet', false)).toBe('slate')
  })

  it('formats sizes and modified times', () => {
    expect(formatSize(null)).toBe('')
    expect(formatSize(1)).toBe('1 byte')
    expect(formatSize(999)).toBe('999 bytes')
    expect(formatSize(12_345)).toBe('12.3 KB')
    expect(formatSize(345_678_901)).toBe('346 MB')
    const now = new Date(2026, 11, 21, 15, 0).getTime()
    expect(formatModified(new Date(2026, 11, 21, 9, 5).getTime(), now, 'en-GB')).toBe('Today, 09:05')
    expect(formatModified(new Date(2026, 11, 20, 23, 0).getTime(), now, 'en-GB')).toBe('Yesterday, 23:00')
    expect(formatModified(new Date(2026, 2, 4).getTime(), now, 'en-GB')).toBe('4 Mar')
    expect(formatModified(new Date(2025, 2, 4).getTime(), now, 'en-GB')).toBe('4 Mar 2025')
    expect(formatModified(null, now)).toBe('')
  })

  it('moves between rows with the arrow, Home/End and page keys', () => {
    expect(nextRow('ArrowDown', 0, 3)).toBe(1)
    expect(nextRow('ArrowDown', 2, 3)).toBe(2)
    expect(nextRow('ArrowUp', 0, 3)).toBe(0)
    expect(nextRow('End', 0, 3)).toBe(2)
    expect(nextRow('Home', 2, 3)).toBe(0)
    expect(nextRow('PageDown', 0, 30)).toBe(10)
    expect(nextRow('Enter', 0, 3)).toBeNull()
    expect(nextRow('ArrowDown', 0, 0)).toBeNull()
  })

  it('skips the same folders as the desktop shell', () => {
    for (const name of ['.git', 'node_modules', '__MACOSX', 'Tool.app', 'Lib.framework', 'X.photoslibrary', 'Q1.2026', 'Budgets', 'v1.0', 'My.Pages', 'a.bundle', '']) {
      expect(skipFolder(name), name).toBe(shell.skipFolder(name))
    }
    expect([...shell.PACKAGE_EXTENSIONS].every((ext: string) => skipFolder(`x.${ext}`))).toBe(true)
  })
})

describe('the browser folder walker', () => {
  const file = (name: string, lastModified = 1, size = 10): WalkFile => ({ kind: 'file', name, getFile: async () => ({ lastModified, size }) })
  const dir = (name: string, children: Array<WalkFile | WalkDir>): WalkDir => ({
    kind: 'directory',
    name,
    async *values() {
      yield* children
    },
  })
  const tree = dir('Spreads', [
    file('Top.sheet', 5),
    file('readme.txt'),
    file('.hidden.sheet'),
    dir('Sub', [file('Mid.xlsx', 4), dir('Deeper', [file('Low.csv', 3), dir('Deepest', [file('TooDeep.sheet')])])]),
    dir('.git', [file('x.sheet')]),
    dir('node_modules', [file('y.sheet')]),
    dir('Tool.app', [file('z.sheet')]),
  ])
  const extensions = ['.sheet', '.xlsx', '.csv']

  it('lists one level, or three with subfolders, skipping hidden folders and packages', async () => {
    expect((await walkFolder(tree, { recursive: false, extensions })).files.map((f) => f.path.join('/'))).toEqual(['Top.sheet'])
    const deep = await walkFolder(tree, { recursive: true, extensions })
    expect(deep.files.map((f) => f.path.join('/'))).toEqual(['Top.sheet', 'Sub/Mid.xlsx', 'Sub/Deeper/Low.csv'])
    expect(deep.files[0]).toMatchObject({ name: 'Top.sheet', ext: 'sheet', modified: 5, size: 10 })
  })

  it('stops at the file cap and the time limit', async () => {
    const many = dir('M', Array.from({ length: 10 }, (_, i) => file(`f${i}.sheet`)))
    const capped = await walkFolder(many, { recursive: false, extensions, maxFiles: 4 })
    expect(capped.files).toHaveLength(4)
    expect(capped.truncated).toBe(true)
    let clock = 0
    const slow = await walkFolder(many, { recursive: false, extensions, timeLimitMs: 5, now: () => clock++ })
    expect(slow.timedOut).toBe(true)
    expect(slow.files.length).toBeLessThan(10)
  })

  it('a missing folder throws (moved or deleted); a broken subfolder is skipped', async () => {
    const gone: WalkDir = { kind: 'directory', name: 'gone', values: () => ({ [Symbol.asyncIterator]: () => ({ next: () => Promise.reject(Object.assign(new Error('gone'), { name: 'NotFoundError' })) }) }) }
    await expect(walkFolder(gone, { recursive: false, extensions })).rejects.toMatchObject({ name: 'NotFoundError' })
    const parent = dir('P', [file('ok.sheet'), { ...gone, name: 'broken' }])
    expect((await walkFolder(parent, { recursive: true, extensions })).files.map((f) => f.name)).toEqual(['ok.sheet'])
  })
})
