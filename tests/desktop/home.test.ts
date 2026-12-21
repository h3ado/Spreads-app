import { mkdirSync, mkdtempSync, rmSync, symlinkSync, utimesSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import * as core from '../../electron/core.cjs'
import * as home from '../../electron/home.cjs'

/**
 * The desktop shell's Home channels (src/app/home over electron/preload.cjs `home`): argument
 * checks in core.cjs, the allow-list and the folder listing in home.cjs, against throwaway
 * folders in the system's temp directory (never the user's own folders or recent files).
 */

describe('Home IPC arguments', () => {
  it('takes one absolute, normalised path of a type the app opens', () => {
    expect(core.validateHomePath({ path: '/a/b/Budget.sheet' })).toEqual({ path: '/a/b/Budget.sheet' })
    expect(core.validateHomePath({ path: '/a/b/Data.CSV' })).toEqual({ path: '/a/b/Data.CSV' })
    for (const bad of [null, 'x', 7, [], {}, { path: '' }, { path: 'rel/Budget.sheet' }, { path: '/a/../b/Budget.sheet' }, { path: '/a/./Budget.sheet' }, { path: '/a//Budget.sheet' },
      { path: '/a/b/notes.txt' }, { path: '/a/b/app.exe' }, { path: '/a/b/noext' }, { path: '/a/b\u0000.sheet' }, { path: `/${'a'.repeat(5000)}.sheet` }, { path: ['/a.sheet'] }, { path: 1 }]) {
      expect(core.validateHomePath(bad), JSON.stringify(bad)).toBeNull()
    }
  })

  it('home:list takes only the subfolder switch', () => {
    expect(core.validateHomeList({ recursive: true })).toEqual({ recursive: true })
    expect(core.validateHomeList({ recursive: 'yes' })).toEqual({ recursive: false })
    expect(core.validateHomeList(undefined)).toEqual({ recursive: false })
    expect(core.validateHomeList({ recursive: true, folder: '/etc' })).toEqual({ recursive: true })
  })

  it('home.json keeps only a valid absolute folder', () => {
    expect(core.parseHomeConfig({ folder: '/Users/me/Documents/Spreads' })).toEqual({ folder: '/Users/me/Documents/Spreads' })
    expect(core.parseHomeConfig({ folder: 'Documents' })).toEqual({ folder: null })
    expect(core.parseHomeConfig({ folder: '/a/../etc' })).toEqual({ folder: null })
    expect(core.parseHomeConfig(null)).toEqual({ folder: null })
  })

  it('forgets one recent file', () => {
    expect(core.forgetRecent(['/a.sheet', '/b.csv'], '/a.sheet')).toEqual(['/b.csv'])
    expect(core.forgetRecent(['/a.sheet'], '/c.sheet')).toEqual(['/a.sheet'])
  })
})

describe('Home folder listing and allow-list (temp folders)', () => {
  let dir: string
  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'spreads-home-test-'))
  })
  afterEach(() => rmSync(dir, { recursive: true, force: true }))

  const touch = (file: string, at: number, text = 'x') => {
    writeFileSync(file, text)
    utimesSync(file, at, at)
  }

  it('lists one level by default, only workbook types, newest first, skipping hidden files', async () => {
    const root = join(dir, 'Spreads')
    mkdirSync(join(root, 'Sub'), { recursive: true })
    touch(join(root, 'Old.sheet'), 1_000_000)
    touch(join(root, 'New.xlsx'), 2_000_000, 'abcd')
    touch(join(root, 'notes.txt'), 3_000_000)
    touch(join(root, '.hidden.sheet'), 3_000_000)
    touch(join(root, 'Sub', 'Deep.csv'), 4_000_000)
    const listed = await home.listFolder(root, { home: dir })
    expect(listed.files.map((f) => f.name)).toEqual(['New.xlsx', 'Old.sheet'])
    expect(listed.files[0]).toMatchObject({ ext: 'xlsx', folder: '~/Spreads', size: 4, exists: true, modified: 2_000_000_000, path: join(root, 'New.xlsx') })
    expect(listed.truncated).toBe(false)
    const deep = await home.listFolder(root, { recursive: true, home: dir })
    expect(deep.files.map((f) => f.name)).toEqual(['Deep.csv', 'New.xlsx', 'Old.sheet'])
    expect(deep.files[0].folder).toBe('~/Spreads/Sub')
  })

  it('caps the depth at three levels and the count', async () => {
    const root = join(dir, 'R')
    const levels = [root, join(root, 'a'), join(root, 'a', 'b'), join(root, 'a', 'b', 'c')]
    mkdirSync(levels[3], { recursive: true })
    levels.forEach((level, i) => touch(join(level, `L${i + 1}.sheet`), 1_000_000 + i))
    const listed = await home.listFolder(root, { recursive: true, maxDepth: 10 })
    expect(listed.files.map((f) => f.name).sort()).toEqual(['L1.sheet', 'L2.sheet', 'L3.sheet'])
    for (let i = 0; i < 5; i++) touch(join(root, `many${i}.csv`), 1_000_000)
    const capped = await home.listFolder(root, { maxFiles: 3 })
    expect(capped.files).toHaveLength(3)
    expect(capped.truncated).toBe(true)
    expect(home.MAX_FILES).toBe(2000)
    expect(home.MAX_DEPTH).toBe(3)
  })

  it('stops at the time limit with what it found', async () => {
    const root = join(dir, 'T')
    mkdirSync(root)
    for (let i = 0; i < 4; i++) touch(join(root, `f${i}.sheet`), 1_000_000)
    let clock = 0
    const listed = await home.listFolder(root, { timeLimitMs: 2, now: () => clock++ })
    expect(listed.timedOut).toBe(true)
    expect(listed.files.length).toBeLessThan(4)
  })

  it('skips hidden folders, packages, node_modules and links', async () => {
    const root = join(dir, 'S')
    for (const sub of ['.git', 'node_modules', 'Tool.app', 'Photos Library.photoslibrary', 'Q1.2026', 'ok']) {
      mkdirSync(join(root, sub), { recursive: true })
      touch(join(root, sub, `${sub.replace(/\W/g, '')}.sheet`), 1_000_000)
    }
    const outside = join(dir, 'outside')
    mkdirSync(outside)
    touch(join(outside, 'secret.sheet'), 1_000_000)
    symlinkSync(outside, join(root, 'link-to-outside'))
    symlinkSync(join(outside, 'secret.sheet'), join(root, 'linked.sheet'))
    const listed = await home.listFolder(root, { recursive: true })
    expect(listed.files.map((f) => f.name).sort()).toEqual(['Q12026.sheet', 'ok.sheet'])
    for (const name of ['.git', 'node_modules', 'Tool.app', 'X.photoslibrary', 'Lib.framework', '__MACOSX']) expect(home.skipFolder(name), name).toBe(true)
    for (const name of ['Q1.2026', 'Budgets', 'v1.0']) expect(home.skipFolder(name), name).toBe(false)
  })

  it('throws for a missing folder (the page says it was moved or deleted)', async () => {
    await expect(home.listFolder(join(dir, 'gone'))).rejects.toMatchObject({ code: 'ENOENT' })
  })

  it('shortens the home folder to ~', () => {
    expect(home.shortenFolder('/Users/me/Documents/Spreads', '/Users/me')).toBe('~/Documents/Spreads')
    expect(home.shortenFolder('/Users/me', '/Users/me')).toBe('~')
    expect(home.shortenFolder('/Users/meg/x', '/Users/me')).toBe('/Users/meg/x')
    expect(home.shortenFolder('/Volumes/x', '/Users/me')).toBe('/Volumes/x')
  })

  it('marks recent files that are gone', async () => {
    const there = join(dir, 'there.sheet')
    touch(there, 1_000_000)
    const info = await home.recentInfo([there, join(dir, 'gone.sheet')], dir)
    expect(info.map((f) => [f.name, f.exists, f.folder])).toEqual([['there.sheet', true, '~'], ['gone.sheet', false, '~']])
    expect(info[1]).toMatchObject({ modified: null, size: null })
  })

  it('allows only recent files and files inside the folder (real paths), of types the app opens', async () => {
    const root = join(dir, 'Spreads')
    const outside = join(dir, 'Elsewhere')
    mkdirSync(join(root, 'Sub'), { recursive: true })
    mkdirSync(outside)
    const inside = join(root, 'Sub', 'In.sheet')
    const recentFile = join(outside, 'Recent.xlsx')
    const stranger = join(outside, 'Stranger.sheet')
    const text = join(root, 'notes.txt')
    for (const f of [inside, recentFile, stranger, text]) touch(f, 1_000_000)
    // A link inside the folder that leads out of it, named like a workbook.
    symlinkSync(stranger, join(root, 'escape.sheet'))
    symlinkSync(outside, join(root, 'escape-dir'))
    symlinkSync(text, join(root, 'disguised.sheet'))
    const allowed = { recent: [recentFile], folder: root, purpose: 'open' as const }
    const real = (p: string) => home.allowedHomePath({ path: p }, allowed)

    expect(await real(inside)).toMatch(/Spreads\/Sub\/In\.sheet$/)
    expect(await real(recentFile)).toMatch(/Elsewhere\/Recent\.xlsx$/)
    expect(await real(stranger)).toBeNull()
    expect(await real(join(root, 'escape.sheet'))).toBeNull()
    expect(await real(join(root, 'escape-dir', 'Stranger.sheet'))).toBeNull()
    expect(await real(join(root, 'disguised.sheet'))).toBeNull()
    expect(await real(text)).toBeNull()
    expect(await real(`${root}/../Elsewhere/Stranger.sheet`)).toBeNull()
    expect(await real(join(root, 'missing.sheet'))).toBeNull()
    expect(await home.allowedHomePath({ path: 'Sub/In.sheet' }, allowed)).toBeNull()
    expect(await home.allowedHomePath('x', allowed)).toBeNull()
    // No folder chosen: only the recent list.
    expect(await home.allowedHomePath({ path: inside }, { ...allowed, folder: null })).toBeNull()
    // A folder whose name starts like the chosen one is not inside it.
    const sibling = join(dir, 'Spreads2')
    mkdirSync(sibling)
    touch(join(sibling, 'x.sheet'), 1_000_000)
    expect(await real(join(sibling, 'x.sheet'))).toBeNull()
    // Reveal follows the same rule; forget only takes recent entries (even when the file is gone).
    expect(await home.allowedHomePath({ path: inside }, { ...allowed, purpose: 'reveal' })).not.toBeNull()
    expect(await home.allowedHomePath({ path: inside }, { ...allowed, purpose: 'forget' })).toBeNull()
    const gone = join(dir, 'gone.sheet')
    expect(await home.allowedHomePath({ path: gone }, { recent: [gone], folder: null, purpose: 'forget' })).toBe(gone)
    expect(await home.allowedHomePath({ path: gone }, { recent: [gone], folder: null, purpose: 'open' })).toBeNull()
  })
})
