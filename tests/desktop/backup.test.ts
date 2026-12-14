import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import * as backup from '../../electron/backup.cjs'
import * as core from '../../electron/core.cjs'

/**
 * The desktop shell's backup channels (src/backup over electron/preload.cjs): argument checks
 * in core.cjs, and the file operations in backup.cjs against throwaway folders in the system's
 * temp directory (never the user's own folders).
 */

const data = new TextEncoder().encode('{"app":"spreadsheet-app"}')

describe('backup IPC arguments', () => {
  it('accepts one workbook folder and one file name', () => {
    expect(core.validateBackupWrite({ dir: 'Budget--0123abcd', file: '2026-12-13T10-00-00.000Z--save.sheet', data })).toMatchObject({ dir: 'Budget--0123abcd' })
    expect(core.validateBackupWrite({ dir: '', file: 'manifest.json', data })).toMatchObject({ dir: '', file: 'manifest.json' })
    expect(core.validateBackupWrite({ dir: 'Budget 😀--0123abcd', file: 'index.json', data })).not.toBeNull()
  })

  it('refuses paths, escapes and odd names', () => {
    const bad = [
      '..', '.', '../x', 'a/b', 'a\\b', '/abs', 'C:\\x', 'C:', 'a:b', 'x\u0000y', '.hidden', 'trailing.', 'trailing ', '', 'CON', 'con.json', 'NUL', 'com1', 'LPT9.sheet',
      'e\u0301', 'a\u202Eb', 'a'.repeat(161), 'x?.sheet', 'x*', '<x>', 'x|y', '"x"',
    ]
    for (const name of bad) {
      // '' as the folder is the backup root itself, which is fine.
      if (name) expect(core.validateBackupWrite({ dir: name, file: 'index.json', data }), `dir ${JSON.stringify(name)}`).toBeNull()
      expect(core.validateBackupWrite({ dir: '', file: name, data }), `file ${JSON.stringify(name)}`).toBeNull()
    }
    for (const file of ['../index.json', 'a/index.json', 'x.exe', 'x.sheet.lnk', 'x', 'index.JSON']) expect(core.validateBackupWrite({ dir: '', file, data }), file).toBeNull()
  })

  it('refuses wrong types, missing data and huge data', () => {
    expect(core.validateBackupWrite(null)).toBeNull()
    expect(core.validateBackupWrite({ dir: '', file: 'x.json', data: 'text' })).toBeNull()
    expect(core.validateBackupWrite({ dir: '', file: 'x.json', data: [1, 2] })).toBeNull()
    expect(core.validateBackupWrite({ dir: 5, file: 'x.json', data })).toBeNull()
    const huge = { byteLength: core.MAX_FILE_BYTES + 1 }
    Object.setPrototypeOf(huge, Uint8Array.prototype)
    expect(core.validateBackupWrite({ dir: '', file: 'x.json', data: huge })).toBeNull()
  })

  it('reads and lists only the backup or restore folder, with a capped size', () => {
    expect(core.validateBackupRead({ root: 'backup', dir: '', file: 'manifest.json', maxBytes: 10 })).toEqual({ root: 'backup', dir: '', file: 'manifest.json', maxBytes: 10 })
    expect(core.validateBackupRead({ root: 'restore', dir: 'a--0123abcd', file: 'x.sheet', maxBytes: 1e15 })?.maxBytes).toBe(core.MAX_BACKUP_READ)
    expect(core.validateBackupRead({ root: 'home', dir: '', file: 'x.json', maxBytes: 10 })).toBeNull()
    expect(core.validateBackupRead({ root: 'backup', dir: '', file: 'x.json', maxBytes: 0 })).toBeNull()
    expect(core.validateBackupRead({ root: 'backup', dir: '', file: 'x.json', maxBytes: 1.5 })).toBeNull()
    expect(core.validateBackupList({ root: 'backup', dir: '' })).toEqual({ root: 'backup', dir: '' })
    expect(core.validateBackupList({ root: 'backup', dir: '..' })).toBeNull()
  })

  it('deletes only old version files inside a workbook folder', () => {
    expect(core.validateBackupRemove({ dir: 'a--0123abcd', file: 'x.sheet' })).toEqual({ dir: 'a--0123abcd', file: 'x.sheet' })
    expect(core.validateBackupRemove({ dir: 'a--0123abcd', file: 'index.json' })).toBeNull()
    expect(core.validateBackupRemove({ dir: '', file: 'x.sheet' })).toBeNull()
    expect(core.validateBackupRemove({ dir: '..', file: 'x.sheet' })).toBeNull()
  })

  it('takes a folder dialog purpose, and reads stored settings defensively', () => {
    expect(core.validateChooseFolder({ purpose: 'backup' })).toBe('backup')
    expect(core.validateChooseFolder({ purpose: 'restore' })).toBe('restore')
    expect(core.validateChooseFolder({ purpose: '/etc' })).toBeNull()
    expect(core.parseBackupConfig({ folder: '/Users/me/Dropbox' }).folder).toBe('/Users/me/Dropbox')
    expect(core.parseBackupConfig({ folder: 'relative/path' }).folder).toBeNull()
    expect(core.parseBackupConfig({ folder: '/a/../b' }).folder).toBeNull()
    expect(core.parseBackupConfig(null).folder).toBeNull()
  })

  it('compares real paths by parts', () => {
    expect(core.isInsideFolder('/a/b', '/a/b')).toBe(true)
    expect(core.isInsideFolder('/a/b', '/a/b/c/d')).toBe(true)
    expect(core.isInsideFolder('/a/b', '/a/bc')).toBe(false)
    expect(core.isInsideFolder('/a/b', '/a')).toBe(false)
    expect(core.isInsideFolder('/a/b', 'relative')).toBe(false)
  })
})

describe('backup file operations (temp folders)', () => {
  let tmp: string
  let chosen: string
  let outside: string

  beforeEach(() => {
    tmp = mkdtempSync(join(tmpdir(), 'sheet-backup-test-'))
    chosen = join(tmp, 'Chosen')
    outside = join(tmp, 'Outside')
    mkdirSync(chosen)
    mkdirSync(outside)
    writeFileSync(join(outside, 'secret.json'), '{"secret":true}')
  })
  afterEach(() => rmSync(tmp, { recursive: true, force: true }))

  it('writes inside <folder>/Spreadsheet Backups atomically, reads and lists it back', async () => {
    const where = await backup.backupLocation(chosen)
    await backup.writeBackupFile(where, '', 'manifest.json', data)
    await backup.writeBackupFile(where, 'Budget 😀--0123abcd', '2026-12-13T10-00-00.000Z--save.sheet', data)
    await backup.writeBackupFile(where, 'Budget 😀--0123abcd', '2026-12-13T10-00-00.000Z--save.sheet', new TextEncoder().encode('v2'))
    const root = join(chosen, 'Spreadsheet Backups')
    expect(readdirSync(root).sort()).toEqual(['Budget 😀--0123abcd', 'manifest.json'])
    // No temporary files left behind.
    expect(readdirSync(join(root, 'Budget 😀--0123abcd'))).toEqual(['2026-12-13T10-00-00.000Z--save.sheet'])
    expect(readFileSync(join(root, 'Budget 😀--0123abcd', '2026-12-13T10-00-00.000Z--save.sheet'), 'utf8')).toBe('v2')
    const read = await backup.readBackupFile(where, '', 'manifest.json', 1000)
    expect(read.ok && new TextDecoder().decode(read.data!)).toBe('{"app":"spreadsheet-app"}')
    expect(await backup.readBackupFile(where, '', 'missing.json', 1000)).toEqual({ ok: true, data: null })
    expect(await backup.listBackupDir(where, '')).toEqual(expect.arrayContaining([{ name: 'manifest.json', kind: 'file' }, { name: 'Budget 😀--0123abcd', kind: 'directory' }]))
    await backup.removeBackupFile(where, 'Budget 😀--0123abcd', '2026-12-13T10-00-00.000Z--save.sheet')
    expect(readdirSync(join(root, 'Budget 😀--0123abcd'))).toEqual([])
  })

  it('refuses a huge file to read', async () => {
    const where = await backup.backupLocation(chosen)
    await backup.writeBackupFile(where, '', 'big.json', new Uint8Array(5000))
    expect(await backup.readBackupFile(where, '', 'big.json', 4999)).toEqual({ ok: false, error: 'too-large' })
    const ok = await backup.readBackupFile(where, '', 'big.json', 5000)
    expect(ok.ok && ok.data?.byteLength).toBe(5000)
  })

  it('never follows a symbolic link out of the folder (workbook folder, file, or the backup root itself)', async () => {
    const where = await backup.backupLocation(chosen)
    await backup.writeBackupFile(where, '', 'manifest.json', data)
    const root = join(chosen, 'Spreadsheet Backups')
    symlinkSync(outside, join(root, 'Evil--0123abcd'), 'dir')
    symlinkSync(join(outside, 'secret.json'), join(root, 'link.json'))
    await expect(backup.writeBackupFile(where, 'Evil--0123abcd', 'x.sheet', data)).rejects.toThrow()
    expect(await backup.readBackupFile(where, 'Evil--0123abcd', 'secret.json', 1000)).toEqual({ ok: false, error: 'refused' })
    expect(await backup.readBackupFile(where, '', 'link.json', 1000)).toEqual({ ok: false, error: 'refused' })
    await expect(backup.writeBackupFile(where, '', 'link.json', data)).rejects.toThrow()
    await expect(backup.removeBackupFile(where, 'Evil--0123abcd', 'secret.sheet')).rejects.toThrow()
    expect(await backup.listBackupDir(where, 'Evil--0123abcd')).toBeNull()
    // Links are left out of listings.
    expect((await backup.listBackupDir(where, ''))?.map((e) => e.name)).toEqual(['manifest.json'])
    expect(readFileSync(join(outside, 'secret.json'), 'utf8')).toBe('{"secret":true}')
    expect(readdirSync(outside)).toEqual(['secret.json'])

    // The backup root replaced by a link to somewhere else.
    const other = join(tmp, 'Other')
    mkdirSync(other)
    symlinkSync(outside, join(other, 'Spreadsheet Backups'), 'dir')
    const otherWhere = await backup.backupLocation(other)
    await expect(backup.writeBackupFile(otherWhere, '', 'manifest.json', data)).rejects.toThrow()
    expect(readdirSync(outside)).toEqual(['secret.json'])
  })

  it('a chosen folder that is itself a link is followed once, and fenced at its real path', async () => {
    const link = join(tmp, 'Link to Chosen')
    symlinkSync(chosen, link, 'dir')
    const where = await backup.backupLocation(link)
    await backup.writeBackupFile(where, '', 'manifest.json', data)
    expect(readdirSync(join(chosen, 'Spreadsheet Backups'))).toEqual(['manifest.json'])
  })

  it('refuses names with slashes, dots and Windows device names even if a caller skips core.cjs', async () => {
    const where = await backup.backupLocation(chosen)
    for (const [dir, file] of [['..', 'x.json'], ['', '../x.json'], ['a/b', 'x.json'], ['', 'CON.json'], ['', 'x.exe'], ['', '.x.json']]) {
      await expect(backup.writeBackupFile(where, dir, file, data), `${dir}/${file}`).rejects.toThrow()
      expect(await backup.readBackupFile(where, dir, file, 100), `${dir}/${file}`).toEqual({ ok: false, error: 'refused' })
    }
    expect(readdirSync(tmp).sort()).toEqual(['Chosen', 'Outside'])
  })

  it('finds the backups in a folder picked for a restore (the parent or the backup folder itself)', async () => {
    const where = await backup.backupLocation(chosen)
    await backup.writeBackupFile(where, '', 'manifest.json', data)
    expect((await backup.restoreLocation(chosen))?.base).toMatch(/Spreadsheet Backups$/)
    const inner = await backup.restoreLocation(join(chosen, 'Spreadsheet Backups'))
    expect(inner?.base).toBe(inner?.fence)
    expect(await backup.restoreLocation(outside)).toBeNull()
  })
})
