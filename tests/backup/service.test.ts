import { beforeEach, describe, expect, it } from 'vitest'
import { BackupService, statusLine } from '../../src/backup/service'
import { getBackupSettings, getBackupStatus, reconnectBackup, setBackupSettings, setBackupStatus } from '../../src/backup/settings'
import { parseBackupSettings } from '../../src/backup/settings'
import { BACKUP_ROOT } from '../../src/backup/layout'
import { FakeDir } from './fake-fs'

/**
 * The service around a folder handle: the permission-lapsed state ("Backup paused — click to
 * reconnect"), reconnecting inside a click, and the status line. Node has no IndexedDB, so
 * Version History is empty here and the handle isn't stored: the writer itself is covered in
 * writer.test.ts.
 */

const version = (value: string, offset: number) => ({
  docKey: 'doc:Budget', name: 'Budget', savedAt: Date.UTC(2026, 11, 13) + offset, kind: 'save' as const,
  data: JSON.stringify({ sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: value } } } } } }),
})

describe('backup service', () => {
  beforeEach(() => {
    setBackupSettings({ target: null, folderName: null, auto: true, keep: 50, last: null })
    setBackupStatus({ state: 'off' })
  })

  it('backs up to a chosen folder and reports the last backup', async () => {
    const service = new BackupService()
    const folder = new FakeDir('Dropbox')
    await service.useHandle(folder)
    expect(getBackupSettings()).toMatchObject({ target: 'web', folderName: 'Dropbox', auto: true })
    expect(getBackupStatus().state).toBe('ready')
    service.enqueue(version('one', 0))
    await service.flushPending()
    expect(folder.names(BACKUP_ROOT)).toContain('manifest.json')
    expect(getBackupSettings().last?.workbooks).toBe(1)
    expect(statusLine().text).toMatch(/^Last backup: just now · 1 workbook · \d+ KB$/)
    service.dispose()
  })

  it('pauses when the browser permission lapses, drops nothing silently, and reconnects on a click', async () => {
    const service = new BackupService()
    const folder = new FakeDir('iCloud')
    await service.useHandle(folder)
    // A new session: the browser asks again before the page may write.
    folder.permission = 'prompt'
    folder.answer = 'prompt'
    service.enqueue(version('two', 1000))
    await service.flushPending()
    expect(getBackupStatus().state).toBe('paused')
    expect(statusLine()).toMatchObject({ kind: 'warning', text: expect.stringMatching(/Backup paused/) })
    // Paused: new versions wait in Version History for the catch-up after reconnecting.
    service.enqueue(version('three', 2000))
    // The user clicks "Backup paused — click to reconnect" and says no: still paused.
    await reconnectBackup()
    expect(getBackupStatus().state).toBe('paused')
    // …and yes.
    folder.answer = 'granted'
    await reconnectBackup()
    expect(getBackupStatus().state).toBe('ready')
    service.dispose()
  })

  it('shows a failure instead of failing silently', async () => {
    const service = new BackupService()
    const folder = new FakeDir('Full disk')
    await service.useHandle(folder)
    folder.failWrites = true
    service.enqueue(version('x', 0))
    await service.flushPending()
    expect(getBackupStatus()).toMatchObject({ state: 'error', message: 'The disk is full.' })
    expect(statusLine()).toMatchObject({ kind: 'error', text: 'Backup failed: The disk is full.' })
    service.dispose()
  })

  it('does nothing with versions when automatic backup is off or no folder is chosen', async () => {
    const service = new BackupService()
    service.enqueue(version('x', 0))
    await service.flushPending()
    expect(getBackupStatus().state).not.toBe('working')
    const folder = new FakeDir('F')
    await service.useHandle(folder)
    setBackupSettings({ auto: false })
    const before = folder.text(`${BACKUP_ROOT}/manifest.json`)
    service.enqueue(version('y', 5))
    await service.flushPending()
    expect(folder.text(`${BACKUP_ROOT}/manifest.json`)).toBe(before)
    await service.forget()
    expect(getBackupSettings().target).toBeNull()
    service.dispose()
  })

  it('reads stored settings defensively', () => {
    expect(parseBackupSettings('garbage')).toMatchObject({ target: null, auto: true, keep: 50 })
    expect(parseBackupSettings(JSON.stringify({ target: 'web', folderName: 'X', keep: 5000, auto: false, last: { at: 1, workbooks: 2, bytes: 3 } })))
      .toEqual({ target: 'web', folderName: 'X', keep: 1000, auto: false, last: { at: 1, workbooks: 2, bytes: 3 } })
    expect(parseBackupSettings(JSON.stringify({ target: 'ftp', last: { at: 'x' } }))).toMatchObject({ target: null, last: null })
  })
})
