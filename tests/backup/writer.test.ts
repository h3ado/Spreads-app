import { afterEach, describe, expect, it, vi } from 'vitest'
import { encodeFile } from '../../src/io'
import { backupRootIn, handleFolder, memoryFolder, zipFolder, zipOf } from '../../src/backup/folder'
import { BACKUP_ROOT, workbookFolder } from '../../src/backup/layout'
import { parseIndex, parseManifest } from '../../src/backup/manifest'
import { BackupQueue } from '../../src/backup/queue'
import { importWorkbook, parseSheetFile, readBackupVersion, scanBackup } from '../../src/backup/restore'
import { BackupWriter, sha256Hex, type VersionInput, versionBytes } from '../../src/backup/writer'
import { FakeDir } from './fake-fs'

const T = Date.UTC(2026, 11, 13, 10, 0, 0)

function workbook(value: string) {
  return { id: 'wb', name: 'Budget', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: value } } } } } }
}

function version(value: string, offset: number, kind: VersionInput['kind'] = 'auto', name = 'Budget'): VersionInput {
  return { docKey: `doc:${name}`, name, savedAt: T + offset, kind, data: JSON.stringify(workbook(value)) }
}

async function setup(keep = 50) {
  const chosen = new FakeDir('iCloud Backups')
  const root = (await backupRootIn(chosen, true)) as FakeDir
  const folder = handleFolder(root)
  const writer = new BackupWriter(folder, { keep: () => keep, appVersion: '9.9.9', now: () => T + 60_000 })
  return { chosen, root, folder, writer }
}

describe('writing versions to the backup folder', () => {
  it('writes the .sheet file (the same bytes as Save), index.json, manifest.json and README.txt', async () => {
    const { chosen, writer } = await setup()
    const result = await writer.write([version('one', 0, 'save')])
    expect(result).toMatchObject({ written: 1, skipped: 0, pruned: 0, workbooks: 1 })
    const dir = workbookFolder('Budget', 'doc:Budget')
    expect(chosen.names()).toEqual([BACKUP_ROOT])
    expect(chosen.names(BACKUP_ROOT)).toEqual(['README.txt', dir, 'manifest.json'].sort())
    expect(chosen.names(`${BACKUP_ROOT}/${dir}`)).toEqual(['2026-12-13T10-00-00.000Z--save.sheet', 'index.json'])

    const file = chosen.text(`${BACKUP_ROOT}/${dir}/2026-12-13T10-00-00.000Z--save.sheet`)!
    const saved = new TextDecoder().decode(await encodeFile('sheet', workbook('one') as never))
    expect(file).toBe(saved)

    const index = parseIndex(chosen.text(`${BACKUP_ROOT}/${dir}/index.json`)!, 'i')
    expect(index.problems).toEqual([])
    expect(index.value).toMatchObject({ docKey: 'doc:Budget', name: 'Budget', versions: [{ kind: 'save', size: new TextEncoder().encode(saved).byteLength, savedAt: '2026-12-13T10:00:00.000Z' }] })
    expect(index.value!.versions[0].sha256).toBe(await sha256Hex(new TextEncoder().encode(saved)))

    const manifest = parseManifest(chosen.text(`${BACKUP_ROOT}/manifest.json`)!, 'm').value!
    expect(manifest).toMatchObject({ appVersion: '9.9.9', workbooks: [{ name: 'Budget', folder: dir, versions: 1 }] })
    expect(chosen.text(`${BACKUP_ROOT}/README.txt`)).toContain('Spreadsheet Backups/')
  })

  it('is incremental: only new versions are written; the same contents twice are skipped', async () => {
    const { chosen, writer } = await setup()
    await writer.write([version('one', 0, 'save')])
    const result = await writer.write([version('one', 0, 'save'), version('two', 1000), version('two', 2000)])
    expect(result).toMatchObject({ written: 1, skipped: 2 })
    const dir = `${BACKUP_ROOT}/${workbookFolder('Budget', 'doc:Budget')}`
    expect(chosen.names(dir)).toEqual(['2026-12-13T10-00-00.000Z--save.sheet', '2026-12-13T10-00-01.000Z--autosave.sheet', 'index.json'])
    expect(parseIndex(chosen.text(`${dir}/index.json`)!, 'i').value!.versions.map((v) => v.kind)).toEqual(['save', 'autosave'])
  })

  it('keeps workbooks apart and lists them all in the manifest', async () => {
    const { chosen, writer } = await setup()
    await writer.write([version('a', 0, 'save', 'Q3/Q4: plan'), version('b', 0, 'save', 'Budget 😀')])
    await writer.write([version('c', 5, 'auto', 'Budget 😀')])
    const manifest = parseManifest(chosen.text(`${BACKUP_ROOT}/manifest.json`)!, 'm').value!
    expect(manifest.workbooks.map((w) => [w.name, w.versions])).toEqual([['Budget 😀', 2], ['Q3/Q4: plan', 1]])
    expect(manifest.workbooks.map((w) => w.folder)).toContain(workbookFolder('Q3/Q4: plan', 'doc:Q3/Q4: plan'))
  })

  it('prunes to the limit, oldest autosaves first, and never writes a version only to delete it', async () => {
    const { chosen, writer } = await setup(2)
    await writer.write([version('s', 0, 'save'), version('a1', 1000)])
    const result = await writer.write([version('a2', 2000), version('a3', 3000)])
    const dir = `${BACKUP_ROOT}/${workbookFolder('Budget', 'doc:Budget')}`
    expect(chosen.names(dir)).toEqual(['2026-12-13T10-00-00.000Z--save.sheet', '2026-12-13T10-00-03.000Z--autosave.sheet', 'index.json'])
    // a1 deleted from disk; a2 was never written (it would have been pruned at once).
    expect(result).toMatchObject({ written: 1, pruned: 1, skipped: 1 })
  })

  it('starts a new index when index.json is damaged, keeping the files', async () => {
    const { chosen, root, writer } = await setup()
    await writer.write([version('one', 0, 'save')])
    const dir = workbookFolder('Budget', 'doc:Budget')
    const wbDir = (await root.getDirectoryHandle(dir)) as FakeDir
    const index = await wbDir.getFileHandle('index.json')
    index.data = new TextEncoder().encode('{ not json')
    const result = await writer.write([version('two', 1000)])
    expect(result.written).toBe(1)
    expect(chosen.names(`${BACKUP_ROOT}/${dir}`)).toHaveLength(3)
  })

  it('a failed write leaves the earlier file untouched (the swap file is discarded)', async () => {
    const { chosen, writer } = await setup()
    await writer.write([version('one', 0, 'save')])
    const before = chosen.text(`${BACKUP_ROOT}/manifest.json`)
    chosen.failWrites = true
    await expect(writer.write([version('two', 1000)])).rejects.toThrow(/disk full/)
    expect(chosen.text(`${BACKUP_ROOT}/manifest.json`)).toBe(before)
  })

  it('refuses names that are not one segment', async () => {
    const { folder } = await setup()
    await expect(folder.write('..', 'x.sheet', new Uint8Array())).rejects.toThrow()
    await expect(folder.write('a', '../x.sheet', new Uint8Array())).rejects.toThrow()
    await expect(folder.read('', 'x.exe', 10)).rejects.toThrow()
  })
})

describe('the queue (debounced, off the critical path)', () => {
  afterEach(() => vi.useRealTimers())

  it('writes a burst once, after the quiet period', async () => {
    vi.useFakeTimers()
    const flushed: VersionInput[][] = []
    const queue = new BackupQueue({ flush: async (batch) => void flushed.push(batch), quietMs: 5000, maxWaitMs: 30_000, idle: (run) => run() })
    queue.push(version('a', 0))
    await vi.advanceTimersByTimeAsync(3000)
    queue.push(version('b', 1000, 'save'))
    queue.push(version('b', 1000, 'save'))
    await vi.advanceTimersByTimeAsync(4999)
    expect(flushed).toEqual([])
    await vi.advanceTimersByTimeAsync(1)
    expect(flushed).toHaveLength(1)
    expect(flushed[0].map((v) => v.kind)).toEqual(['auto', 'save'])
  })

  it('writes at the latest after the maximum wait, even if versions keep coming', async () => {
    vi.useFakeTimers()
    const flushed: number[] = []
    const queue = new BackupQueue({ flush: async (batch) => void flushed.push(batch.length), quietMs: 5000, maxWaitMs: 12_000, idle: (run) => run() })
    for (let i = 0; i < 6; i++) {
      queue.push(version(`v${i}`, i * 1000))
      await vi.advanceTimersByTimeAsync(3000)
    }
    expect(flushed[0]).toBe(4)
  })

  it('flushNow writes at once; clear drops what is pending', async () => {
    const flushed: number[] = []
    const queue = new BackupQueue({ flush: async (batch) => void flushed.push(batch.length), idle: (run) => run() })
    queue.push(version('a', 0))
    await queue.flushNow()
    expect(flushed).toEqual([1])
    queue.push(version('b', 1))
    queue.clear()
    await queue.flushNow()
    expect(flushed).toEqual([1])
    queue.dispose()
  })
})

describe('restoring', () => {
  async function backedUp() {
    const ctx = await setup()
    await ctx.writer.write([version('first', 0, 'save'), version('second', 60_000), version('third', 120_000, 'before-restore')])
    return ctx
  }

  it('lists workbooks and versions, newest first', async () => {
    const { folder } = await backedUp()
    const scan = await scanBackup(folder)
    expect(scan.problems).toEqual([])
    expect(scan.workbooks).toHaveLength(1)
    expect(scan.workbooks[0]).toMatchObject({ name: 'Budget', docKey: 'doc:Budget' })
    expect(scan.workbooks[0].versions.map((v) => v.kind)).toEqual(['recovery', 'autosave', 'save'])
    const opened = await readBackupVersion(folder, scan.workbooks[0], scan.workbooks[0].versions[2])
    expect(opened.changed).toBe(false)
    expect(opened.sheets).toEqual(['Sheet1'])
    expect((opened.data.sheets as Record<string, { cellData: Record<number, Record<number, { v: string }>> }>).s1.cellData[0][0].v).toBe('first')
  })

  it('reports a damaged file and skips it; flags a file changed since the backup', async () => {
    const { folder, root } = await backedUp()
    const scan = await scanBackup(folder)
    const wb = scan.workbooks[0]
    const dir = (await root.getDirectoryHandle(wb.folder)) as FakeDir
    ;(await dir.getFileHandle(wb.versions[0].file)).data = new TextEncoder().encode('{"app":"spreadsheet-app","formatVersion":1,"workb')
    const edited = JSON.parse(new TextDecoder().decode((await dir.getFileHandle(wb.versions[1].file)).data))
    edited.workbook.sheets.s1.name = 'Edited'
    ;(await dir.getFileHandle(wb.versions[1].file)).data = new TextEncoder().encode(JSON.stringify(edited))
    await expect(readBackupVersion(folder, wb, wb.versions[0])).rejects.toThrow(/damaged or incomplete/)
    const changed = await readBackupVersion(folder, wb, wb.versions[1])
    expect(changed.changed).toBe(true)
    expect(changed.sheets).toEqual(['Edited'])
  })

  it('offers .sheet files the index does not list, ignores other files, reports listed files that are missing', async () => {
    const { folder, root } = await backedUp()
    const scan0 = await scanBackup(folder)
    const dir = (await root.getDirectoryHandle(scan0.workbooks[0].folder)) as FakeDir
    ;(await dir.getFileHandle('2026-12-14T08-00-00.000Z--save.sheet', { create: true })).data = versionBytes(JSON.stringify(workbook('copied in')))
    ;(await dir.getFileHandle('notes.txt', { create: true })).data = new TextEncoder().encode('hi')
    await dir.removeEntry(scan0.workbooks[0].versions[2].file)
    const scan = await scanBackup(folder)
    const versions = scan.workbooks[0].versions
    expect(versions[0]).toMatchObject({ file: '2026-12-14T08-00-00.000Z--save.sheet', indexed: false, kind: 'save' })
    expect(versions).toHaveLength(3)
    expect(scan.problems.map((p) => p.message)).toEqual([expect.stringMatching(/missing/)])
  })

  it('imports into Version History, skipping versions already there (by SHA-256) and corrupt files', async () => {
    const { folder, root } = await backedUp()
    const scan = await scanBackup(folder)
    const wb = scan.workbooks[0]
    const dir = (await root.getDirectoryHandle(wb.folder)) as FakeDir
    ;(await dir.getFileHandle(wb.versions[0].file)).data = new TextEncoder().encode('garbage')
    const stored: VersionInput[] = [version('first', 0, 'save')]
    const target = {
      existingShas: async () => new Set(await Promise.all(stored.map((v) => sha256Hex(versionBytes(v.data))))),
      add: async (v: VersionInput) => void stored.push(v),
    }
    const result = await importWorkbook(folder, wb, target)
    expect(result).toMatchObject({ imported: 1, duplicates: 1 })
    expect(result.problems).toHaveLength(1)
    expect(stored.map((v) => v.kind)).toEqual(['save', 'auto'])
    // Again: nothing new.
    const again = await importWorkbook(folder, wb, target)
    expect(again).toMatchObject({ imported: 0, duplicates: 2 })
  })

  it('checks .sheet files strictly', () => {
    const enc = (v: unknown) => new TextEncoder().encode(typeof v === 'string' ? v : JSON.stringify(v))
    expect(() => parseSheetFile(enc({ app: 'other', formatVersion: 1, workbook: {} }))).toThrow(/not a spreadsheet file/)
    expect(() => parseSheetFile(enc({ app: 'spreadsheet-app', formatVersion: 9, workbook: workbook('x') }))).toThrow(/newer version/)
    expect(() => parseSheetFile(enc({ app: 'spreadsheet-app', formatVersion: 1, workbook: { sheetOrder: ['a'], sheets: {} } }))).toThrow(/missing/)
    expect(() => parseSheetFile(enc({ app: 'spreadsheet-app', formatVersion: 1, workbook: { sheetOrder: 'a', sheets: {} } }))).toThrow(/list of sheets/)
    expect(() => parseSheetFile(enc({ app: 'spreadsheet-app', formatVersion: 1, workbook: { sheetOrder: ['__proto__'], sheets: {} } }))).toThrow(/missing/)
    expect(parseSheetFile(versionBytes(JSON.stringify(workbook('ok')))).sheets).toEqual(['Sheet1'])
  })

  it('restores from a backup .zip (Export all versions as .zip) the same way', async () => {
    const memory = memoryFolder()
    await new BackupWriter(memory, { keep: () => 50, appVersion: '1', now: () => T }).write([version('zipped', 0, 'save')])
    const zip = await zipFolder(await zipOf(memory))
    const scan = await scanBackup(zip)
    expect(scan.workbooks.map((w) => w.name)).toEqual(['Budget'])
    const opened = await readBackupVersion(zip, scan.workbooks[0], scan.workbooks[0].versions[0])
    expect(opened.changed).toBe(false)
    await expect(zip.write('', 'x.json', new Uint8Array())).rejects.toThrow(/read only/)
  })

  it('finds the backup root whether the user picked the parent or the backup folder itself', async () => {
    const { chosen } = await backedUp()
    expect((await backupRootIn(chosen, false))?.name).toBe(BACKUP_ROOT)
    const inner = (await chosen.getDirectoryHandle(BACKUP_ROOT)) as FakeDir
    expect(await backupRootIn(inner, false)).toBe(inner)
    expect(await backupRootIn(new FakeDir('Empty'), false)).toBeNull()
  })
})
