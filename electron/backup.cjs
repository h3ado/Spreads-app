// @ts-check
/**
 * File operations for backups to a folder the user chose (src/backup), on behalf of the page.
 * Plain Node (no Electron), so tests/desktop/ runs it against temporary folders.
 *
 * The page sends one `dir` name and one `file` name (already checked by core.cjs
 * `validateBackup*`), never a path. Here every operation:
 * - starts from the real path of the chosen folder (`fence`; symlinks in it resolved once);
 * - works in `<fence>/Spreadsheet Backups` (or, for a restore, the backup root found in the
 *   folder picked for it), refusing any folder or file on the way that is a symbolic link;
 * - resolves the real path of the folder it ends up in and checks it is inside the fence;
 * - writes to a hidden temporary file next to the target and renames it over the target, so a
 *   crash or a sync service never sees half a file;
 * - reads only regular files up to the size limit.
 */
const fs = require('node:fs')
const fsp = require('node:fs/promises')
const path = require('node:path')
const core = require('./core.cjs')

class BackupPathError extends Error {}

/** @param {string} target */
async function lstatOrNull(target) {
  try {
    return await fsp.lstat(target)
  } catch (error) {
    if (/** @type {NodeJS.ErrnoException} */ (error).code === 'ENOENT') return null
    throw error
  }
}

/**
 * The backup root inside a folder picked for a restore: its `Spreadsheet Backups` folder, or
 * the folder itself if it is one (named so, or holding a manifest.json). Null if neither.
 * @param {string} chosen real path
 */
async function findBackupBase(chosen) {
  const inner = path.join(chosen, core.BACKUP_ROOT)
  const stat = await lstatOrNull(inner)
  if (stat?.isDirectory() && !stat.isSymbolicLink()) return inner
  if (path.basename(chosen) === core.BACKUP_ROOT) return chosen
  const manifest = await lstatOrNull(path.join(chosen, 'manifest.json'))
  if (manifest?.isFile()) return chosen
  return null
}

/**
 * Resolves (and with `create`, makes) `base/dir`, checking that it is a real folder inside
 * `fence`. Returns its real path, or null if it does not exist (and `create` is off).
 * @param {{ fence: string, base: string }} where @param {string} dir @param {boolean} create
 */
async function resolveDir(where, dir, create) {
  const fence = await fsp.realpath(where.fence)
  /** @type {string[]} */
  const steps = [where.base]
  if (dir) steps.push(path.join(where.base, dir))
  for (const step of steps) {
    let stat = await lstatOrNull(step)
    if (!stat && create) {
      await fsp.mkdir(step).catch((error) => {
        if (/** @type {NodeJS.ErrnoException} */ (error).code !== 'EEXIST') throw error
      })
      stat = await lstatOrNull(step)
    }
    if (!stat) return null
    if (stat.isSymbolicLink() || !stat.isDirectory()) throw new BackupPathError('not a folder')
    const real = await fsp.realpath(step)
    if (!core.isInsideFolder(fence, real)) throw new BackupPathError('outside the backup folder')
  }
  return fsp.realpath(steps[steps.length - 1])
}

/**
 * @param {{ fence: string, base: string }} where
 * @param {string} dir @param {string} file @param {Uint8Array} data
 */
async function writeBackupFile(where, dir, file, data) {
  if (!core.validBackupSegment(file, 'file') || (dir && !core.validBackupSegment(dir, 'dir'))) throw new BackupPathError('bad name')
  const folder = await resolveDir(where, dir, true)
  if (!folder) throw new BackupPathError('no folder')
  const target = path.join(folder, file)
  const existing = await lstatOrNull(target)
  if (existing && (existing.isSymbolicLink() || !existing.isFile())) throw new BackupPathError('not a regular file')
  const temp = path.join(folder, `.${file}.${process.pid}.${Date.now()}.${Math.random().toString(36).slice(2, 8)}.tmp`)
  try {
    // 'wx': never follows or reuses something already there.
    await fsp.writeFile(temp, data, { flag: 'wx' })
    await fsp.rename(temp, target)
  } catch (error) {
    await fsp.rm(temp, { force: true }).catch(() => undefined)
    throw error
  }
}

/**
 * @param {{ fence: string, base: string }} where @param {string} dir @param {string} file @param {number} maxBytes
 * @returns {Promise<{ ok: true, data: Uint8Array | null } | { ok: false, error: 'too-large' | 'refused' }>}
 */
async function readBackupFile(where, dir, file, maxBytes) {
  if (!core.validBackupSegment(file, 'file') || (dir && !core.validBackupSegment(dir, 'dir'))) return { ok: false, error: 'refused' }
  let folder
  try {
    folder = await resolveDir(where, dir, false)
  } catch {
    return { ok: false, error: 'refused' }
  }
  if (!folder) return { ok: true, data: null }
  const target = path.join(folder, file)
  const stat = await lstatOrNull(target)
  if (!stat) return { ok: true, data: null }
  if (stat.isSymbolicLink() || !stat.isFile()) return { ok: false, error: 'refused' }
  const limit = Math.min(maxBytes, core.MAX_BACKUP_READ)
  if (stat.size > limit) return { ok: false, error: 'too-large' }
  // Read through a handle opened without following links, and stop at the limit even if the file grows meanwhile.
  const handle = await fsp.open(target, fs.constants.O_RDONLY | (fs.constants.O_NOFOLLOW ?? 0))
  try {
    const buffer = Buffer.alloc(Math.min(limit + 1, Math.max(stat.size, 0) + 1))
    let length = 0
    while (length < buffer.length) {
      const { bytesRead } = await handle.read(buffer, length, buffer.length - length, length)
      if (!bytesRead) break
      length += bytesRead
    }
    // It grew while being read: past the limit, or changing under us (a sync in progress).
    if (length > stat.size) return { ok: false, error: length > limit ? 'too-large' : 'refused' }
    return { ok: true, data: new Uint8Array(buffer.buffer, buffer.byteOffset, length) }
  } finally {
    await handle.close()
  }
}

/**
 * Folders and files in `dir` with names the app could have written; symbolic links, hidden and
 * temporary files are left out.
 * @param {{ fence: string, base: string }} where @param {string} dir
 * @returns {Promise<Array<{ name: string, kind: 'file' | 'directory' }> | null>}
 */
async function listBackupDir(where, dir) {
  if (dir && !core.validBackupSegment(dir, 'dir')) return null
  let folder
  try {
    folder = await resolveDir(where, dir, false)
  } catch {
    return null
  }
  if (!folder) return []
  /** @type {Array<{ name: string, kind: 'file' | 'directory' }>} */
  const out = []
  for (const entry of await fsp.readdir(folder, { withFileTypes: true })) {
    if (out.length >= 20_000) break
    if (entry.isDirectory() && core.validBackupSegment(entry.name, 'dir')) out.push({ name: entry.name, kind: 'directory' })
    else if (entry.isFile() && core.validBackupSegment(entry.name, 'file')) out.push({ name: entry.name, kind: 'file' })
  }
  return out
}

/** @param {{ fence: string, base: string }} where @param {string} dir @param {string} file */
async function removeBackupFile(where, dir, file) {
  if (!dir || !core.validBackupSegment(dir, 'dir') || !core.validBackupSegment(file, 'file') || !file.endsWith('.sheet')) throw new BackupPathError('bad name')
  const folder = await resolveDir(where, dir, false)
  if (!folder) return
  const target = path.join(folder, file)
  const stat = await lstatOrNull(target)
  if (!stat) return
  if (stat.isSymbolicLink() || !stat.isFile()) throw new BackupPathError('not a regular file')
  await fsp.unlink(target)
}

/**
 * Where backups go for a configured folder: the fence is the folder itself (real path), the base
 * its `Spreadsheet Backups` folder.
 * @param {string} folder
 */
async function backupLocation(folder) {
  const fence = await fsp.realpath(folder)
  const stat = await fsp.stat(fence)
  if (!stat.isDirectory()) throw new BackupPathError('not a folder')
  return { fence, base: path.join(fence, core.BACKUP_ROOT) }
}

/**
 * A folder picked for a restore: fenced to itself, based on the backup root found in it.
 * @param {string} folder
 * @returns {Promise<{ fence: string, base: string } | null>}
 */
async function restoreLocation(folder) {
  const fence = await fsp.realpath(folder)
  const base = await findBackupBase(fence)
  return base ? { fence, base } : null
}

module.exports = { BackupPathError, backupLocation, restoreLocation, findBackupBase, resolveDir, writeBackupFile, readBackupFile, listBackupDir, removeBackupFile }
