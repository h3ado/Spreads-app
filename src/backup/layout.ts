/**
 * Where backups go inside the folder the user chose, and what the files are called. Pure.
 *
 *   <chosen folder>/
 *     Spreadsheet Backups/
 *       README.txt                       what this folder is, and how to restore
 *       manifest.json                    format, app version, the workbooks (manifest.ts)
 *       <workbook name>--<short id>/
 *         index.json                     the workbook's versions with time, kind, size, sha256
 *         2026-12-13T10-15-30.123Z--save.sheet
 *         2026-12-13T10-20-00.000Z--autosave.sheet
 *
 * Each .sheet file is the app's native format, the same bytes Save writes. Names are made safe
 * for macOS, Windows, Linux and the sync services (iCloud Drive, Dropbox, OneDrive): no
 * slashes, colons or other reserved characters, no control or bidi characters, no leading
 * dot, no trailing dot or space, no Windows device names (CON, NUL, COM1…), and short.
 *
 * The desktop shell checks every name the page sends with the same rules
 * (electron/core.cjs `validBackupSegment`); tests/backup/layout.test.ts keeps the two in step.
 */

export const BACKUP_ROOT = 'Spreadsheet Backups'
export const INDEX_FILE = 'index.json'
export const MANIFEST_FILE = 'manifest.json'
export const README_FILE = 'README.txt'
export const SHEET_EXTENSION = '.sheet'

/** How a version came about, as written in file names and index.json. */
/** `signed`: a version signed off in Review › Sign Off (src/audit-trail); never pruned. */
export type BackupKind = 'autosave' | 'save' | 'recovery' | 'signed'
export const BACKUP_KINDS: readonly BackupKind[] = ['autosave', 'save', 'recovery', 'signed']

/** Version history's kinds (src/workbook/versions) ↔ backup kinds. "Before restore" copies are kept as `recovery`. */
export type HistoryKind = 'auto' | 'save' | 'before-restore' | 'signoff'
export const backupKindOf = (kind: HistoryKind): BackupKind => (kind === 'save' ? 'save' : kind === 'auto' ? 'autosave' : kind === 'signoff' ? 'signed' : 'recovery')
export const historyKindOf = (kind: BackupKind): HistoryKind => (kind === 'save' ? 'save' : kind === 'autosave' ? 'auto' : kind === 'signed' ? 'signoff' : 'before-restore')

/** Longest workbook name kept in a folder name (code points). */
export const MAX_NAME_CHARS = 48
/** Longest file or folder name the desktop shell accepts (UTF-16 units). */
export const MAX_SEGMENT_LENGTH = 160

const WINDOWS_RESERVED = /^(con|prn|aux|nul|com[0-9¹²³]|lpt[0-9¹²³])(\..*)?$/i
// Reserved on Windows (and ':' on macOS), path separators, control characters, bidi overrides.
// eslint-disable-next-line no-control-regex
const UNSAFE = /[<>:"/\\|?*\u0000-\u001f\u007f\u0080-\u009f‎‏‪-‮⁦-⁩]/g

/** A workbook name as a folder-name part: safe on every platform, never empty. */
export function sanitiseName(name: string, max = MAX_NAME_CHARS): string {
  let text = String(name ?? '').normalize('NFC').replace(UNSAFE, '-').replace(/\s+/g, ' ').trim()
  text = Array.from(text).slice(0, max).join('').normalize('NFC')
  // No leading dots (hidden files), no trailing dots or spaces (Windows drops them).
  text = text.replace(/^[.\s]+/, '').replace(/[.\s]+$/, '')
  if (!text) text = 'Untitled'
  if (WINDOWS_RESERVED.test(text)) text = `_${text}`
  return text
}

/** FNV-1a (32 bit) of the document key, as 8 hex digits: tells apart workbooks whose names clean up the same. */
export function shortId(docKey: string): string {
  let hash = 0x811c9dc5
  for (const char of String(docKey)) {
    const code = char.codePointAt(0)!
    hash ^= code & 0xff
    hash = Math.imul(hash, 0x01000193) >>> 0
    if (code > 0xff) {
      hash ^= code >>> 8
      hash = Math.imul(hash, 0x01000193) >>> 0
    }
  }
  return hash.toString(16).padStart(8, '0')
}

/** `<name>--<short id>`, the workbook's folder. */
export function workbookFolder(name: string, docKey: string): string {
  return `${sanitiseName(name)}--${shortId(docKey)}`
}

/** `2026-12-13T10-15-30.123Z`: ISO 8601 in UTC with the colons (not allowed on Windows, shown as "/" by Finder) as dashes. */
export function fileTimestamp(savedAt: number): string {
  const date = new Date(Number.isFinite(savedAt) ? savedAt : 0)
  return (Number.isNaN(date.getTime()) ? new Date(0) : date).toISOString().replace(/:/g, '-')
}

/** Reads a file timestamp back (null if it is not one). */
export function parseFileTimestamp(text: string): number | null {
  const match = /^(\d{4}-\d{2}-\d{2})T(\d{2})-(\d{2})-(\d{2})(\.\d{1,3})?Z$/.exec(text)
  if (!match) return null
  const time = Date.parse(`${match[1]}T${match[2]}:${match[3]}:${match[4]}${match[5] ?? ''}Z`)
  return Number.isFinite(time) ? time : null
}

/** Longest branch name kept in a file name (code points). */
export const MAX_BRANCH_CHARS = 32

/**
 * The version's file name, unique among `taken` (two versions in the same millisecond get
 * `-2`, `-3`…). A version on a workbook branch (src/branches) ends with `--<branch name>`.
 */
export function versionFileName(savedAt: number, kind: BackupKind, taken: ReadonlySet<string> = new Set(), branch?: string): string {
  const base = `${fileTimestamp(savedAt)}--${kind}${branch ? `--${sanitiseName(branch, MAX_BRANCH_CHARS)}` : ''}`
  let name = `${base}${SHEET_EXTENSION}`
  for (let n = 2; taken.has(name); n++) name = `${base}-${n}${SHEET_EXTENSION}`
  return name
}

/** What a version file's name says about it (with the branch name, cleaned, for branch versions), or null for any other file. */
export function parseVersionFileName(file: string): { savedAt: number; kind: BackupKind; branch?: string } | null {
  const match = /^(.+?)--(autosave|save|recovery|signed)(?:--(.+?))?(?:-\d{1,4})?\.sheet$/.exec(file)
  if (!match) return null
  const savedAt = parseFileTimestamp(match[1])
  if (savedAt === null) return null
  return match[3] ? { savedAt, kind: match[2] as BackupKind, branch: match[3] } : { savedAt, kind: match[2] as BackupKind }
}

/**
 * Whether a name is one this app could have written: a folder (`kind` 'dir') or a file with
 * one of the extensions it writes. The desktop shell applies the same test to every name.
 */
export function isSafeSegment(segment: string, kind: 'dir' | 'file'): boolean {
  if (typeof segment !== 'string' || !segment || segment.length > MAX_SEGMENT_LENGTH) return false
  if (segment === '.' || segment === '..' || segment.startsWith('.') || /[.\s]$/.test(segment)) return false
  if (segment.normalize('NFC') !== segment) return false
  UNSAFE.lastIndex = 0
  if (UNSAFE.test(segment)) return false
  if (WINDOWS_RESERVED.test(segment)) return false
  if (kind === 'file' && !/\.(sheet|json|txt)$/.test(segment)) return false
  return true
}

/** "37 MB", "812 KB", "0 KB". */
export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 KB'
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`
  if (bytes < 1024 ** 3) return `${(bytes / 1024 ** 2).toFixed(bytes < 10 * 1024 ** 2 ? 1 : 0)} MB`
  return `${(bytes / 1024 ** 3).toFixed(1)} GB`
}

/** "just now", "2 min ago", "3 h ago", "5 days ago". */
export function formatAgo(time: number, now = Date.now()): string {
  const seconds = Math.max(0, Math.round((now - time) / 1000))
  if (seconds < 45) return 'just now'
  const minutes = Math.round(seconds / 60)
  if (minutes < 60) return `${minutes} min ago`
  const hours = Math.round(minutes / 60)
  if (hours < 36) return `${hours} h ago`
  const days = Math.round(hours / 24)
  return `${days} day${days === 1 ? '' : 's'} ago`
}

/** The README.txt written at the top of the backup folder. */
export function readmeText(appVersion: string): string {
  return [
    'Spreadsheet backups',
    '===================',
    '',
    `Written by Spreadsheet ${appVersion} (Help > Backup). This folder holds copies of the versions`,
    'in each workbook\'s Version History, so they survive clearing the browser or moving to another',
    'computer. Nothing here was sent over the network by the app; if this folder is in iCloud Drive,',
    'Dropbox or OneDrive, that service syncs it as it does any other folder.',
    '',
    'Layout',
    '------',
    `${BACKUP_ROOT}/`,
    `  ${README_FILE}        this file`,
    `  ${MANIFEST_FILE}      the list of workbooks (format "spreadsheet-app-backup", version 1)`,
    '  <workbook name>--<id>/',
    `    ${INDEX_FILE}        the workbook's versions: time, kind, size and SHA-256 of each file`,
    '    <time>--<kind>.sheet   one version, in the app\'s own .sheet format (the same as Save)',
    '    <time>--<kind>--<branch>.sheet   a version of a workbook branch (Review > Branches)',
    '',
    'Times are UTC, written like 2026-12-13T10-15-30.123Z (colons are not allowed in file names).',
    'Kinds: "save" (you saved), "autosave" (saved automatically while you worked),',
    '"recovery" (the copy kept just before an old version was restored).',
    '',
    'Each workbook keeps at most the number of versions set in the app (50 unless changed): older',
    'autosaves are deleted first; saved versions are deleted only when there are more than twice',
    'that number of them.',
    '',
    'Restoring',
    '---------',
    'In the app: Help > Backup > Restore, then choose this folder (or its parent). You can open any',
    'version as a new workbook, or import all of a workbook\'s versions into Version History.',
    'You can also open any .sheet file here directly with File > Open.',
    '',
    'Editing or deleting files here by hand is safe for the app (it checks every file it reads),',
    'but a version whose file was changed is marked as changed when you restore.',
    '',
  ].join('\n')
}
