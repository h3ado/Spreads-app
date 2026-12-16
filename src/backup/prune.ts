/**
 * Which version files to delete from a workbook's backup folder. Pure.
 *
 * At most `keep` versions per workbook (Backup → "Keep at most N versions", default 50):
 * 1. While there are more than `keep`, the oldest autosave or recovery copy goes first.
 * 2. Saved versions (you pressed Save) are deleted only when, after step 1, there are still
 *    more than 2 × `keep` of them; then the oldest saves go until 2 × `keep` are left.
 * So a workbook folder holds at most `keep` versions, or up to 2 × `keep` when they are all
 * explicit saves. Signed-off versions (`signed`, src/audit-trail) are never deleted and do not
 * count toward the limit.
 */
import type { BackupKind } from './layout'

export const DEFAULT_KEEP = 50
export const MIN_KEEP = 1
export const MAX_KEEP = 1000

export interface PruneEntry {
  file: string
  /** ms since 1970. */
  savedAt: number
  kind: BackupKind
}

export function clampKeep(value: unknown): number {
  const n = typeof value === 'number' ? value : Number(value)
  if (!Number.isFinite(n)) return DEFAULT_KEEP
  return Math.min(MAX_KEEP, Math.max(MIN_KEEP, Math.round(n)))
}

/** The files to delete, oldest first. */
export function backupsToPrune(versions: readonly PruneEntry[], keep: number): string[] {
  const limit = clampKeep(keep)
  const oldestFirst = versions.filter((v) => v.kind !== 'signed').sort((a, b) => a.savedAt - b.savedAt || a.file.localeCompare(b.file))
  let total = oldestFirst.length
  const drop: string[] = []
  for (const version of oldestFirst) {
    if (total <= limit) break
    if (version.kind === 'save') continue
    drop.push(version.file)
    total--
  }
  if (total > 2 * limit) {
    for (const version of oldestFirst) {
      if (total <= 2 * limit) break
      if (version.kind !== 'save') continue
      drop.push(version.file)
      total--
    }
  }
  return drop
}
