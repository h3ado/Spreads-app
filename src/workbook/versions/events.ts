/**
 * A small event for each version Version History stores, so other features (backups to a
 * folder, src/backup) can follow along without polling IndexedDB; and the way they add
 * versions back (restore from a backup) through the same path, with its thinning.
 */
import type { VersionKind } from './feature'

export interface AddedVersion {
  id: string
  docKey: string
  name: string
  savedAt: number
  kind: VersionKind
  /** The workbook branch (src/branches) for versions not on the main line. */
  branch?: string
  branchName?: string
  /** The workbook as JSON. */
  data: string
}

type Listener = (version: AddedVersion) => void
const listeners = new Set<Listener>()

export function onVersionAdded(listener: Listener): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

/** Called by VersionsFeature after a version is in IndexedDB. Listeners must not throw or block. */
export function emitVersionAdded(version: AddedVersion): void {
  for (const listener of [...listeners]) {
    try {
      listener(version)
    } catch {
      // A listener's failure must never affect saving.
    }
  }
}

export interface VersionImport {
  docKey: string
  name: string
  savedAt: number
  kind: VersionKind
  data: string
  /** The branch a backed-up version belonged to (absent: main). */
  branch?: { id: string; name: string }
}

let importer: ((version: VersionImport) => Promise<void>) | null = null

/** VersionsFeature registers how imported versions are stored (null when it is disposed). */
export function setVersionImporter(next: typeof importer): void {
  importer = next
}

export function versionImporter(): typeof importer {
  return importer
}

/** The branch the open workbook is on (src/branches registers this), for tagging autosaves. */
let branchResolver: (() => { id: string; name: string } | null) | null = null

export function setVersionBranchResolver(next: typeof branchResolver): void {
  branchResolver = next
}

/** `{ branch, branchName }` for a version written now, or {} on the main line. */
export function currentVersionBranch(): { branch?: string; branchName?: string } {
  try {
    const branch = branchResolver?.()
    return branch ? { branch: branch.id, branchName: branch.name } : {}
  } catch {
    return {}
  }
}
