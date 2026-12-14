/**
 * Workbook branch snapshots inside a native .sheet file (src/branches).
 *
 * Branch metadata always travels in the workbook (the `SHEET_BRANCHES_PLUGIN` resource); the
 * snapshots it refers to (each branch's base and the other lines' latest states) live in
 * Version History on this computer. Save also embeds them in the file, next to `workbook`,
 * when they total at most 20 MB:
 *
 *   { "app", "formatVersion": 1, "workbook": {...}, "branchSnapshots": { "<version id>":
 *     { "branch"?: "<branch id>", "branchName"?: "...", "savedAt": 0, "workbook": {...} } } }
 *
 * Older readers ignore the extra key, so the format version stays 1. Over the limit, the
 * history is kept on this computer only and the Branches UI says so.
 *
 * Reading: every embedded workbook is untrusted input, cleaned like the main workbook (plain
 * colours, safe picture sources) and held here until the branches feature stores the ones
 * its metadata names in Version History (tagged with this document and branch).
 */

export const BRANCH_EMBED_LIMIT = 20 * 1024 * 1024
/** Most snapshots read from one file. */
const MAX_EMBEDDED = 400

export interface EmbeddedSnapshot {
  id: string
  branch?: string
  branchName?: string
  savedAt: number
  /** The workbook as JSON. */
  data: string
}

type Provider = (workbook: unknown) => Promise<EmbeddedSnapshot[] | null>

let provider: Provider | null = null
/** What the last save did with branch history (for the Branches UI). */
let lastSave: { embedded: boolean; bytes: number; at: number } | null = null
let stash = new Map<string, EmbeddedSnapshot>()

/** The branches feature says which snapshots a workbook being saved needs (null: none). */
export function setBranchEmbedProvider(next: Provider | null): void {
  provider = next
}

export function lastBranchEmbed(): typeof lastSave {
  return lastSave
}

/** The snapshots to embed in a .sheet for `workbook`, or null (none, or over the limit). */
export async function branchSnapshotsToEmbed(workbook: unknown): Promise<EmbeddedSnapshot[] | null> {
  if (!provider) return null
  let snapshots: EmbeddedSnapshot[] | null = null
  try {
    snapshots = await provider(workbook)
  } catch {
    snapshots = null
  }
  if (!snapshots?.length) return null
  const bytes = snapshots.reduce((sum, s) => sum + s.data.length, 0)
  const embedded = bytes <= BRANCH_EMBED_LIMIT
  lastSave = { embedded, bytes, at: Date.now() }
  return embedded ? snapshots : null
}

/** The `"branchSnapshots": {...}` member (with its leading comma), written without parsing the snapshots again. */
export function branchSnapshotsJson(snapshots: EmbeddedSnapshot[]): string {
  const entries = snapshots.map((s) => {
    const meta = [
      s.branch ? `"branch":${JSON.stringify(s.branch)}` : '',
      s.branchName ? `"branchName":${JSON.stringify(s.branchName)}` : '',
      `"savedAt":${Number.isFinite(s.savedAt) ? s.savedAt : 0}`,
    ].filter(Boolean).join(',')
    return `${JSON.stringify(s.id)}:{${meta},"workbook":${s.data}}`
  })
  return `,"branchSnapshots":{${entries.join(',')}}`
}

const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/**
 * Keeps the snapshots read from a .sheet file (replacing any from an earlier file). `clean`
 * makes each embedded workbook safe the way the main workbook is. Bad entries are skipped.
 */
export function stashEmbeddedSnapshots(raw: unknown, clean: (workbook: Record<string, unknown>) => void): number {
  stash = new Map()
  if (!isRecord(raw)) return 0
  for (const [id, entry] of Object.entries(raw).slice(0, MAX_EMBEDDED)) {
    if (!/^[A-Za-z0-9_-]{1,80}$/.test(id) || !isRecord(entry) || !isRecord(entry.workbook) || !isRecord(entry.workbook.sheets)) continue
    clean(entry.workbook)
    const branch = typeof entry.branch === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(entry.branch) ? entry.branch : undefined
    const branchName = typeof entry.branchName === 'string' ? entry.branchName.slice(0, 60) : undefined
    const savedAt = typeof entry.savedAt === 'number' && Number.isFinite(entry.savedAt) && entry.savedAt >= 0 ? entry.savedAt : 0
    stash.set(id, { id, ...(branch ? { branch } : {}), ...(branchName ? { branchName } : {}), savedAt, data: JSON.stringify(entry.workbook) })
  }
  return stash.size
}

/** Forgets snapshots from an earlier file (a file without any was opened). */
export function clearEmbeddedSnapshots(): void {
  stash = new Map()
}

/** A snapshot read from the last opened file, if it had one with this id. */
export function embeddedSnapshot(id: string): EmbeddedSnapshot | null {
  return stash.get(id) ?? null
}

export function embeddedSnapshotIds(): string[] {
  return [...stash.keys()]
}
