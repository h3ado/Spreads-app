/**
 * Which saved versions to keep. Pure.
 *
 * Every version from the last hour; one per hour (the newest in each hour)
 * for the last day; one per day after that; at most `max` in all (the
 * oldest go first). Versions marked `keep` (explicit saves, the copy taken
 * before a restore) count toward the limit but survive the hourly/daily
 * thinning.
 */

export interface VersionStamp {
  id: string
  savedAt: number
  keep?: boolean
}

export const MAX_VERSIONS = 50
const HOUR = 3_600_000
const DAY = 24 * HOUR

/** The ids to delete. */
export function versionsToDrop(versions: VersionStamp[], now: number, max = MAX_VERSIONS): string[] {
  const newestFirst = [...versions].sort((a, b) => b.savedAt - a.savedAt)
  const kept: VersionStamp[] = []
  const buckets = new Set<string>()
  for (const version of newestFirst) {
    const age = now - version.savedAt
    if (age < HOUR || version.keep) {
      kept.push(version)
      continue
    }
    const bucket = age < DAY ? `h${Math.floor(version.savedAt / HOUR)}` : `d${Math.floor(version.savedAt / DAY)}`
    if (buckets.has(bucket)) continue
    buckets.add(bucket)
    kept.push(version)
  }
  const survivors = new Set(kept.slice(0, max).map((version) => version.id))
  return versions.filter((version) => !survivors.has(version.id)).map((version) => version.id)
}

/**
 * `versionsToDrop` per workbook branch (src/branches: versions tagged `branch`; untagged ones
 * are the main line), so one line's autosaves never push out another's. Pinned versions (a
 * branch's base or head, needed for merging) are never dropped and don't count.
 */
export function versionsToDropTagged(versions: Array<VersionStamp & { branch?: string; pinned?: boolean }>, now: number, max = MAX_VERSIONS): string[] {
  const groups = new Map<string, VersionStamp[]>()
  for (const version of versions) {
    if (version.pinned) continue
    const key = version.branch ?? ''
    const list = groups.get(key)
    if (list) list.push(version)
    else groups.set(key, [version])
  }
  return [...groups.values()].flatMap((group) => versionsToDrop(group, now, max))
}
