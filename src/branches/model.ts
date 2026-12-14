/**
 * Workbook branches: the data model. Pure.
 *
 * A workbook has a `main` line and named branches. A branch is a name, the version it was
 * created from (`baseVersionId`, a Version History record pinned while the branch exists, so a
 * merge can always find the common ancestor) and its own chain of versions in the same
 * IndexedDB store, tagged with the branch id (src/workbook/versions). The grid always shows
 * the current line (`current`); the other lines' latest states are versions (`headVersionId`,
 * `mainHeadVersionId`).
 *
 * This metadata lives in the `SHEET_BRANCHES_PLUGIN` resource, so it travels with the workbook
 * (every saved version and file carries it). Everything read from a file goes through
 * `readBranches`: a file is input, so ids, names and counts are checked and capped.
 */

export const BRANCHES_RESOURCE = 'SHEET_BRANCHES_PLUGIN' as const
export const MAIN = 'main'

export interface Branch {
  id: string
  name: string
  /** The version this branch was created from (or last merged at): the merge base. */
  baseVersionId: string
  /** SHA-256 of the base version's JSON, to check a base found elsewhere (a file) is the same. */
  baseSha256: string
  /** The line the branch was created from (`main` or a branch id). */
  parent?: string
  createdAt: number
  /** The branch's latest state while another line is current. */
  headVersionId?: string
  /** Set once merged into another line (the branch may be kept). */
  mergedAt?: number
  mergedInto?: string
}

export interface BranchesState {
  version: 1
  /** `main` or a branch id: the line the grid shows. */
  current: string
  /** Main's latest state while a branch is current. */
  mainHeadVersionId?: string
  branches: Branch[]
}

export const LIMITS = { branches: 100, name: 60 } as const

export const emptyBranches = (): BranchesState => ({ version: 1, current: MAIN, branches: [] })

const ID = /^[A-Za-z0-9_-]{1,64}$/
const isRecord = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const time = (value: unknown) => (typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : undefined)
const id = (value: unknown) => (typeof value === 'string' && ID.test(value) ? value : undefined)

/** A branch name as shown: one line, no control or bidi characters, at most 60 characters. */
export function cleanBranchName(value: unknown): string {
  if (typeof value !== 'string') return ''
  // eslint-disable-next-line no-control-regex
  const text = value.normalize('NFC').replace(/[\u0000-\u001f\u007f-\u009f‎‏‪-‮⁦-⁩]/g, '').replace(/\s+/g, ' ').trim()
  return Array.from(text).slice(0, LIMITS.name).join('')
}

/** Why a name can't be used ('' when it can). Names are unique ignoring case; "main" is taken. */
export function branchNameProblem(name: string, state: BranchesState, ignoreId?: string): string {
  const clean = cleanBranchName(name)
  if (!clean) return 'Type a name for the branch.'
  if (clean.toLowerCase() === MAIN) return '"main" is the name of the main line.'
  if (state.branches.some((b) => b.id !== ignoreId && b.name.toLowerCase() === clean.toLowerCase())) return `There is already a branch named "${clean}".`
  return ''
}

export function readBranch(raw: unknown): Branch | null {
  if (!isRecord(raw)) return null
  const branchId = id(raw.id)
  const name = cleanBranchName(raw.name)
  const baseVersionId = typeof raw.baseVersionId === 'string' && raw.baseVersionId.length <= 80 ? raw.baseVersionId : undefined
  const createdAt = time(raw.createdAt)
  if (!branchId || branchId === MAIN || !name || !baseVersionId || createdAt === undefined) return null
  const branch: Branch = {
    id: branchId,
    name,
    baseVersionId,
    baseSha256: typeof raw.baseSha256 === 'string' && /^[0-9a-f]{64}$/.test(raw.baseSha256) ? raw.baseSha256 : '',
    createdAt,
  }
  const parent = raw.parent === MAIN ? MAIN : id(raw.parent)
  if (parent) branch.parent = parent
  if (typeof raw.headVersionId === 'string' && raw.headVersionId.length <= 80) branch.headVersionId = raw.headVersionId
  const mergedAt = time(raw.mergedAt)
  if (mergedAt !== undefined) branch.mergedAt = mergedAt
  const into = raw.mergedInto === MAIN ? MAIN : id(raw.mergedInto)
  if (into) branch.mergedInto = into
  return branch
}

/** Reads the resource defensively: bad entries are dropped, never the workbook. */
export function readBranches(raw: unknown): BranchesState {
  if (!isRecord(raw)) return emptyBranches()
  const branches: Branch[] = []
  const seen = new Set<string>()
  const names = new Set<string>()
  for (const entry of Array.isArray(raw.branches) ? raw.branches.slice(0, LIMITS.branches) : []) {
    const branch = readBranch(entry)
    if (!branch || seen.has(branch.id) || names.has(branch.name.toLowerCase())) continue
    seen.add(branch.id)
    names.add(branch.name.toLowerCase())
    branches.push(branch)
  }
  const current = raw.current === MAIN || (typeof raw.current === 'string' && seen.has(raw.current)) ? (raw.current as string) : MAIN
  const state: BranchesState = { version: 1, current, branches }
  if (typeof raw.mainHeadVersionId === 'string' && raw.mainHeadVersionId.length <= 80) state.mainHeadVersionId = raw.mainHeadVersionId
  return state
}

export const isEmptyBranches = (state: BranchesState) => state.branches.length === 0 && state.current === MAIN && !state.mainHeadVersionId

export function branchById(state: BranchesState, branchId: string): Branch | null {
  return state.branches.find((b) => b.id === branchId) ?? null
}

/** "main" or the branch's name. */
export function lineName(state: BranchesState, line: string): string {
  return line === MAIN ? MAIN : branchById(state, line)?.name ?? line
}

/** The version holding a line's latest state while it is not current (null for the current line). */
export function headOf(state: BranchesState, line: string): string | null {
  if (line === state.current) return null
  if (line === MAIN) return state.mainHeadVersionId ?? null
  const branch = branchById(state, line)
  return branch ? branch.headVersionId ?? branch.baseVersionId : null
}

/** Every version id the metadata needs (bases and heads): these are pinned and travel in .sheet files. */
export function referencedVersions(state: BranchesState): Set<string> {
  const ids = new Set<string>()
  if (state.mainHeadVersionId) ids.add(state.mainHeadVersionId)
  for (const branch of state.branches) {
    ids.add(branch.baseVersionId)
    if (branch.headVersionId) ids.add(branch.headVersionId)
  }
  return ids
}

export function newBranchId(): string {
  const random = typeof crypto !== 'undefined' && 'randomUUID' in crypto ? crypto.randomUUID().replace(/-/g, '').slice(0, 12) : Math.random().toString(36).slice(2, 14)
  return `b-${random}`
}

/** The metadata from a workbook snapshot's resources (or empty). */
export function branchesOfSnapshot(snapshot: { resources?: Array<{ name?: string; data?: string }> } | null | undefined): BranchesState {
  const entry = snapshot?.resources?.find((r) => r?.name === BRANCHES_RESOURCE)
  if (!entry?.data) return emptyBranches()
  try {
    return readBranches(JSON.parse(entry.data))
  } catch {
    return emptyBranches()
  }
}

/** A copy of the snapshot whose branches resource holds `state` (other resources untouched). */
export function withBranches<T extends { resources?: Array<{ id?: string; name: string; data: string }> }>(snapshot: T, state: BranchesState): T {
  const resources = (snapshot.resources ?? []).filter((r) => r?.name !== BRANCHES_RESOURCE)
  if (!isEmptyBranches(state)) resources.push({ name: BRANCHES_RESOURCE, data: JSON.stringify(state) })
  return { ...snapshot, resources }
}
