/**
 * Audit trail for sign-off: the shared types, the readers that validate saved data (a file or
 * a collaborator is input), and the small pure rules — sign-off status, the chain, the
 * "material change" test, the log's cap and compression. No engine, no DOM.
 *
 * State lives in the `SHEET_AUDIT_TRAIL_PLUGIN` resource, changed only by one mutation
 * (`audit-trail.mutation.set`, `{ unitId, key, value }`), each call writing ONE keyed thing:
 *
 * - `settings`              tracking switch, reason prompt, key outputs, marked inputs, report sheets
 * - `signoff:<id>`          one sign-off (hash + metadata; the snapshot is a pinned Version History record)
 * - `edit:<id>`             one logged input edit (one or more cells changed by one action)
 * - `counts:<who>`          formula / structure edits per sheet, per person (each writes only its own)
 * - `archive`               the oldest edits, compressed when the log passes `LOG_CAP` cells
 *
 * Keyed in collaboration by the `audit-trail.` prefix (src/collab/ot/keyed.ts).
 */

export const AUDIT_TRAIL_RESOURCE = 'SHEET_AUDIT_TRAIL_PLUGIN' as const
export const AUDIT_MUTATION = 'audit-trail.mutation.set'

/** Logged cell changes kept in full; past this the oldest edits are compressed into the archive. */
export const LOG_CAP = 10_000
/** Cells listed per edit (a paste over many inputs keeps the first ones and a count). */
export const MAX_CELLS_PER_EDIT = 200
export const MAX_SIGNOFFS = 500
const MAX_TEXT = 2_000
const MAX_SHORT = 200
const ARCHIVE_CELLS = 500

export type Role = 'preparer' | 'reviewer' | 'approver'
export const ROLES: Role[] = ['preparer', 'reviewer', 'approver']
export const ROLE_LABEL: Record<Role, string> = { preparer: 'Preparer', reviewer: 'Reviewer', approver: 'Approver' }

export type AskReason = 'off' | 'ask' | 'material'

export interface SignOff {
  id: string
  /** ms since 1970. */
  at: number
  /** The version's name ("Q3 forecast — signed off"). */
  label: string
  reviewer: string
  role: Role
  note: string
  /** SHA-256 (hex) of the native .sheet bytes of the signed version. */
  sha256: string
  /** SHA-256 of the workbook's content (no audit data, no view settings): what "superseded" compares. */
  contentSha: string
  size: number
  /** The pinned Version History record holding the snapshot (on the computer that signed). */
  versionId: string
  docName: string
  /** The sign-off this one follows (same content: a chain). */
  prev?: string
}

export type CellValue = number | string | boolean | null

export interface CellChange {
  row: number
  col: number
  /** `B3` when logged. */
  a1: string
  old: CellValue
  new: CellValue
  /** A formula typed over the input (the new value is then the formula text). */
  newFormula?: string
}

export interface Who {
  /** Collaboration user id; absent for a local edit. */
  id?: string
  name: string
}

export interface InputEdit {
  id: string
  at: number
  sheetId: string
  sheetName: string
  who: Who
  cells: CellChange[]
  /** Cells changed but not listed (past `MAX_CELLS_PER_EDIT`). */
  more?: number
  reason?: string
  /** Undo reverted it; redo clears this. Never deleted. */
  undone?: boolean
  /** Why the cells count as inputs (referenced, named, scenario, marked, coloured). */
  kinds?: string[]
}

export interface SheetCounts {
  name: string
  formulas: number
  structure: number
}

export interface Counts {
  who: Who
  /** Counting started (the last sign-off, or the first edit). */
  since: number
  sheets: Record<string, SheetCounts>
}

export interface ArchivedCell {
  sheetId: string
  sheetName: string
  a1: string
  changes: number
  firstOld: CellValue
  lastNew: CellValue
  first: number
  last: number
}

export interface Archive {
  edits: number
  cells: number
  from: number
  to: number
  /** Per cell, the most changed first (at most `ARCHIVE_CELLS`). */
  byCell: ArchivedCell[]
}

export interface MarkedArea {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface AuditSettings {
  /** Undefined: on once there is a sign-off. */
  tracking?: boolean
  ask: AskReason
  /** |Δ%| at or above this is material. */
  materialPct: number
  /** Cells (`Sheet!B5`) or names the change report always lists. */
  keyOutputs: string[]
  /** Cells the user marked as inputs. */
  marked: MarkedArea[]
  /** Sheets this feature wrote (Change Report): left out of the content hash. */
  reportSheets: string[]
}

export interface AuditState {
  settings: AuditSettings
  signoffs: Record<string, SignOff>
  edits: Record<string, InputEdit>
  counts: Record<string, Counts>
  archive: Archive | null
}

export const emptySettings = (): AuditSettings => ({ ask: 'material', materialPct: 10, keyOutputs: [], marked: [], reportSheets: [] })
export const emptyAuditState = (): AuditState => ({ settings: emptySettings(), signoffs: {}, edits: {}, counts: {}, archive: null })

export const isEmptyAuditState = (state: AuditState): boolean =>
  !Object.keys(state.signoffs).length && !Object.keys(state.edits).length && !Object.keys(state.counts).length && !state.archive
  && JSON.stringify(state.settings) === JSON.stringify(emptySettings())

// ------------------------------------------------------------------ readers (untrusted input)

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
// eslint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f‪-‮⁦-⁩]/g
export const cleanText = (value: unknown, max = MAX_SHORT): string => (typeof value === 'string' ? value.replace(CONTROL, '').slice(0, max) : '')
const num = (value: unknown, fallback = 0): number => (typeof value === 'number' && Number.isFinite(value) ? value : fallback)
const int = (value: unknown): number | null => (Number.isInteger(value) && (value as number) >= 0 && (value as number) < 1e8 ? (value as number) : null)
const HEX64 = /^[0-9a-f]{64}$/
export const ID = /^[A-Za-z0-9_.-]{1,80}$/

export function readValue(value: unknown): CellValue {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null
  if (typeof value === 'boolean') return value
  if (typeof value === 'string') return cleanText(value, MAX_TEXT)
  return null
}

function readWho(raw: unknown): Who {
  if (!isObject(raw)) return { name: 'You' }
  const id = cleanText(raw.id, 100)
  return { ...(id ? { id } : {}), name: cleanText(raw.name, 100) || 'Someone' }
}

export function readSignOff(raw: unknown, id: string): SignOff | null {
  if (!isObject(raw) || !ID.test(id)) return null
  const sha256 = typeof raw.sha256 === 'string' && HEX64.test(raw.sha256) ? raw.sha256 : null
  const contentSha = typeof raw.contentSha === 'string' && HEX64.test(raw.contentSha) ? raw.contentSha : null
  const role = ROLES.includes(raw.role as Role) ? (raw.role as Role) : null
  const at = num(raw.at, NaN)
  if (!sha256 || !contentSha || !role || !Number.isFinite(at)) return null
  const prev = typeof raw.prev === 'string' && ID.test(raw.prev) ? raw.prev : undefined
  return {
    id,
    at,
    label: cleanText(raw.label) || 'Signed-off version',
    reviewer: cleanText(raw.reviewer, 100) || 'Unnamed',
    role,
    note: cleanText(raw.note, MAX_TEXT),
    sha256,
    contentSha,
    size: Math.max(0, num(raw.size)),
    versionId: cleanText(raw.versionId, 100),
    docName: cleanText(raw.docName),
    ...(prev ? { prev } : {}),
  }
}

function readChange(raw: unknown): CellChange | null {
  if (!isObject(raw)) return null
  const row = int(raw.row)
  const col = int(raw.col)
  if (row === null || col === null) return null
  const newFormula = typeof raw.newFormula === 'string' ? cleanText(raw.newFormula, MAX_TEXT) : ''
  return { row, col, a1: cleanText(raw.a1, 20), old: readValue(raw.old), new: readValue(raw.new), ...(newFormula ? { newFormula } : {}) }
}

export function readEdit(raw: unknown, id: string): InputEdit | null {
  if (!isObject(raw) || !ID.test(id)) return null
  const at = num(raw.at, NaN)
  const sheetId = cleanText(raw.sheetId, 100)
  if (!Number.isFinite(at) || !sheetId) return null
  const cells = (Array.isArray(raw.cells) ? raw.cells.slice(0, MAX_CELLS_PER_EDIT) : []).map(readChange).filter((c): c is CellChange => !!c)
  if (!cells.length) return null
  const more = int(raw.more)
  const reason = cleanText(raw.reason, MAX_TEXT)
  const kinds = Array.isArray(raw.kinds) ? raw.kinds.filter((k): k is string => typeof k === 'string' && /^[a-z]{1,20}$/.test(k)).slice(0, 6) : []
  return {
    id,
    at,
    sheetId,
    sheetName: cleanText(raw.sheetName) || sheetId,
    who: readWho(raw.who),
    cells,
    ...(more ? { more } : {}),
    ...(reason ? { reason } : {}),
    ...(raw.undone === true ? { undone: true } : {}),
    ...(kinds.length ? { kinds } : {}),
  }
}

export function readCounts(raw: unknown): Counts | null {
  if (!isObject(raw)) return null
  const sheets: Record<string, SheetCounts> = {}
  if (isObject(raw.sheets)) {
    for (const [id, value] of Object.entries(raw.sheets).slice(0, 1000)) {
      if (!isObject(value) || !id) continue
      sheets[cleanText(id, 100)] = { name: cleanText(value.name) || id, formulas: Math.max(0, Math.round(num(value.formulas))), structure: Math.max(0, Math.round(num(value.structure))) }
    }
  }
  return { who: readWho(raw.who), since: num(raw.since), sheets }
}

export function readArchive(raw: unknown): Archive | null {
  if (!isObject(raw)) return null
  const byCell: ArchivedCell[] = []
  for (const cell of Array.isArray(raw.byCell) ? raw.byCell.slice(0, ARCHIVE_CELLS) : []) {
    if (!isObject(cell)) continue
    byCell.push({
      sheetId: cleanText(cell.sheetId, 100), sheetName: cleanText(cell.sheetName), a1: cleanText(cell.a1, 20), changes: Math.max(0, Math.round(num(cell.changes))),
      firstOld: readValue(cell.firstOld), lastNew: readValue(cell.lastNew), first: num(cell.first), last: num(cell.last),
    })
  }
  return { edits: Math.max(0, Math.round(num(raw.edits))), cells: Math.max(0, Math.round(num(raw.cells))), from: num(raw.from), to: num(raw.to), byCell }
}

function readArea(raw: unknown): MarkedArea | null {
  if (!isObject(raw)) return null
  const [sr, er, sc, ec] = [int(raw.startRow), int(raw.endRow), int(raw.startColumn), int(raw.endColumn)]
  const sheetId = cleanText(raw.sheetId, 100)
  if (!sheetId || sr === null || er === null || sc === null || ec === null || er < sr || ec < sc) return null
  return { sheetId, startRow: sr, endRow: er, startColumn: sc, endColumn: ec }
}

export function readSettings(raw: unknown): AuditSettings {
  const base = emptySettings()
  if (!isObject(raw)) return base
  const ask = raw.ask === 'off' || raw.ask === 'ask' || raw.ask === 'material' ? raw.ask : base.ask
  const pct = num(raw.materialPct, base.materialPct)
  return {
    ...(typeof raw.tracking === 'boolean' ? { tracking: raw.tracking } : {}),
    ask,
    materialPct: Math.min(10_000, Math.max(0, pct)),
    keyOutputs: (Array.isArray(raw.keyOutputs) ? raw.keyOutputs : []).map((k) => cleanText(k, 120).trim()).filter(Boolean).slice(0, 50),
    marked: (Array.isArray(raw.marked) ? raw.marked : []).map(readArea).filter((a): a is MarkedArea => !!a).slice(0, 500),
    reportSheets: (Array.isArray(raw.reportSheets) ? raw.reportSheets : []).map((s) => cleanText(s, 100)).filter(Boolean).slice(0, 100),
  }
}

/** The whole resource. Edits past the cap (from a file) keep the newest. */
export function readAuditState(raw: unknown): AuditState {
  const state = emptyAuditState()
  if (!isObject(raw)) return state
  state.settings = readSettings(raw.settings)
  if (isObject(raw.signoffs)) {
    for (const [id, value] of Object.entries(raw.signoffs).slice(0, MAX_SIGNOFFS)) {
      const s = readSignOff(value, id)
      if (s) state.signoffs[id] = s
    }
  }
  if (isObject(raw.edits)) {
    const edits = Object.entries(raw.edits).slice(-LOG_CAP).map(([id, value]) => readEdit(value, id)).filter((e): e is InputEdit => !!e)
    for (const e of edits) state.edits[e.id] = e
  }
  if (isObject(raw.counts)) {
    for (const [key, value] of Object.entries(raw.counts).slice(0, 200)) {
      const c = readCounts(value)
      if (c && ID.test(key)) state.counts[key] = c
    }
  }
  state.archive = raw.archive ? readArchive(raw.archive) : null
  return state
}

/** Reads one keyed value (`settings`, `signoff:…`, `edit:…`, `counts:…`, `archive`); undefined for an unknown key. */
export function readKeyed(key: string, value: unknown): { kind: 'settings' | 'signoff' | 'edit' | 'counts' | 'archive'; id: string; value: unknown } | undefined {
  if (key === 'settings') return { kind: 'settings', id: '', value: readSettings(value) }
  if (key === 'archive') return { kind: 'archive', id: '', value: value === null ? null : readArchive(value) }
  const at = key.indexOf(':')
  const kind = key.slice(0, at)
  const id = key.slice(at + 1)
  if (at < 0 || !ID.test(id)) return undefined
  if (kind === 'signoff') return { kind, id, value: value === null ? null : readSignOff(value, id) }
  if (kind === 'edit') return { kind, id, value: value === null ? null : readEdit(value, id) }
  if (kind === 'counts') return { kind, id, value: value === null ? null : readCounts(value) }
  return undefined
}

/** Applies one keyed value to a state (the mutation's handler). Pure: returns a new state. */
export function applyKeyed(state: AuditState, key: string, value: unknown): AuditState {
  const read = readKeyed(key, value)
  if (!read) return state
  const next: AuditState = { ...state }
  if (read.kind === 'settings') next.settings = read.value as AuditSettings
  else if (read.kind === 'archive') next.archive = read.value as Archive | null
  else {
    const field = read.kind === 'signoff' ? 'signoffs' : read.kind === 'edit' ? 'edits' : 'counts'
    const map = { ...(next[field] as Record<string, unknown>) }
    if (read.value) map[read.id] = read.value
    else delete map[read.id]
    ;(next as unknown as Record<string, unknown>)[field] = map
  }
  return next
}

// ------------------------------------------------------------------ rules

export const isTracking = (state: AuditState): boolean => state.settings.tracking ?? Object.keys(state.signoffs).length > 0

/** Sign-offs, oldest first. */
export const signOffList = (state: AuditState): SignOff[] => Object.values(state.signoffs).sort((a, b) => a.at - b.at || a.id.localeCompare(b.id))

/** Edits, oldest first. */
export const editList = (state: AuditState): InputEdit[] => Object.values(state.edits).sort((a, b) => a.at - b.at || a.id.localeCompare(b.id))

export const latestSignOff = (state: AuditState): SignOff | null => signOffList(state).at(-1) ?? null

/** Δ% of a change, or null when it is not a number-to-number change from a non-zero value. */
export function deltaPct(old: CellValue, next: CellValue): number | null {
  if (typeof old !== 'number' || typeof next !== 'number' || old === 0) return null
  return ((next - old) / Math.abs(old)) * 100
}

/** A change is material when |Δ%| ≥ `pct`; from zero, from or to a non-number, it always is. */
export function isMaterial(change: Pick<CellChange, 'old' | 'new' | 'newFormula'>, pct: number): boolean {
  if (change.newFormula) return true
  if (typeof change.old === 'number' && typeof change.new === 'number') {
    if (change.old === change.new) return false
    const d = deltaPct(change.old, change.new)
    return d === null || Math.abs(d) >= pct - 1e-9
  }
  return change.old !== change.new
}

/** Whether to ask "Why did this change?" after this edit. */
export function shouldAsk(settings: AuditSettings, edit: InputEdit): boolean {
  if (settings.ask === 'off') return false
  if (settings.ask === 'ask') return true
  return edit.cells.some((c) => isMaterial(c, settings.materialPct))
}

export type SignOffStatus = 'signed' | 'superseded' | 'verified' | 'mismatch'

export interface VerifyResult {
  at: number
  /** ok: the saved version's bytes still hash to the recorded value; missing: not on this computer. */
  result: 'ok' | 'mismatch' | 'missing'
}

export const STATUS_LABEL: Record<SignOffStatus, string> = {
  signed: 'Signed',
  superseded: 'Superseded',
  verified: 'Verified',
  mismatch: 'Hash mismatch',
}

/**
 * - mismatch: Verify found the saved version no longer hashes to the recorded value;
 * - superseded: the workbook's content changed since (current content hash differs);
 * - verified: unchanged since, and Verify found the saved version intact;
 * - signed: unchanged since, not verified this session.
 */
export function signOffStatus(signoff: SignOff, currentContentSha: string | null, check?: VerifyResult | null): SignOffStatus {
  if (check?.result === 'mismatch') return 'mismatch'
  if (currentContentSha !== null && currentContentSha !== signoff.contentSha) return 'superseded'
  return check?.result === 'ok' ? 'verified' : 'signed'
}

/** Sign-offs grouped by the content they signed, in order: each group is one chain (preparer → reviewer → approver). */
export function chains(state: AuditState): SignOff[][] {
  const out: SignOff[][] = []
  for (const s of signOffList(state)) {
    const last = out.at(-1)
    if (last && last[0].contentSha === s.contentSha) last.push(s)
    else out.push([s])
  }
  return out
}

/** Logged cells in all edits. */
export const loggedCells = (state: AuditState): number => Object.values(state.edits).reduce((n, e) => n + e.cells.length, 0)

/**
 * The oldest edits to fold into the archive so at most `cap` cells stay listed (a fifth of the
 * cap goes at once, so compression does not run on every edit). Pure.
 */
export function compaction(state: AuditState, cap = LOG_CAP): { remove: string[]; archive: Archive } | null {
  let total = loggedCells(state)
  if (total <= cap) return null
  const target = Math.floor(cap * 0.8)
  const remove: InputEdit[] = []
  for (const edit of editList(state)) {
    if (total <= target) break
    remove.push(edit)
    total -= edit.cells.length
  }
  const archive: Archive = state.archive ? { ...state.archive, byCell: state.archive.byCell.map((c) => ({ ...c })) } : { edits: 0, cells: 0, from: remove[0].at, to: remove[0].at, byCell: [] }
  const byKey = new Map(archive.byCell.map((c) => [`${c.sheetId}!${c.a1}`, c]))
  for (const edit of remove) {
    archive.edits++
    archive.from = Math.min(archive.from, edit.at)
    archive.to = Math.max(archive.to, edit.at)
    for (const cell of edit.cells) {
      archive.cells++
      const key = `${edit.sheetId}!${cell.a1}`
      const found = byKey.get(key)
      if (found) {
        found.changes++
        found.lastNew = cell.new
        found.last = Math.max(found.last, edit.at)
      } else byKey.set(key, { sheetId: edit.sheetId, sheetName: edit.sheetName, a1: cell.a1, changes: 1, firstOld: cell.old, lastNew: cell.new, first: edit.at, last: edit.at })
    }
    archive.cells += edit.more ?? 0
  }
  archive.byCell = [...byKey.values()].sort((a, b) => b.changes - a.changes || b.last - a.last).slice(0, ARCHIVE_CELLS)
  return { remove: remove.map((e) => e.id), archive }
}

/** One line per logged cell, newest first: what the panel lists and the filters search. */
export interface LogRow {
  editId: string
  at: number
  sheetId: string
  sheetName: string
  a1: string
  old: CellValue
  new: CellValue
  newFormula?: string
  who: Who
  reason?: string
  undone: boolean
}

export function logRows(state: AuditState): LogRow[] {
  const rows: LogRow[] = []
  for (const edit of editList(state).reverse()) {
    for (const cell of edit.cells) {
      rows.push({
        editId: edit.id, at: edit.at, sheetId: edit.sheetId, sheetName: edit.sheetName, a1: cell.a1, old: cell.old, new: cell.new,
        ...(cell.newFormula ? { newFormula: cell.newFormula } : {}), who: edit.who, ...(edit.reason ? { reason: edit.reason } : {}), undone: !!edit.undone,
      })
    }
  }
  return rows
}

export interface LogFilter {
  sheetId?: string
  who?: string
  from?: number
  to?: number
  text?: string
}

export function filterRows(rows: LogRow[], filter: LogFilter): LogRow[] {
  const text = filter.text?.trim().toLowerCase() ?? ''
  return rows.filter((row) => {
    if (filter.sheetId && row.sheetId !== filter.sheetId) return false
    if (filter.who && row.who.name !== filter.who) return false
    if (filter.from !== undefined && row.at < filter.from) return false
    if (filter.to !== undefined && row.at > filter.to) return false
    if (text) {
      const hay = [row.sheetName, row.a1, showValue(row.old), showValue(row.new), row.newFormula ?? '', row.who.name, row.reason ?? ''].join(' ').toLowerCase()
      if (!hay.includes(text)) return false
    }
    return true
  })
}

export function showValue(value: CellValue): string {
  if (value === null) return '(empty)'
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value === 'number') return Number.isInteger(value) ? String(value) : String(Number(value.toPrecision(12)))
  return value
}

export const newId = (now = Date.now()): string => `${now.toString(36)}-${Math.random().toString(36).slice(2, 8)}`
