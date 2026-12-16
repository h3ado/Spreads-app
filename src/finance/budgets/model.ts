/**
 * Budget collection: the pure part. A budget workbook defines sections (blocks of input rows on a
 * timeline), each with an owner and an optional due date. Owners get a template file holding only
 * their sections; they fill it in and send it back; the returned file is checked against the
 * template it came from and merged.
 *
 * State lives in the `SHEET_FIN_BUDGETS_PLUGIN` resource (src/util/keyed-resource.ts:
 * `{ version: 1, items }`), changed only by `finance.budgets.mutation.set` (keyed `finance.` in
 * src/collab/ot/keyed.ts). Item keys:
 *
 * - `budget` — the budget itself (id, name, status sheet, sheets whose protection it manages);
 * - `section:<id>` — one section (area, owner, due date, status, sign-off, submission history);
 * - `template:<token>` — a template that was issued (layout, structure hash, locked cells), so a
 *   returned file can be matched and checked against it;
 * - `manifest` — only in a template file: what the owner's file was made from.
 *
 * The token and hash only match a returned file with its template. They are NOT a security
 * boundary: anyone holding the file can read them (the UI says so).
 *
 * Pure: no engine, no DOM (WebCrypto for the hash, present in browsers and Node).
 */
import type { ICellData, IStyleData } from '@univerjs/presets'

export const BUDGETS_RESOURCE = 'SHEET_FIN_BUDGETS_PLUGIN' as const
export const SET_BUDGETS_MUTATION = 'finance.budgets.mutation.set'

/** Sheet names the template uses (also how a returned file is read). */
export const TEMPLATE_SHEET = 'Budget input'
export const STATUS_SHEET = 'Budget Status'
/** Shown wherever the token is mentioned. */
export const NOT_SECURITY = 'The budget id, section ids and random token in a template only match a returned file with the template it came from. They are a consistency check, not a security boundary: anyone with the file can read or change them.'

export type SectionStatus = 'not-sent' | 'sent' | 'submitted' | 'approved' | 'rejected' | 'locked'
export const STATUS_TEXT: Record<SectionStatus, string> = {
  'not-sent': 'Not sent',
  sent: 'Sent',
  submitted: 'Submitted',
  approved: 'Approved',
  rejected: 'Rejected',
  locked: 'Locked',
}

/** Most sections per budget, rows per section, periods per section, submissions kept per section. */
export const LIMITS = { sections: 200, rows: 500, columns: 240, history: 10, locked: 20_000, templates: 400, fileBytes: 32 * 1024 * 1024 } as const

export interface Area {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface BudgetInfo {
  id: string
  name: string
  createdAt: number
  statusSheetId?: string
  /**
   * Sheets whose protection locking changed, with what they had before: null = the sheet was not
   * protected (locking protected it), else its own unlocked areas (locking took areas out).
   */
  managed?: Record<string, { baseUnlocked: string[] | null }>
}

export interface Who {
  name: string
  id?: string
}

export interface SubmissionRecord {
  at: number
  token: string
  /** File name as given (text only). */
  file: string
  changed: number
  lockedEdits: number
  /** The submitted inputs, row by row (null = blank or not an input cell). */
  values: Array<Array<number | null>>
}

export interface Section {
  id: string
  name: string
  owner: string
  sheetId: string
  /** The input rows × period columns. */
  area: Area
  /** Timeline the columns belong to (id). */
  timelineId: string
  /** Rows (on the same sheet) copied into the template as read-only reference, e.g. last year's actuals. */
  referenceRows?: number[]
  due?: string
  status: SectionStatus
  sentAt?: number
  lastSubmittedAt?: number
  comment?: string
  approved?: { by: Who; at: number }
  locked?: { by: Who; at: number }
  history: SubmissionRecord[]
}

/** One section's place in an issued template. */
export interface TemplateSectionLayout {
  id: string
  name: string
  /** Template row of the section title. */
  titleRow: number
  /** Budget columns of the periods, and their template columns (1, 2, …). */
  columns: number[]
  /** Header rows of the template (copied timeline header), label in column 0. */
  headerRows: number[]
  /** Template row of the period end dates (structure: the periods). */
  periodRow: number
  referenceRows: number[]
  rows: Array<{ budgetRow: number; templateRow: number; label: string; inputs: boolean[] }>
  totalRow: number
}

export interface IssuedTemplate {
  token: string
  owner: string
  sectionIds: string[]
  hash: string
  createdAt: number
  sheetName: string
  sections: TemplateSectionLayout[]
  /** Locked cells of the template: `row,col` → value (formula text for formulas). Empty cells left out. */
  locked: Record<string, string | number | boolean>
}

export interface Manifest {
  kind: 'budget-template'
  version: 1
  budgetId: string
  budgetName: string
  owner: string
  sectionIds: string[]
  hash: string
  token: string
  createdAt: number
  note: string
}

// ------------------------------------------------------------------ reading stored items (files, collaborators and undo hand anything)

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const CONTROL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F‪-‮⁦-⁩]/g
export const cleanText = (value: unknown, max = 200): string => (typeof value === 'string' ? value.replace(CONTROL, '').trim().slice(0, max) : '')
const ID = /^[A-Za-z0-9_-]{1,64}$/
const HEX = /^[0-9a-f]{16,128}$/
const DATE = /^\d{4}-\d{2}-\d{2}$/
const int = (value: unknown, max: number): number | null => (Number.isInteger(value) && (value as number) >= 0 && (value as number) <= max ? (value as number) : null)
const time = (value: unknown): number | undefined => (typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : undefined)
const MAX_ROW = 1_048_575
const MAX_COL = 16_383

export function readArea(raw: unknown): Area | null {
  if (!isObject(raw)) return null
  const a = { startRow: int(raw.startRow, MAX_ROW), endRow: int(raw.endRow, MAX_ROW), startColumn: int(raw.startColumn, MAX_COL), endColumn: int(raw.endColumn, MAX_COL) }
  if (a.startRow === null || a.endRow === null || a.startColumn === null || a.endColumn === null) return null
  if (a.endRow < a.startRow || a.endColumn < a.startColumn) return null
  if (a.endRow - a.startRow + 1 > LIMITS.rows || a.endColumn - a.startColumn + 1 > LIMITS.columns) return null
  return a as Area
}

function readWho(raw: unknown): Who | null {
  if (!isObject(raw)) return null
  const name = cleanText(raw.name, 80)
  if (!name) return null
  const id = cleanText(raw.id, 80)
  return id ? { name, id } : { name }
}

const STATUSES = Object.keys(STATUS_TEXT) as SectionStatus[]

export function readBudget(raw: unknown): BudgetInfo | null {
  if (!isObject(raw) || typeof raw.id !== 'string' || !HEX.test(raw.id)) return null
  const name = cleanText(raw.name, 80) || 'Budget'
  const out: BudgetInfo = { id: raw.id, name, createdAt: time(raw.createdAt) ?? 0 }
  const status = cleanText(raw.statusSheetId, 100)
  if (status) out.statusSheetId = status
  if (isObject(raw.managed)) {
    const managed: NonNullable<BudgetInfo['managed']> = {}
    for (const [sheetId, entry] of Object.entries(raw.managed).slice(0, 100)) {
      if (!isObject(entry) || !sheetId || sheetId.length > 100) continue
      const base = Array.isArray(entry.baseUnlocked) ? entry.baseUnlocked.filter((s): s is string => typeof s === 'string' && s.length < 40).slice(0, 2000) : null
      managed[sheetId] = { baseUnlocked: base }
    }
    out.managed = managed
  }
  return out
}

function readSubmission(raw: unknown): SubmissionRecord | null {
  if (!isObject(raw)) return null
  const at = time(raw.at)
  if (!at || typeof raw.token !== 'string' || !HEX.test(raw.token)) return null
  const values = Array.isArray(raw.values)
    ? raw.values.slice(0, LIMITS.rows).map((row) => (Array.isArray(row) ? row.slice(0, LIMITS.columns).map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null)) : []))
    : []
  return { at, token: raw.token, file: cleanText(raw.file, 120), changed: int(raw.changed, 1e7) ?? 0, lockedEdits: int(raw.lockedEdits, 1e7) ?? 0, values }
}

export function readSection(raw: unknown, id: string): Section | null {
  if (!isObject(raw) || !ID.test(id)) return null
  const area = readArea(raw.area)
  const sheetId = cleanText(raw.sheetId, 100)
  const timelineId = cleanText(raw.timelineId, 64)
  if (!area || !sheetId || !timelineId) return null
  const status = STATUSES.includes(raw.status as SectionStatus) ? (raw.status as SectionStatus) : 'not-sent'
  const section: Section = {
    id,
    name: cleanText(raw.name, 80) || 'Section',
    owner: cleanText(raw.owner, 80) || 'Owner',
    sheetId,
    area,
    timelineId,
    status,
    history: (Array.isArray(raw.history) ? raw.history : []).slice(-LIMITS.history).map(readSubmission).filter((s): s is SubmissionRecord => !!s),
  }
  if (Array.isArray(raw.referenceRows)) {
    const rows = raw.referenceRows.map((r) => int(r, MAX_ROW)).filter((r): r is number => r !== null).slice(0, 20)
    if (rows.length) section.referenceRows = rows
  }
  if (typeof raw.due === 'string' && DATE.test(raw.due)) section.due = raw.due
  const sentAt = time(raw.sentAt)
  if (sentAt) section.sentAt = sentAt
  const last = time(raw.lastSubmittedAt)
  if (last) section.lastSubmittedAt = last
  const comment = cleanText(raw.comment, 500)
  if (comment) section.comment = comment
  for (const key of ['approved', 'locked'] as const) {
    const entry = raw[key]
    if (!isObject(entry)) continue
    const by = readWho(entry.by)
    const at = time(entry.at)
    if (by && at) section[key] = { by, at }
  }
  return section
}

function readLayout(raw: unknown): TemplateSectionLayout | null {
  if (!isObject(raw) || typeof raw.id !== 'string' || !ID.test(raw.id)) return null
  const nums = (value: unknown, max: number, cap: number) => (Array.isArray(value) ? value.map((v) => int(v, max)).filter((v): v is number => v !== null).slice(0, cap) : [])
  const titleRow = int(raw.titleRow, 100_000)
  const periodRow = int(raw.periodRow, 100_000)
  const totalRow = int(raw.totalRow, 100_000)
  if (titleRow === null || periodRow === null || totalRow === null) return null
  const columns = nums(raw.columns, MAX_COL, LIMITS.columns)
  const rows = (Array.isArray(raw.rows) ? raw.rows : []).slice(0, LIMITS.rows).flatMap((row) => {
    if (!isObject(row)) return []
    const budgetRow = int(row.budgetRow, MAX_ROW)
    const templateRow = int(row.templateRow, 100_000)
    if (budgetRow === null || templateRow === null || !Array.isArray(row.inputs)) return []
    return [{ budgetRow, templateRow, label: cleanText(row.label, 200), inputs: row.inputs.slice(0, columns.length).map((v) => v === true) }]
  })
  if (!columns.length || !rows.length) return null
  return { id: raw.id, name: cleanText(raw.name, 80), titleRow, columns, headerRows: nums(raw.headerRows, 100_000, 10), periodRow, referenceRows: nums(raw.referenceRows, 100_000, 20), rows, totalRow }
}

export function readIssued(raw: unknown, key: string): IssuedTemplate | null {
  if (!isObject(raw) || typeof raw.token !== 'string' || !HEX.test(raw.token) || key !== raw.token) return null
  if (typeof raw.hash !== 'string' || !HEX.test(raw.hash)) return null
  const sections = (Array.isArray(raw.sections) ? raw.sections : []).slice(0, LIMITS.sections).map(readLayout).filter((s): s is TemplateSectionLayout => !!s)
  if (!sections.length) return null
  const locked: IssuedTemplate['locked'] = {}
  if (isObject(raw.locked)) {
    let n = 0
    for (const [cell, value] of Object.entries(raw.locked)) {
      if (n++ >= LIMITS.locked) break
      if (!/^\d{1,6},\d{1,5}$/.test(cell)) continue
      if (typeof value === 'string') locked[cell] = value.slice(0, 2000)
      else if ((typeof value === 'number' && Number.isFinite(value)) || typeof value === 'boolean') locked[cell] = value
    }
  }
  return {
    token: raw.token,
    owner: cleanText(raw.owner, 80) || 'Owner',
    sectionIds: sections.map((s) => s.id),
    hash: raw.hash,
    createdAt: time(raw.createdAt) ?? 0,
    sheetName: cleanText(raw.sheetName, 31) || TEMPLATE_SHEET,
    sections,
    locked,
  }
}

/** A manifest from a returned file (untrusted): checked shape, or null. */
export function readManifest(raw: unknown): Manifest | null {
  if (!isObject(raw) || raw.kind !== 'budget-template' || raw.version !== 1) return null
  if (typeof raw.budgetId !== 'string' || !HEX.test(raw.budgetId)) return null
  if (typeof raw.token !== 'string' || !HEX.test(raw.token)) return null
  if (typeof raw.hash !== 'string' || !HEX.test(raw.hash)) return null
  const sectionIds = Array.isArray(raw.sectionIds) ? raw.sectionIds.filter((s): s is string => typeof s === 'string' && ID.test(s)).slice(0, LIMITS.sections) : []
  if (!sectionIds.length) return null
  return {
    kind: 'budget-template',
    version: 1,
    budgetId: raw.budgetId,
    budgetName: cleanText(raw.budgetName, 80),
    owner: cleanText(raw.owner, 80),
    sectionIds,
    hash: raw.hash,
    token: raw.token,
    createdAt: time(raw.createdAt) ?? 0,
    note: NOT_SECURITY,
  }
}

/** Reads any stored item by its key. */
export function readItem(raw: unknown, key: string): unknown {
  if (key === 'budget') return readBudget(raw)
  if (key === 'manifest') return readManifest(raw)
  if (key.startsWith('section:')) return readSection(raw, key.slice(8))
  if (key.startsWith('template:')) return readIssued(raw, key.slice(9))
  return null
}

// ------------------------------------------------------------------ ids

const hex = (bytes: number): string => {
  const out = new Uint8Array(bytes)
  globalThis.crypto.getRandomValues(out)
  return [...out].map((b) => b.toString(16).padStart(2, '0')).join('')
}
export const newBudgetId = (): string => hex(8)
export const newToken = (): string => hex(16)
export const newSectionId = (): string => `s${hex(5)}`

// ------------------------------------------------------------------ progress and status text

export function progress(sections: readonly Section[]): { approved: number; total: number; text: string } {
  const approved = sections.filter((s) => s.status === 'approved' || s.status === 'locked').length
  return { approved, total: sections.length, text: `${approved} of ${sections.length} approved` }
}

/** Why a section cannot take a submission now, or null. */
export function submissionBlocked(section: Section): string | null {
  if (section.status === 'locked') return `“${section.name}” is locked; unlock it before importing a new submission.`
  return null
}

/** Allowed status moves (the buttons): approve after a submission, reject with a comment, lock after approval. */
export function canApprove(section: Section): boolean {
  return section.status === 'submitted' || section.status === 'rejected'
}
export function canReject(section: Section): boolean {
  return section.status === 'submitted' || section.status === 'approved'
}
export function canLock(section: Section): boolean {
  return section.status === 'approved'
}
export function canUnlock(section: Section): boolean {
  return section.status === 'locked'
}

// ------------------------------------------------------------------ structure and hashing

export type CellReader = (row: number, column: number) => ICellData | null | undefined

/** A cell's comparable content: formula text, else the value (empty → null). */
export function contentOf(cell: ICellData | null | undefined): string | number | boolean | null {
  if (!cell) return null
  if (typeof cell.f === 'string' && cell.f) return cell.f
  const v = cell.v
  if (v === undefined || v === null || v === '') return null
  if (typeof v === 'number') return Number.isFinite(v) ? v : null
  if (typeof v === 'boolean') return v
  return String(v)
}

const label = (cell: ICellData | null | undefined) => {
  const c = contentOf(cell)
  return c === null ? '' : String(c).trim()
}

/**
 * The structure of a template sheet as the layout says it should be: section titles, the labels
 * of every header, reference and input row, the periods, and which cells are inputs. Read from
 * the file's cells, so a changed label or moved row gives a different structure.
 */
export function structureOf(budgetId: string, sheetName: string, layouts: readonly TemplateSectionLayout[], read: CellReader): string {
  return JSON.stringify({
    budgetId,
    sheet: sheetName,
    sections: layouts.map((s) => ({
      id: s.id,
      title: label(read(s.titleRow, 0)),
      headers: s.headerRows.map((r) => label(read(r, 0))),
      periods: s.columns.map((_, i) => contentOf(read(s.periodRow, i + 1))),
      references: s.referenceRows.map((r) => label(read(r, 0))),
      rows: s.rows.map((r) => [r.templateRow, label(read(r.templateRow, 0)), r.inputs.map((i) => (i ? 1 : 0)).join('')]),
      total: s.totalRow,
    })),
  })
}

export async function sha256(text: string): Promise<string> {
  const digest = await globalThis.crypto.subtle.digest('SHA-256', new TextEncoder().encode(text))
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

// ------------------------------------------------------------------ checking a returned file

export interface ValueChange {
  sectionId: string
  label: string
  /** Budget cell. */
  row: number
  column: number
  /** Period header text (the end date as shown in the template). */
  period: string
  old: number | null
  new: number | null
}

export interface LockedEdit {
  /** Template cell (A1 in the template). */
  row: number
  column: number
  expected: string | number | boolean | null
  found: string | number | boolean | null
}

export interface SubmissionCheck {
  ok: boolean
  /** Why the file is refused (when not ok). */
  refused?: string
  manifest?: Manifest
  template?: IssuedTemplate
  /** Per section: the changes against the budget's current values. */
  changes: ValueChange[]
  /** Input values per section, row by row (null = blank / not an input). */
  values: Record<string, Array<Array<number | null>>>
  lockedEdits: LockedEdit[]
  /** Cells skipped (text in a number cell, a formula's result not a number…). */
  problems: string[]
}

export interface BudgetView {
  budget: BudgetInfo | null
  sections: ReadonlyMap<string, Section>
  issued: ReadonlyMap<string, IssuedTemplate>
  /** The budget's current value at a cell of a section's sheet. */
  current(sheetId: string, row: number, column: number): ICellData | null | undefined
}

export interface ReturnedFile {
  name: string
  /** Raw manifest item from the file's resource (untrusted), or undefined when none. */
  manifest: unknown
  /** Reads a cell of a sheet of the returned file by sheet name, or null when the sheet is missing. */
  sheet(name: string): CellReader | null
  /** Last row and column holding anything on that sheet (to find content typed anywhere). */
  extent?(name: string): { lastRow: number; lastColumn: number } | null
}

const refuse = (refused: string, extra: Partial<SubmissionCheck> = {}): SubmissionCheck => ({ ok: false, refused, changes: [], values: {}, lockedEdits: [], problems: [], ...extra })
const numberOf = (cell: ICellData | null | undefined): number | null => (typeof cell?.v === 'number' && Number.isFinite(cell.v) ? cell.v : null)

/** A cell address in the template (A1). */
export function a1(row: number, column: number): string {
  let n = column + 1
  let name = ''
  while (n > 0) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
    n = Math.floor((n - 1) / 26)
  }
  return `${name}${row + 1}`
}

const show = (value: string | number | boolean | null) => (value === null ? 'empty' : typeof value === 'string' ? `“${value.length > 40 ? `${value.slice(0, 40)}…` : value}”` : String(value))

/**
 * Checks a returned file against the budget: its manifest (budget id, sections, token, hash), the
 * structure (labels, periods, layout — refused when changed), locked cells (reported when edited)
 * and the input values (numbers or blanks; anything else is reported and skipped). Nothing in the
 * file is evaluated: formulas count only through their saved result.
 */
export async function checkSubmission(file: ReturnedFile, view: BudgetView): Promise<SubmissionCheck> {
  if (!view.budget) return refuse('This workbook has no budget. Open the budget workbook (Finance › Budget › Set Up Budget…) first.')
  if (file.manifest === undefined) return refuse(`${file.name} is not a budget template from this app: it has no submission manifest.`)
  const manifest = readManifest(file.manifest)
  if (!manifest) return refuse(`${file.name} has a damaged submission manifest.`)
  if (manifest.budgetId !== view.budget.id) return refuse(`${file.name} belongs to another budget${manifest.budgetName ? ` (“${manifest.budgetName}”)` : ''}, not “${view.budget.name}”.`, { manifest })
  const template = view.issued.get(manifest.token)
  if (!template) return refuse(`${file.name} was not made from a template this budget issued (its token is unknown). Create the owner's template again and send that.`, { manifest })
  if (template.hash !== manifest.hash || template.sectionIds.join(',') !== manifest.sectionIds.join(',')) {
    return refuse(`${file.name}'s submission manifest does not match the template it claims to come from (its sections or structure hash were changed).`, { manifest, template })
  }
  const missing = template.sectionIds.filter((id) => !view.sections.has(id))
  if (missing.length) {
    const names = template.sections.filter((s) => missing.includes(s.id)).map((s) => `“${s.name}”`).join(', ')
    return refuse(`${file.name} is for section${missing.length === 1 ? '' : 's'} ${names}, which ${missing.length === 1 ? 'is' : 'are'} no longer in this budget.`, { manifest, template })
  }
  const read = file.sheet(template.sheetName)
  if (!read) return refuse(`${file.name} has no sheet “${template.sheetName}”: the template's structure was changed.`, { manifest, template })
  const structure = structureOf(manifest.budgetId, template.sheetName, template.sections, read)
  if ((await sha256(structure)) !== template.hash) {
    return refuse(`${file.name}'s structure was changed (${firstStructureDifference(template, read)}). Only the input cells may be filled in; send the owner a new template.`, { manifest, template })
  }
  for (const s of template.sections) {
    const section = view.sections.get(s.id)!
    const blocked = submissionBlocked(section)
    if (blocked) return refuse(blocked, { manifest, template })
  }

  // Locked cells: compare with what the template held.
  const inputs = new Set<string>()
  let lastRow = 0
  let lastColumn = 0
  for (const s of template.sections) {
    lastRow = Math.max(lastRow, s.totalRow)
    lastColumn = Math.max(lastColumn, s.columns.length)
    for (const r of s.rows) r.inputs.forEach((on, i) => on && inputs.add(`${r.templateRow},${i + 1}`))
  }
  const lockedEdits: LockedEdit[] = []
  const seen = new Set<string>()
  const compare = (row: number, column: number) => {
    const key = `${row},${column}`
    if (seen.has(key) || inputs.has(key)) return
    seen.add(key)
    const expected = template.locked[key] ?? null
    const found = contentOf(read(row, column))
    if (!same(expected, found)) lockedEdits.push({ row, column, expected, found })
  }
  for (const key of Object.keys(template.locked)) {
    const [r, c] = key.split(',').map(Number)
    compare(r, c)
  }
  // Content typed into empty locked cells, anywhere on the sheet (capped).
  const extent = file.extent?.(template.sheetName)
  const rows = Math.min(Math.max(lastRow + 5, extent?.lastRow ?? 0), 5_000)
  const columns = Math.min(Math.max(lastColumn + 3, extent?.lastColumn ?? 0), 300)
  for (let r = 0; r <= rows; r++) for (let c = 0; c <= columns; c++) compare(r, c)

  const changes: ValueChange[] = []
  const values: SubmissionCheck['values'] = {}
  const problems: string[] = []
  for (const s of template.sections) {
    const section = view.sections.get(s.id)!
    const rows: Array<Array<number | null>> = []
    for (const r of s.rows) {
      const out: Array<number | null> = []
      r.inputs.forEach((isInput, i) => {
        if (!isInput) {
          out.push(null)
          return
        }
        const cell = read(r.templateRow, i + 1)
        const content = contentOf(cell)
        let value: number | null = null
        if (content !== null) {
          value = numberOf(cell)
          if (value === null) {
            const where = `${a1(r.templateRow, i + 1)} (${r.label || 'row'}, ${s.name})`
            problems.push(typeof cell?.f === 'string' && cell.f ? `${where} holds a formula without a number result; left as it was.` : `${where} holds ${show(content)}, not a number; left as it was.`)
            out.push(null)
            return
          }
        }
        out.push(value)
        const old = numberOf(view.current(section.sheetId, r.budgetRow, s.columns[i]))
        if (old !== value) {
          changes.push({ sectionId: s.id, label: r.label, row: r.budgetRow, column: s.columns[i], period: periodText(read(s.periodRow, i + 1)), old, new: value })
        }
      })
      rows.push(out)
    }
    values[s.id] = rows
  }
  return { ok: true, manifest, template, changes, values, lockedEdits, problems }
}

function same(a: string | number | boolean | null, b: string | number | boolean | null): boolean {
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a))
  if (typeof a === 'string' && typeof b === 'string') return a.trim() === b.trim()
  return a === b
}

function periodText(cell: ICellData | null | undefined): string {
  const v = cell?.v
  if (typeof v === 'number') return serialToIso(v)
  return v === undefined || v === null ? '' : String(v)
}

/** Excel serial → YYYY-MM-DD (whole days). */
export function serialToIso(serial: number): string {
  const ms = (Math.round(serial) - 25_569) * 86_400_000
  const d = new Date(ms)
  return Number.isFinite(d.getTime()) ? d.toISOString().slice(0, 10) : String(serial)
}

function firstStructureDifference(template: IssuedTemplate, read: CellReader): string {
  for (const s of template.sections) {
    for (const r of s.rows) {
      const found = label(read(r.templateRow, 0))
      if (found !== r.label) return `row ${r.templateRow + 1} should be “${r.label}” but is ${found ? `“${found}”` : 'empty'}`
    }
    const title = template.locked[`${s.titleRow},0`]
    if (title !== undefined && label(read(s.titleRow, 0)) !== String(title)) return `the title of “${s.name}” was changed`
    for (let i = 0; i < s.columns.length; i++) {
      const expected = template.locked[`${s.periodRow},${i + 1}`] ?? null
      if (!same(expected, contentOf(read(s.periodRow, i + 1)))) return `the periods of “${s.name}” were changed`
    }
  }
  return 'labels, periods or layout'
}

/** Human text for a locked edit, e.g. `B12: 1200 → 1500`. */
export function lockedEditText(edit: LockedEdit): string {
  return `${a1(edit.row, edit.column)}: ${show(edit.expected)} → ${show(edit.found)}`
}

// ------------------------------------------------------------------ protection helpers (pure)

/** Rectangles covering `outer` minus every one of `holes`. */
export function subtractAreas(outer: readonly Area[], holes: readonly Area[]): Area[] {
  let parts = [...outer]
  for (const h of holes) {
    const next: Area[] = []
    for (const p of parts) {
      if (h.endRow < p.startRow || h.startRow > p.endRow || h.endColumn < p.startColumn || h.startColumn > p.endColumn) {
        next.push(p)
        continue
      }
      if (p.startRow < h.startRow) next.push({ ...p, endRow: h.startRow - 1 })
      if (p.endRow > h.endRow) next.push({ ...p, startRow: h.endRow + 1 })
      const top = Math.max(p.startRow, h.startRow)
      const bottom = Math.min(p.endRow, h.endRow)
      if (p.startColumn < h.startColumn) next.push({ startRow: top, endRow: bottom, startColumn: p.startColumn, endColumn: h.startColumn - 1 })
      if (p.endColumn > h.endColumn) next.push({ startRow: top, endRow: bottom, startColumn: h.endColumn + 1, endColumn: p.endColumn })
    }
    parts = next
  }
  return parts
}

export const WHOLE_SHEET: Area = { startRow: 0, endRow: MAX_ROW, startColumn: 0, endColumn: MAX_COL }

export function areaA1(area: Area): string {
  const one = area.startRow === area.endRow && area.startColumn === area.endColumn
  return one ? a1(area.startRow, area.startColumn) : `${a1(area.startRow, area.startColumn)}:${a1(area.endRow, area.endColumn)}`
}

/** Parses `B3` / `B3:D9` (no sheet, no $) into an area. */
export function parseAreaA1(text: string): Area | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?$/i.exec(text.trim())
  if (!m) return null
  const col = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const r1 = Number(m[2]) - 1
  const c1 = col(m[1])
  const r2 = m[4] ? Number(m[4]) - 1 : r1
  const c2 = m[3] ? col(m[3]) : c1
  return { startRow: Math.min(r1, r2), endRow: Math.max(r1, r2), startColumn: Math.min(c1, c2), endColumn: Math.max(c1, c2) }
}

// ------------------------------------------------------------------ the template (pure)

export interface TemplateSectionSource {
  section: Section
  /** Budget sheet name (for the instructions). */
  sheetName: string
  /** Budget columns of the periods. */
  columns: number[]
  /** Header rows (copied timeline header): label then one cell per period column. */
  header: Array<{ label: string; cells: Array<ICellData | null> }>
  /** Index into `header` of the period end dates. */
  periodHeader: number
  reference: Array<{ label: string; values: Array<number | string | null>; format?: string }>
  rows: Array<{ budgetRow: number; label: string; cells: Array<{ value: number | string | null; formula: boolean; format?: string }> }>
}

export interface TemplateSource {
  budget: BudgetInfo
  owner: string
  token: string
  createdAt: number
  sections: TemplateSectionSource[]
  /** Styles for the template's cells (src/finance/templates/builder.ts `cellStyle`). */
  styles: { input: (format?: string) => IStyleData; label: (bold?: boolean) => IStyleData; title: IStyleData; note: IStyleData; reference: (format?: string) => IStyleData; calculated: (format?: string) => IStyleData; total: (format?: string) => IStyleData }
}

export interface TemplateResult {
  cells: Record<number, Record<number, ICellData>>
  layouts: TemplateSectionLayout[]
  /** Unlocked (input) areas in A1. */
  unlocked: string[]
  locked: IssuedTemplate['locked']
  lastRow: number
  lastColumn: number
}

/** Lays an owner's template sheet out: title, instructions, then per section its header, reference rows, inputs and a total. */
export function planTemplate(src: TemplateSource): TemplateResult {
  const cells: TemplateResult['cells'] = {}
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const text = (row: number, column: number, v: string, s: IStyleData) => put(row, column, { v, t: 1, s })
  const due = src.sections.map((s) => s.section.due).filter((d): d is string => !!d).sort()[0]
  text(0, 0, `Budget: ${src.budget.name} — ${src.owner}`, src.styles.title)
  text(1, 0, 'Fill in the blue cells on the cream background; every other cell is locked.', src.styles.note)
  text(2, 0, 'Then save the file and send it back to whoever sent it to you; they import it with Finance › Budget › Import Submissions.', src.styles.note)
  text(3, 0, due ? `Due: ${due}` : 'No due date was set.', src.styles.note)
  text(4, 0, 'This file carries a submission check (budget id, sections, a random token). It only matches the file with its template; it is not a security boundary.', src.styles.note)
  const layouts: TemplateSectionLayout[] = []
  const unlocked: string[] = []
  let row = 6
  let lastColumn = 0
  for (const s of src.sections) {
    const width = s.header[0]?.cells.length ?? 0
    lastColumn = Math.max(lastColumn, width)
    const titleRow = row
    text(row++, 0, `Section: ${s.section.name}${s.section.due ? ` (due ${s.section.due})` : ''}`, src.styles.label(true))
    const headerRows: number[] = []
    let periodRow = row
    s.header.forEach((h, i) => {
      if (i === s.periodHeader) periodRow = row
      headerRows.push(row)
      text(row, 0, h.label, src.styles.label(false))
      h.cells.forEach((cell, c) => cell && put(row, c + 1, cell))
      row++
    })
    const referenceRows: number[] = []
    for (const r of s.reference) {
      referenceRows.push(row)
      text(row, 0, `Reference: ${r.label}`, src.styles.reference())
      r.values.forEach((v, c) => {
        if (v === null) return
        put(row, c + 1, typeof v === 'number' ? { v, t: 2, s: src.styles.reference(r.format) } : { v, t: 1, s: src.styles.reference() })
      })
      row++
    }
    const rows: TemplateSectionLayout['rows'] = []
    const inputRows: number[] = []
    for (const r of s.rows) {
      text(row, 0, r.label, src.styles.label(false))
      const inputs = r.cells.map((cell) => !cell.formula)
      r.cells.forEach((cell, c) => {
        if (cell.formula) {
          if (cell.value !== null) put(row, c + 1, typeof cell.value === 'number' ? { v: cell.value, t: 2, s: src.styles.calculated(cell.format) } : { v: cell.value, t: 1, s: src.styles.calculated() })
          else put(row, c + 1, { s: src.styles.calculated() })
          return
        }
        put(row, c + 1, typeof cell.value === 'number' ? { v: cell.value, t: 2, s: src.styles.input(cell.format) } : { s: src.styles.input(cell.format) })
      })
      // Unlocked runs of inputs in this row.
      let start = -1
      for (let c = 0; c <= inputs.length; c++) {
        if (c < inputs.length && inputs[c]) {
          if (start < 0) start = c
        } else if (start >= 0) {
          unlocked.push(areaA1({ startRow: row, endRow: row, startColumn: start + 1, endColumn: c }))
          start = -1
        }
      }
      if (inputs.some(Boolean)) inputRows.push(row)
      rows.push({ budgetRow: r.budgetRow, templateRow: row, label: r.label, inputs })
      row++
    }
    const totalRow = row
    text(row, 0, `Total ${s.section.name}`, src.styles.label(true))
    for (let c = 0; c < width; c++) {
      const col = a1(0, c + 1).replace(/\d+$/, '')
      const contiguous = inputRows.length > 0 && inputRows[inputRows.length - 1] - inputRows[0] + 1 === inputRows.length
      const f = !inputRows.length ? '=0' : contiguous ? `=SUM(${col}${inputRows[0] + 1}:${col}${inputRows[inputRows.length - 1] + 1})` : `=SUM(${inputRows.map((r) => `${col}${r + 1}`).join(',')})`
      put(row, c + 1, { f, s: src.styles.total(s.rows[0]?.cells[c]?.format) })
    }
    row += 2
    layouts.push({ id: s.section.id, name: s.section.name, titleRow, columns: [...s.columns], headerRows, periodRow, referenceRows, rows, totalRow })
  }
  // Locked cells: everything written that is not an input.
  const inputSet = new Set(layouts.flatMap((l) => l.rows.flatMap((r) => r.inputs.map((on, i) => (on ? `${r.templateRow},${i + 1}` : '')).filter(Boolean))))
  const locked: TemplateResult['locked'] = {}
  for (const [r, columns] of Object.entries(cells)) {
    for (const [c, cell] of Object.entries(columns)) {
      if (inputSet.has(`${r},${c}`)) continue
      const content = contentOf(cell)
      if (content !== null) locked[`${r},${c}`] = content
    }
  }
  return { cells, layouts, unlocked, locked, lastRow: row, lastColumn }
}
