/**
 * The change report between two sign-offs (or a sign-off and now). Pure: built from the two
 * snapshots, the input log and the sign-off records.
 *
 * Sections:
 * - Inputs changed: the input log entries in the period (cell, old → new, who, when, reason),
 *   plus input cells whose value differs between the snapshots with no log entry (changed while
 *   tracking was off, or by an edit the log could not see), marked "not in the log".
 * - Formulas changed: the compare's formula differences (src/compare).
 * - Structure: sheets added/removed/renamed/moved, rows and columns inserted/deleted (counted
 *   per sheet), defined names changed.
 * - Key outputs moved: named outputs (a defined name on one formula cell) whose value moved, and
 *   every cell or name the user listed: before → after, Δ, Δ%.
 * - Sign-off chain: every sign-off up to the end of the period, with its status.
 *
 * `reportCells` lays it out as rows for the "Change Report" sheet.
 */
import { compareWorkbooks, type Difference } from '../compare/compare'
import { columnLabel, parseRef } from '../audit/formula/parse'
import { areaOf } from '../finance/integrity/refs'
import type { IntegrityWorkbook } from '../finance/integrity/types'
import type { Snapshot } from '../workbook/diff'
import { buildInputIndex, classifyEdit } from './inputs'
import { type AuditState, type CellValue, deltaPct, editList, ROLE_LABEL, showValue, type SignOff, type SignOffStatus, STATUS_LABEL } from './model'
import { snapshotView } from './snapshot'

export interface ReportEnd {
  label: string
  at: number
  signoff?: SignOff
}

export interface ReportInputRow {
  sheet: string
  cell: string
  /** Numbers stay numbers (the sheet writes them as numbers); text, TRUE/FALSE and formulas as text. */
  old: ReportCell
  new: ReportCell
  who: string
  at: number | null
  reason: string
  source: 'log' | 'diff'
}

export interface ReportFormulaRow { sheet: string; cell: string; before: string; after: string }
export interface ReportStructureRow { sheet: string; change: string; detail: string | number }
export interface ReportOutputRow { name: string; ref: string; before: CellValue; after: CellValue; delta: number | null; deltaPct: number | null; listed: boolean }
export interface ReportChainRow { label: string; role: string; reviewer: string; at: number; contentSha: string; status: string; note: string }

export interface ChangeReport {
  from: ReportEnd
  to: ReportEnd
  generatedAt: number
  inputs: ReportInputRow[]
  /** Log entries in the period that were undone (listed as a count only). */
  undone: number
  formulas: ReportFormulaRow[]
  structure: ReportStructureRow[]
  outputs: ReportOutputRow[]
  chain: ReportChainRow[]
  notes: string[]
}

export interface ReportOptions {
  /** The workbook at the start of the period; null when its saved version is not on this computer. */
  before: Snapshot | null
  after: Snapshot
  from: ReportEnd
  to: ReportEnd
  state: AuditState
  /** Cells (`Sheet!B5`) or names to list always. */
  keyOutputs?: readonly string[]
  /** Sheets the report wrote before (left out of the compare). */
  excludeSheets?: readonly string[]
  /** Status of each sign-off now. */
  statusOf?: (signoff: SignOff) => SignOffStatus
  now?: number
  /** Most rows per section. */
  maxRows?: number
}

const withoutSheets = (snapshot: Snapshot, skip: ReadonlySet<string>): Snapshot => {
  if (!skip.size) return snapshot
  const sheets = Object.fromEntries(Object.entries(snapshot.sheets ?? {}).filter(([id]) => !skip.has(id)))
  return { ...snapshot, sheets, sheetOrder: (snapshot.sheetOrder ?? []).filter((id) => !skip.has(id)) }
}

const STRUCTURE_KINDS = new Set<Difference['kind']>(['row-inserted', 'row-deleted', 'column-inserted', 'column-deleted', 'sheet-added', 'sheet-removed', 'sheet-renamed', 'sheet-moved', 'name'])
const STRUCTURE_LABEL: Partial<Record<Difference['kind'], [string, string]>> = {
  'row-inserted': ['Rows inserted', 'row'],
  'row-deleted': ['Rows deleted', 'row'],
  'column-inserted': ['Columns inserted', 'column'],
  'column-deleted': ['Columns deleted', 'column'],
}

/** A cell's value in a snapshot view by reference text or defined name. */
function lookup(view: IntegrityWorkbook, ref: string): { value: CellValue; formula: boolean; address: string } | null {
  const byName = new Map(view.sheets.map((s) => [s.name.toLowerCase(), s]))
  const resolve = (text: string) => {
    const area = areaOf(text.replace(/^=/, ''), (sheet) => (sheet === undefined ? view.sheets[0]?.id ?? null : byName.get(sheet.toLowerCase())?.id ?? null))
    if (!area) return null
    const sheet = view.sheets.find((s) => s.id === area.sheetId)
    if (!sheet) return null
    const cell = sheet.cell(area.startRow, area.startColumn)
    return { value: (cell?.v ?? null) as CellValue, formula: !!cell?.f, address: `${sheet.name}!${columnLabel(area.startColumn)}${area.startRow + 1}` }
  }
  if (parseRef(ref.replace(/^=/, ''))) return resolve(ref)
  const name = view.names.find((n) => n.name.toLowerCase() === ref.toLowerCase())
  return name ? resolve(name.ref) : null
}

/** Defined names pointing at exactly one formula cell. */
function namedOutputs(view: IntegrityWorkbook): string[] {
  const out: string[] = []
  for (const n of view.names) {
    const ref = parseRef(n.ref.replace(/^=/, ''))
    if (!ref || ref.startRow !== ref.endRow || ref.startColumn !== ref.endColumn || !ref.sheet) continue
    if (lookup(view, n.name)?.formula) out.push(n.name)
  }
  return out
}

export function buildChangeReport(options: ReportOptions): ChangeReport {
  const max = options.maxRows ?? 2_000
  const skip = new Set(options.excludeSheets ?? [])
  const after = withoutSheets(options.after, skip)
  const before = options.before ? withoutSheets(options.before, skip) : null
  const notes: string[] = []
  const { from, to, state } = options

  // Inputs: the log first.
  const inputs: ReportInputRow[] = []
  const logged = new Set<string>()
  let undone = 0
  for (const edit of editList(state)) {
    if (edit.at <= from.at || edit.at > to.at) continue
    if (edit.undone) {
      undone++
      continue
    }
    for (const cell of edit.cells) {
      logged.add(`${edit.sheetId}|${cell.row}|${cell.col}`)
      if (inputs.length < max) inputs.push({ sheet: edit.sheetName, cell: cell.a1, old: asCell(cell.old), new: cell.newFormula ?? asCell(cell.new), who: edit.who.name, at: edit.at, reason: edit.reason ?? '', source: 'log' })
    }
  }
  if (state.archive && state.archive.to > from.at) notes.push(`${state.archive.cells} older logged changes were compressed (only their counts per cell are kept).`)

  const formulas: ReportFormulaRow[] = []
  const structure: ReportStructureRow[] = []
  if (!before) {
    notes.push(`The signed version of "${from.label}" is not in Version History on this computer, so only the input log is reported (no cell-by-cell comparison).`)
  } else {
    const result = compareWorkbooks(before, after, { styles: false })
    const afterView = snapshotView(after)
    const beforeCells = snapshotView(before)
    const index = buildInputIndex(afterView)
    const counted = new Map<string, number>()
    for (const d of result.differences) {
      if (STRUCTURE_KINDS.has(d.kind)) {
        const grouped = STRUCTURE_LABEL[d.kind]
        if (grouped) counted.set(`${d.sheet}\u0000${grouped[0]}`, (counted.get(`${d.sheet}\u0000${grouped[0]}`) ?? 0) + 1)
        else if (structure.length < max) structure.push({ sheet: d.sheet, change: d.kind === 'name' ? 'Defined name' : d.kind === 'sheet-added' ? 'Sheet added' : d.kind === 'sheet-removed' ? 'Sheet removed' : d.kind === 'sheet-renamed' ? 'Sheet renamed' : 'Sheet moved', detail: d.kind === 'name' ? `${d.address ?? ''}: ${d.before || '(none)'} → ${d.after || '(none)'}` : d.before && d.after ? `${d.before} → ${d.after}` : d.before || d.after })
        continue
      }
      const isFormula = d.kind === 'formula' || d.before.startsWith('=') || d.after.startsWith('=')
      if (isFormula && (d.kind === 'formula' || d.kind === 'cell-added' || d.kind === 'cell-removed' || d.kind === 'value')) {
        if (d.kind === 'value' && !(d.before.startsWith('=') !== d.after.startsWith('='))) continue
        if (formulas.length < max) formulas.push({ sheet: d.sheet, cell: d.address ?? '', before: d.before, after: d.after })
        continue
      }
      if ((d.kind === 'value' || d.kind === 'cell-added' || d.kind === 'cell-removed') && d.sheetId && d.row !== undefined && d.column !== undefined) {
        if (logged.has(`${d.sheetId}|${d.row}|${d.column}`)) continue
        const sheet = afterView.sheets.find((s) => s.id === d.sheetId)
        const now = sheet?.cell(d.row, d.column) ?? null
        // A formula's result moving is an output, not an input change.
        if (now?.f) continue
        const kinds = classifyEdit(index, d.sheetId, d.row, d.column, { v: d.before === '' ? null : d.before, f: null }, now ? { v: now.v, f: now.f } : null)
        const was = beforeCells.sheets.find((s) => s.id === d.sheetId)?.cell(d.row, d.column) ?? null
        const old = typeof was?.v === 'number' && !was.f ? was.v : d.before || '(empty)'
        const next = typeof now?.v === 'number' ? now.v : d.after || '(empty)'
        if (kinds && inputs.length < max) inputs.push({ sheet: d.sheet, cell: d.address ?? '', old, new: next, who: '', at: null, reason: 'Not in the log (changed while tracking was off)', source: 'diff' })
      }
    }
    for (const [key, count] of counted) {
      const [sheet, change] = key.split('\u0000')
      structure.push({ sheet, change, detail: count })
    }
    if (result.truncated) notes.push('Some sheets had more cell differences than the comparison lists; counts are complete in Review › Compare Workbooks.')
  }

  // Key outputs.
  const outputs: ReportOutputRow[] = []
  const afterView = snapshotView(after)
  const beforeView = before ? snapshotView(before) : null
  const listed = (options.keyOutputs ?? []).map((k) => k.trim()).filter(Boolean)
  const seen = new Set<string>()
  const consider = (name: string, isListed: boolean) => {
    const key = name.toLowerCase()
    if (seen.has(key)) return
    seen.add(key)
    const now = lookup(afterView, name)
    const was = beforeView ? lookup(beforeView, name) : null
    if (!now && !was) {
      if (isListed) outputs.push({ name, ref: '(not found)', before: null, after: null, delta: null, deltaPct: null, listed: true })
      return
    }
    const a = now?.value ?? null
    const b = was?.value ?? null
    if (!isListed && (a === b || !beforeView)) return
    outputs.push({
      name, ref: now?.address ?? was?.address ?? '', before: b, after: a,
      delta: typeof a === 'number' && typeof b === 'number' ? a - b : null, deltaPct: deltaPct(b, a), listed: isListed,
    })
  }
  for (const name of listed) consider(name, true)
  for (const name of namedOutputs(afterView)) consider(name, false)

  // The chain up to the end of the period.
  const chain: ReportChainRow[] = Object.values(state.signoffs)
    .filter((s) => s.at <= to.at)
    .sort((a, b) => a.at - b.at)
    .map((s) => ({ label: s.label, role: ROLE_LABEL[s.role], reviewer: s.reviewer, at: s.at, contentSha: s.contentSha, status: options.statusOf ? STATUS_LABEL[options.statusOf(s)] : '', note: s.note }))

  return { from, to, generatedAt: options.now ?? Date.now(), inputs, undone, formulas, structure, outputs, chain, notes }
}

// ------------------------------------------------------------------ the sheet

export type ReportCell = string | number | null

export interface ReportLayout {
  rows: ReportCell[][]
  /** Rows (0-based) holding a section heading, and the title row. */
  headings: number[]
  /** Rows holding column headers. */
  headers: number[]
  /** Each section's first and last row (headers included), by section title. */
  sections: Record<string, { start: number; end: number }>
  columns: number
  /** Number formats by row and column (0-based), for numbers that need one (Δ% as a percentage). */
  formats: Record<number, Record<number, string>>
}

const time = (at: number | null) => (at === null ? '' : new Date(at).toLocaleString())
/** Δ% as a fraction (shown with PCT_FORMAT), so the sheet holds a number. */
const pct = (value: number | null): ReportCell => (value === null ? '' : value / 100)
export const PCT_FORMAT = '+0.0%;-0.0%;0.0%'
/** A logged value for the sheet: numbers stay numbers; text, TRUE/FALSE and "(empty)" are text. */
const asCell = (value: CellValue): ReportCell => (typeof value === 'number' ? value : showValue(value))
const val = (value: CellValue): ReportCell => (value === null ? '' : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value)

/** Rows of the Change Report sheet. Every value from the workbook goes in as a value (never a formula). */
export function reportCells(report: ChangeReport): ReportLayout {
  const rows: ReportCell[][] = []
  const headings: number[] = []
  const headers: number[] = []
  const sections: ReportLayout['sections'] = {}
  const formats: ReportLayout['formats'] = {}
  headings.push(rows.length)
  rows.push(['Change Report'])
  rows.push([`From: ${report.from.label} (${time(report.from.at)})`])
  rows.push([`To: ${report.to.label} (${time(report.to.at)})`])
  rows.push([`Generated ${time(report.generatedAt)}. Recorded on this computer; not a legal e-signature.`])
  for (const note of report.notes) rows.push([note])
  const section = (title: string, header: string[], body: ReportCell[][], empty: string) => {
    rows.push([])
    const start = rows.length
    headings.push(rows.length)
    rows.push([`${title} (${body.length})`])
    if (!body.length) {
      rows.push([empty])
    } else {
      headers.push(rows.length)
      rows.push(header)
      rows.push(...body)
    }
    sections[title] = { start, end: rows.length - 1 }
  }
  section('Inputs changed', ['Sheet', 'Cell', 'Old', 'New', 'Who', 'When', 'Reason'],
    report.inputs.map((r) => [r.sheet, r.cell, r.old, r.new, r.who, time(r.at), r.reason]),
    'No input changes.')
  if (report.undone) rows.push([`${report.undone} logged change${report.undone === 1 ? ' was' : 's were'} undone and ${report.undone === 1 ? 'is' : 'are'} not listed.`])
  section('Formulas changed', ['Sheet', 'Cell', 'Before', 'After'], report.formulas.map((r) => [r.sheet, r.cell, r.before, r.after]), 'No formula changes.')
  section('Structure', ['Sheet', 'Change', 'Detail'], report.structure.map((r) => [r.sheet, r.change, r.detail]), 'No structure changes.')
  section('Key outputs moved', ['Output', 'Cell', 'Before', 'After', 'Δ', 'Δ%'],
    report.outputs.map((r) => [r.name, r.ref, val(r.before), val(r.after), r.delta, pct(r.deltaPct)]),
    'No key outputs moved. List outputs to report in Review › Audit Trail.')
  const outputs = sections['Key outputs moved']
  if (report.outputs.length) for (let r = outputs.start + 2; r <= outputs.end; r++) if (typeof rows[r][5] === 'number') (formats[r] ??= {})[5] = PCT_FORMAT
  section('Sign-off chain', ['Version', 'Role', 'Reviewer', 'When', 'Content hash', 'Status', 'Note'],
    report.chain.map((r) => [r.label, r.role, r.reviewer, time(r.at), r.contentSha.slice(0, 16), r.status, r.note]),
    'No sign-offs.')
  const columns = Math.max(...rows.map((r) => r.length), 1)
  return { rows, headings, headers, sections, columns, formats }
}
