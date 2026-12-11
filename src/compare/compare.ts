/**
 * Workbook compare: every difference between two workbook snapshots, as one
 * flat list with a summary per sheet. Pure (no engine, no DOM), so it runs the
 * same on any two snapshots: the open workbook, a file read through src/io, or
 * a saved version.
 *
 * Cells (values, formulas, formats and styles) come from the aligned diff in
 * src/workbook/diff.ts; this adds what lives outside cells: inserted/deleted
 * and hidden rows and columns, merged cells, notes and threaded comments,
 * data validation and conditional formatting (by range plus a summary of the
 * rule), defined names, and sheets added, removed, renamed and reordered.
 * Ranges on the old side are moved through the row/column alignment before
 * they are compared, so a validation rule that simply moved down with an
 * inserted row is not a difference.
 */
import { columnName, type CellRange, rangeName } from '../io/a1'
import { matchSequences } from '../workbook/align'
import { cellContent, diffWorkbooks, displayContent, type CellChange, type SheetDiff, type Snapshot, type SnapshotSheet } from '../workbook/diff'

export type DifferenceKind =
  | 'value' | 'formula' | 'cell-added' | 'cell-removed' | 'number-format' | 'style'
  | 'row-inserted' | 'row-deleted' | 'column-inserted' | 'column-deleted' | 'row-hidden' | 'column-hidden'
  | 'merge' | 'comment' | 'validation' | 'conditional-format' | 'name'
  | 'sheet-added' | 'sheet-removed' | 'sheet-renamed' | 'sheet-moved'

export const DIFFERENCE_KINDS: Array<{ kind: DifferenceKind; label: string }> = [
  { kind: 'value', label: 'Value' },
  { kind: 'formula', label: 'Formula' },
  { kind: 'cell-added', label: 'Cell added' },
  { kind: 'cell-removed', label: 'Cell removed' },
  { kind: 'number-format', label: 'Number format' },
  { kind: 'style', label: 'Cell style' },
  { kind: 'row-inserted', label: 'Row inserted' },
  { kind: 'row-deleted', label: 'Row deleted' },
  { kind: 'column-inserted', label: 'Column inserted' },
  { kind: 'column-deleted', label: 'Column deleted' },
  { kind: 'row-hidden', label: 'Row hidden/shown' },
  { kind: 'column-hidden', label: 'Column hidden/shown' },
  { kind: 'merge', label: 'Merged cells' },
  { kind: 'comment', label: 'Comment/note' },
  { kind: 'validation', label: 'Data validation' },
  { kind: 'conditional-format', label: 'Conditional format' },
  { kind: 'name', label: 'Defined name' },
  { kind: 'sheet-added', label: 'Sheet added' },
  { kind: 'sheet-removed', label: 'Sheet removed' },
  { kind: 'sheet-renamed', label: 'Sheet renamed' },
  { kind: 'sheet-moved', label: 'Sheet moved' },
]

export const KIND_LABEL = Object.fromEntries(DIFFERENCE_KINDS.map(({ kind, label }) => [kind, label])) as Record<DifferenceKind, string>

export interface Difference {
  id: number
  kind: DifferenceKind
  /** Sheet name (in the newer workbook, or the older one for a removed sheet); '' for workbook-level items. */
  sheet: string
  /** Sheet id in the newer workbook. */
  sheetId?: string
  /** Sheet id in the older workbook. */
  previousSheetId?: string
  /** Cell or range in the newer workbook (A1). */
  address?: string
  row?: number
  column?: number
  /** Where it was in the older workbook, when that differs. */
  beforeAddress?: string
  beforeRow?: number
  beforeColumn?: number
  before: string
  after: string
  detail?: string
}

export interface SheetSummary {
  name: string
  previousName?: string
  sheetId?: string
  previousSheetId?: string
  status: SheetDiff['status']
  counts: Partial<Record<DifferenceKind, number>>
  total: number
  /** New row -> old row (see SheetDiff.rowMap). */
  rowMap?: Int32Array
  columnMap?: Int32Array
  insertedRows: number[]
  deletedRows: number[]
  insertedColumns: number[]
  deletedColumns: number[]
}

export interface CompareResult {
  differences: Difference[]
  sheets: SheetSummary[]
  counts: Partial<Record<DifferenceKind, number>>
  total: number
  identical: boolean
  /** True when a sheet had more cell differences than were listed. */
  truncated: boolean
  elapsedMs: number
}

export interface CompareOptions {
  /** Most cell differences listed per sheet (counts stay exact). Default 20,000. */
  maxCellChanges?: number
  /** Compare formatting. Default true. */
  styles?: boolean
}

// ------------------------------------------------------------------ resources

function resource<T>(snapshot: Snapshot, name: string): T | null {
  const entry = snapshot.resources?.find((r) => r?.name === name)
  if (!entry?.data) return null
  try {
    return JSON.parse(entry.data) as T
  } catch {
    return null
  }
}

interface Range { startRow: number; endRow: number; startColumn: number; endColumn: number }

/** Old index -> new index for one axis, given new -> old; deleted indices go to the next surviving one. */
function forwardMap(map: Int32Array | undefined): (index: number) => number {
  if (!map) return (index) => index
  const forward = new Map<number, number>()
  let maxOld = -1
  map.forEach((old, index) => {
    if (old >= 0) {
      forward.set(old, index)
      if (old > maxOld) maxOld = old
    }
  })
  const lastNew = map.length - 1
  return (index) => {
    const hit = forward.get(index)
    if (hit !== undefined) return hit
    if (index > maxOld) return lastNew + (index - maxOld)
    for (let i = index + 1; i <= maxOld; i++) {
      const next = forward.get(i)
      if (next !== undefined) return next
    }
    return index
  }
}

interface Mapper { row(index: number): number; column(index: number): number }

const mapRange = (range: Range, m: Mapper): Range => ({
  startRow: m.row(range.startRow), endRow: Math.max(m.row(range.startRow), m.row(range.endRow)),
  startColumn: m.column(range.startColumn), endColumn: Math.max(m.column(range.startColumn), m.column(range.endColumn)),
})

const rangesText = (ranges: Range[] | undefined, m?: Mapper) =>
  (ranges ?? []).map((r) => rangeName(m ? mapRange(r, m) as CellRange : r as CellRange)).sort().join(' ')

/** Items keyed by where they are; reports added, removed and changed keys. */
function compareKeyed(
  before: Map<string, string>,
  after: Map<string, string>,
  emit: (key: string, before: string, after: string) => void,
): void {
  for (const [key, old] of before) {
    const next = after.get(key)
    if (next === undefined) emit(key, old, '')
    else if (next !== old) emit(key, old, next)
  }
  for (const [key, next] of after) if (!before.has(key)) emit(key, '', next)
}

const short = (text: string, max = 160) => (text.length > max ? `${text.slice(0, max - 1)}…` : text)

function validationSummary(rule: Record<string, unknown>): string {
  const parts = [rule.type, rule.operator, rule.formula1, rule.formula2].filter((part) => part !== undefined && part !== null && part !== '')
  return short(parts.map((part) => String(part)).join(' '))
}

function conditionalSummary(rule: Record<string, unknown>): string {
  const inner = (rule.rule ?? {}) as Record<string, unknown>
  const { style, ...rest } = inner
  return short(`${JSON.stringify(rest)}${style ? ` style ${JSON.stringify(style)}` : ''}${rule.stopIfTrue ? ' (stop if true)' : ''}`)
}

function noteText(body: unknown): string {
  if (typeof body === 'string') return body
  const stream = (body as { dataStream?: string } | null)?.dataStream
  return typeof stream === 'string' ? stream.replace(/\r?\n$/, '').replace(/\r/g, '\n') : ''
}

// ------------------------------------------------------------------ compare

export function compareWorkbooks(before: Snapshot, after: Snapshot, options: CompareOptions = {}): CompareResult {
  const started = typeof performance !== 'undefined' ? performance.now() : Date.now()
  const diff = diffWorkbooks(before, after, { align: true, styles: options.styles ?? true, sheetMatch: 'name', maxChanges: options.maxCellChanges ?? 20_000 })
  const differences: Difference[] = []
  const sheets: SheetSummary[] = []
  let truncated = false
  let summary: SheetSummary | null = null
  const add = (item: Omit<Difference, 'id'>) => {
    differences.push({ id: differences.length + 1, ...item })
    if (summary) {
      summary.counts[item.kind] = (summary.counts[item.kind] ?? 0) + 1
      summary.total++
    }
  }

  const notes = { before: resource<Record<string, Record<string, Record<string, { note?: unknown }>>>>(before, 'SHEET_NOTE_PLUGIN'), after: resource<Record<string, Record<string, Record<string, { note?: unknown }>>>>(after, 'SHEET_NOTE_PLUGIN') }
  type Thread = { ref?: string; text?: unknown; children?: Array<{ text?: unknown }>; resolved?: boolean }
  const threads = { before: resource<Record<string, Thread[]>>(before, 'SHEET_UNIVER_THREAD_COMMENT_PLUGIN'), after: resource<Record<string, Thread[]>>(after, 'SHEET_UNIVER_THREAD_COMMENT_PLUGIN') }
  type Validation = Record<string, unknown> & { ranges?: Range[] }
  const validations = { before: resource<Record<string, Validation[]>>(before, 'SHEET_DATA_VALIDATION_PLUGIN'), after: resource<Record<string, Validation[]>>(after, 'SHEET_DATA_VALIDATION_PLUGIN') }
  type Conditional = Record<string, unknown> & { ranges?: Range[] }
  const conditionals = { before: resource<Record<string, Conditional[]>>(before, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN'), after: resource<Record<string, Conditional[]>>(after, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN') }

  for (const sheet of diff.sheets) {
    const newSheet: SnapshotSheet | undefined = sheet.status === 'removed' ? undefined : after.sheets?.[sheet.sheetId]
    const oldId = sheet.previousSheetId
    const oldSheet: SnapshotSheet | undefined = oldId ? before.sheets?.[oldId] : undefined
    summary = {
      name: sheet.name,
      previousName: sheet.previousName,
      sheetId: sheet.status === 'removed' ? undefined : sheet.sheetId,
      previousSheetId: oldId,
      status: sheet.status,
      counts: {},
      total: 0,
      rowMap: sheet.rowMap,
      columnMap: sheet.columnMap,
      insertedRows: sheet.rows?.inserted ?? [],
      deletedRows: sheet.rows?.deleted ?? [],
      insertedColumns: sheet.columns?.inserted ?? [],
      deletedColumns: sheet.columns?.deleted ?? [],
    }
    sheets.push(summary)
    const where = { sheet: sheet.name, sheetId: summary.sheetId, previousSheetId: oldId }
    if (sheet.status === 'added') {
      add({ ...where, kind: 'sheet-added', before: '', after: sheet.name })
      continue
    }
    if (sheet.status === 'removed') {
      add({ ...where, kind: 'sheet-removed', before: sheet.name, after: '' })
      continue
    }
    if (sheet.previousName !== undefined) add({ ...where, kind: 'sheet-renamed', before: sheet.previousName, after: sheet.name })

    // Rows and columns inserted and deleted.
    for (const row of sheet.rows?.inserted ?? []) add({ ...where, kind: 'row-inserted', address: `${row + 1}:${row + 1}`, row, before: '', after: lineText(newSheet, 'row', row) })
    for (const row of sheet.rows?.deleted ?? []) add({ ...where, kind: 'row-deleted', beforeAddress: `${row + 1}:${row + 1}`, beforeRow: row, before: lineText(oldSheet, 'row', row), after: '' })
    for (const column of sheet.columns?.inserted ?? []) add({ ...where, kind: 'column-inserted', address: `${columnName(column)}:${columnName(column)}`, column, before: '', after: lineText(newSheet, 'column', column) })
    for (const column of sheet.columns?.deleted ?? []) add({ ...where, kind: 'column-deleted', beforeAddress: `${columnName(column)}:${columnName(column)}`, beforeColumn: column, before: lineText(oldSheet, 'column', column), after: '' })

    // Cells.
    if (sheet.truncated) truncated = true
    for (const change of sheet.changes) addCell(change, where, add)

    const mapper: Mapper = { row: forwardMap(sheet.rowMap), column: forwardMap(sheet.columnMap) }

    // Hidden rows and columns (positions on the old side moved through the alignment).
    const hidden = (data: SnapshotSheet['rowData'] | SnapshotSheet['columnData'], map: (index: number) => number = (i) => i) => {
      const out = new Set<number>()
      for (const [index, entry] of Object.entries(data ?? {})) if (entry?.hd) out.add(map(Number(index)))
      return out
    }
    for (const [axis, kind, oldData, newData, map, label] of [
      ['row', 'row-hidden', oldSheet?.rowData, newSheet?.rowData, mapper.row, (i: number) => `${i + 1}:${i + 1}`],
      ['column', 'column-hidden', oldSheet?.columnData, newSheet?.columnData, mapper.column, (i: number) => `${columnName(i)}:${columnName(i)}`],
    ] as const) {
      const was = hidden(oldData, map)
      const now = hidden(newData)
      for (const index of now) if (!was.has(index)) add({ ...where, kind, address: label(index), [axis]: index, before: 'visible', after: 'hidden' })
      for (const index of was) if (!now.has(index)) add({ ...where, kind, address: label(index), [axis]: index, before: 'hidden', after: 'visible' })
    }

    // Merged cells.
    const merges = (list: Range[] | undefined, m?: Mapper) => new Set((list ?? []).map((r) => rangeName((m ? mapRange(r, m) : r) as CellRange)))
    const mergedBefore = merges(oldSheet?.mergeData, mapper)
    const mergedAfter = merges(newSheet?.mergeData)
    for (const range of mergedAfter) if (!mergedBefore.has(range)) add({ ...where, kind: 'merge', address: range, before: '', after: `merged ${range}` })
    for (const range of mergedBefore) if (!mergedAfter.has(range)) add({ ...where, kind: 'merge', address: range, before: `merged ${range}`, after: '' })

    // Notes and threaded comments, by cell.
    const commentMap = (noteData: Record<string, Record<string, { note?: unknown }>> | undefined, threadList: Thread[] | undefined, m?: Mapper) => {
      const out = new Map<string, string>()
      for (const [r, columns] of Object.entries(noteData ?? {})) {
        for (const [c, note] of Object.entries(columns ?? {})) {
          const row = m ? m.row(Number(r)) : Number(r)
          const column = m ? m.column(Number(c)) : Number(c)
          out.set(`${columnName(column)}${row + 1}`, `Note: ${noteText(note?.note)}`)
        }
      }
      for (const thread of threadList ?? []) {
        const at = /^([A-Z]+)(\d+)$/.exec(thread.ref ?? '')
        if (!at) continue
        let key = thread.ref!
        if (m) {
          let column = 0
          for (const ch of at[1]) column = column * 26 + ch.charCodeAt(0) - 64
          key = `${columnName(m.column(column - 1))}${m.row(Number(at[2]) - 1) + 1}`
        }
        const text = [noteText(thread.text), ...(thread.children ?? []).map((reply) => noteText(reply.text))].filter(Boolean).join(' / ')
        out.set(key, `${out.has(key) ? `${out.get(key)} | ` : ''}Comment${thread.resolved ? ' (resolved)' : ''}: ${text}`)
      }
      return out
    }
    compareKeyed(
      commentMap(oldId ? notes.before?.[oldId] : undefined, oldId ? threads.before?.[oldId] : undefined, mapper),
      commentMap(notes.after?.[sheet.sheetId], threads.after?.[sheet.sheetId]),
      (key, was, now) => add({ ...where, kind: 'comment', address: key, before: short(was), after: short(now) }),
    )

    // Data validation and conditional formatting, by range + rule summary.
    const byRange = <T extends { ranges?: Range[] }>(list: T[] | undefined, summarise: (item: T) => string, m?: Mapper) => {
      const out = new Map<string, string>()
      for (const item of list ?? []) {
        const key = rangesText(item.ranges, m)
        const text = summarise(item)
        out.set(key, out.has(key) ? `${out.get(key)}; ${text}` : text)
      }
      return out
    }
    compareKeyed(
      byRange(oldId ? validations.before?.[oldId] : undefined, validationSummary, mapper),
      byRange(validations.after?.[sheet.sheetId], validationSummary),
      (key, was, now) => add({ ...where, kind: 'validation', address: key, before: was, after: now }),
    )
    compareKeyed(
      byRange(oldId ? conditionals.before?.[oldId] : undefined, conditionalSummary, mapper),
      byRange(conditionals.after?.[sheet.sheetId], conditionalSummary),
      (key, was, now) => add({ ...where, kind: 'conditional-format', address: key, before: was, after: now }),
    )
  }
  summary = null

  // Sheet order: sheets that kept their place relative to the others are not "moved".
  const matched = diff.sheets.filter((s) => s.status !== 'added' && s.status !== 'removed' && s.previousSheetId)
  const oldOrder = (before.sheetOrder ?? Object.keys(before.sheets ?? {})).filter((id) => matched.some((s) => s.previousSheetId === id))
  const newOrder = (after.sheetOrder ?? Object.keys(after.sheets ?? {})).filter((id) => matched.some((s) => s.sheetId === id))
  const oldIndex = new Map(oldOrder.map((id, i) => [id, i]))
  const sequence = newOrder.map((id) => oldIndex.get(matched.find((s) => s.sheetId === id)!.previousSheetId!) ?? -1)
  const kept = new Set(matchSequences(sequence, [...sequence].sort((x, y) => x - y)).map(([i]) => i))
  newOrder.forEach((id, i) => {
    if (kept.has(i)) return
    const sheet = matched.find((s) => s.sheetId === id)!
    const item = { sheet: sheet.name, sheetId: id, previousSheetId: sheet.previousSheetId, kind: 'sheet-moved' as const, before: `position ${sequence[i] + 1}`, after: `position ${i + 1}` }
    differences.push({ id: differences.length + 1, ...item })
    const owner = sheets.find((s) => s.sheetId === id)
    if (owner) {
      owner.counts['sheet-moved'] = 1
      owner.total++
    }
  })

  // Defined names (workbook level).
  type Name = { name?: string; formulaOrRefString?: string; localSheetId?: string; hidden?: boolean }
  const nameMap = (book: Snapshot) => {
    const out = new Map<string, string>()
    for (const entry of Object.values(resource<Record<string, Name>>(book, 'SHEET_DEFINED_NAME_PLUGIN') ?? {})) {
      if (!entry?.name || entry.hidden) continue
      const scope = entry.localSheetId && entry.localSheetId !== 'AllDefaultWorkbook' ? book.sheets?.[entry.localSheetId]?.name ?? entry.localSheetId : ''
      out.set(scope ? `${scope}!${entry.name}` : entry.name, entry.formulaOrRefString ?? '')
    }
    return out
  }
  compareKeyed(nameMap(before), nameMap(after), (key, was, now) => {
    differences.push({ id: differences.length + 1, kind: 'name', sheet: '', address: key, before: was, after: now })
  })

  const counts: Partial<Record<DifferenceKind, number>> = {}
  for (const item of differences) counts[item.kind] = (counts[item.kind] ?? 0) + 1
  // Cell counts are exact even when the list was cut.
  for (const sheet of diff.sheets) {
    if (!sheet.truncated) continue
    const summaryOf = sheets.find((s) => s.sheetId === sheet.sheetId || s.previousSheetId === sheet.previousSheetId)
    if (summaryOf) summaryOf.total = Math.max(summaryOf.total, sheet.counts.added + sheet.counts.removed + sheet.counts.changed)
  }
  const elapsedMs = (typeof performance !== 'undefined' ? performance.now() : Date.now()) - started
  return { differences, sheets, counts, total: differences.length, identical: differences.length === 0, truncated, elapsedMs }
}

/** The first few values of a row or column, for the report. */
function lineText(sheet: SnapshotSheet | undefined, axis: 'row' | 'column', index: number): string {
  const values: string[] = []
  const take = (cell: Parameters<typeof cellContent>[0]) => {
    const text = displayContent(cellContent(cell))
    if (text) values.push(text)
  }
  if (axis === 'row') {
    const line = sheet?.cellData?.[index] ?? {}
    for (const c of Object.keys(line).map(Number).sort((x, y) => x - y)) {
      take(line[c])
      if (values.length >= 6) break
    }
  } else {
    for (const r of Object.keys(sheet?.cellData ?? {}).map(Number).sort((x, y) => x - y)) {
      take(sheet?.cellData?.[r]?.[index])
      if (values.length >= 6) break
    }
  }
  return short(values.join(' | ') || '(empty)')
}

function addCell(change: CellChange, where: Pick<Difference, 'sheet' | 'sheetId' | 'previousSheetId'>, add: (item: Omit<Difference, 'id'>) => void): void {
  const at = {
    ...where,
    address: change.address,
    row: change.row,
    column: change.column,
    ...(change.beforeAddress ? { beforeAddress: change.beforeAddress, beforeRow: change.beforeRow, beforeColumn: change.beforeColumn } : {}),
  }
  if (change.kind === 'added') {
    add({ ...at, kind: 'cell-added', before: '', after: displayContent(change.after) })
    return
  }
  if (change.kind === 'removed') {
    add({ ...at, kind: 'cell-removed', before: displayContent(change.before), after: '' })
    return
  }
  if (change.formulaChanged) add({ ...at, kind: 'formula', before: displayContent(change.before), after: displayContent(change.after), detail: change.valueChanged ? `value ${displayContent(change.before, true)} → ${displayContent(change.after, true)}` : undefined })
  else if (change.valueChanged) add({ ...at, kind: 'value', before: displayContent(change.before, true), after: displayContent(change.after, true), detail: change.after?.formula ? 'calculated value' : undefined })
  if (change.styleChanged && change.styleParts) {
    const parts = change.styleParts
    if (parts.includes('numberFormat')) {
      add({ ...at, kind: 'number-format', before: pick(change.beforeStyle, 'format'), after: pick(change.afterStyle, 'format') })
    }
    if (parts.some((part) => part !== 'numberFormat')) {
      add({ ...at, kind: 'style', before: strip(change.beforeStyle), after: strip(change.afterStyle), detail: parts.filter((p) => p !== 'numberFormat').join(', ') })
    }
  }
}

/** One part ("format: 0%") from a style description. */
function pick(description: string | undefined, label: string): string {
  const part = (description ?? '').split('; ').find((text) => text.startsWith(`${label}: `))
  return part ? part.slice(label.length + 2) : ''
}

/** A style description without its number format part. */
function strip(description: string | undefined): string {
  return (description ?? '').split('; ').filter((text) => !text.startsWith('format: ')).join('; ')
}
