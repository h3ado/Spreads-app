/**
 * "Show changes since…": which cells differ between the workbook at a past time
 * and now, by kind, and (for shared workbooks) who changed them. Pure: no engine,
 * no DOM.
 *
 * The differences come from the aligned workbook compare (src/compare), run on
 * the snapshot at that time (a saved version, or the shared workbook rebuilt at
 * that revision by the server) and the open workbook. For shared workbooks the
 * change journal, moved forward to today's addresses (journal.ts), names the
 * people behind each cell; when the server could not rebuild the exact revision
 * (it was compacted away) the journal's cells are added to the marks too, so
 * nothing changed in between is missed. When the journal holds every change
 * since that time (the usual case) it alone gives the answer: its addresses are
 * exact, where aligning a sparse sheet by content has to guess.
 */
import { compareWorkbooks, type Difference } from '../compare/compare'
import { columnName } from '../io/a1'
import type { Snapshot } from '../workbook/diff'
import { type Author, forwardRecords, type HistoryRecord, summaryText } from './journal'
import type { Highlights } from './overlay'

export type MarkKind = 'value' | 'formula' | 'format' | 'inserted'

export const MARK_LABEL: Record<MarkKind, string> = { value: 'Value', formula: 'Formula', format: 'Format', inserted: 'Inserted' }

export interface ChangeMark {
  sheetId: string
  row: number
  col: number
  kind: MarkKind
  before: string
  after: string
  /** Author ids, most recent first (shared workbooks). */
  authors: string[]
  /** When it last changed (shared workbooks). */
  time?: number
}

export interface ChangeLine {
  sheetId: string
  /** Index on its axis (rows: row, columns: column). */
  index: number
  authors: string[]
}

export interface ChangesResult {
  marks: ChangeMark[]
  insertedRows: ChangeLine[]
  insertedCols: ChangeLine[]
  deletedRows: number
  deletedCols: number
  counts: Record<MarkKind, number>
  /** Cells (and inserted rows/columns) per author (shared workbooks), most first. */
  byAuthor: Array<{ author: Author | null; id: string; count: number }>
  /** Sheet id -> name, for the list. */
  sheetNames: Record<string, string>
  /** Differences outside cells (sheets, names, merges...), as text. */
  other: string[]
  truncated: boolean
  elapsedMs: number
}

export interface JournalInput {
  records: HistoryRecord[]
  authors: Record<string, Author | null>
  /** Whether the "before" snapshot is exactly the revision asked for. */
  exact: boolean
  /**
   * Whether the journal holds every change since then. It then is the whole
   * answer (exact addresses, no alignment guesswork) and the compare is skipped.
   */
  complete?: boolean
}

const CELL_KINDS: Partial<Record<Difference['kind'], MarkKind>> = {
  value: 'value',
  'cell-added': 'value',
  'cell-removed': 'value',
  formula: 'formula',
  'number-format': 'format',
  style: 'format',
}
const RANK: Record<MarkKind, number> = { inserted: 0, formula: 1, value: 2, format: 3 }

export const cellKey = (sheetId: string, row: number, col: number) => `${sheetId}!${row},${col}`

/** The marks and summary for the open workbook against `before`. */
export function changesBetween(before: Snapshot, after: Snapshot, journal?: JournalInput, options: { maxCells?: number } = {}): ChangesResult {
  const started = typeof performance !== 'undefined' ? performance.now() : Date.now()
  const compare = journal?.complete ? null : compareWorkbooks(before, after, { maxCellChanges: options.maxCells ?? 200_000 })
  const marks = new Map<string, ChangeMark>()
  const insertedRows = new Map<string, Map<number, Set<string>>>()
  const insertedCols = new Map<string, Map<number, Set<string>>>()
  const sheetNames: Record<string, string> = {}
  for (const id of after.sheetOrder ?? Object.keys(after.sheets ?? {})) sheetNames[id] = after.sheets?.[id]?.name ?? id
  const other: string[] = []
  let deletedRows = 0
  let deletedCols = 0
  const line = (map: Map<string, Map<number, Set<string>>>, sheetId: string, index: number) => {
    let bySheet = map.get(sheetId)
    if (!bySheet) map.set(sheetId, (bySheet = new Map()))
    let authors = bySheet.get(index)
    if (!authors) bySheet.set(index, (authors = new Set()))
    return authors
  }
  const put = (mark: ChangeMark) => {
    const key = cellKey(mark.sheetId, mark.row, mark.col)
    const existing = marks.get(key)
    if (!existing) marks.set(key, mark)
    else if (RANK[mark.kind] < RANK[existing.kind]) marks.set(key, { ...mark, authors: existing.authors, time: existing.time })
  }

  for (const difference of compare?.differences ?? []) {
    const sheetId = difference.sheetId
    const kind = CELL_KINDS[difference.kind]
    if (kind && sheetId && difference.row !== undefined && difference.column !== undefined) {
      // A cell that appeared (or went) with a formula is a formula change.
      const formulaCell = kind === 'value' && (hasFormula(after, sheetId, difference.row, difference.column) || (difference.previousSheetId !== undefined && hasFormula(before, difference.previousSheetId, difference.beforeRow ?? difference.row, difference.beforeColumn ?? difference.column)))
      put({ sheetId, row: difference.row, col: difference.column, kind: formulaCell ? 'formula' : kind, before: difference.before, after: difference.after, authors: [] })
    } else if (difference.kind === 'row-inserted' && sheetId && difference.row !== undefined) line(insertedRows, sheetId, difference.row)
    else if (difference.kind === 'column-inserted' && sheetId && difference.column !== undefined) line(insertedCols, sheetId, difference.column)
    else if (difference.kind === 'row-deleted') deletedRows++
    else if (difference.kind === 'column-deleted') deletedCols++
    else if (!kind) other.push(`${difference.sheet ? `${difference.sheet}${difference.address ? `!${difference.address}` : ''}: ` : ''}${difference.kind.replace(/-/g, ' ')}${difference.before || difference.after ? ` (${difference.before || '—'} → ${difference.after || '—'})` : ''}`)
  }

  const counts: Record<string, number> = {}
  if (journal) {
    const fromJournal = !journal.exact || !!journal.complete
    const forward = forwardRecords(journal.records)
    const journalKinds = new Map<string, Set<string>>()
    // Newest record last: walk backwards so the most recent author comes first.
    for (let i = forward.cells.length - 1; i >= 0; i--) {
      const { record, row, col } = forward.cells[i]
      if (!sheetNames[record.sheetId]) continue
      const key = cellKey(record.sheetId, row, col)
      let mark = marks.get(key)
      if (!mark && fromJournal) {
        const kind: MarkKind = record.kind === 'format' ? 'format' : record.kind === 'formula' ? 'formula' : 'value'
        mark = { sheetId: record.sheetId, row, col, kind, before: summaryText(record.before), after: summaryText(record.after), authors: [] }
        marks.set(key, mark)
      }
      if (!mark) continue
      if (!mark.authors.includes(record.author)) mark.authors.push(record.author)
      mark.time = Math.max(mark.time ?? 0, record.time)
      if (fromJournal) {
        mark.before = summaryText(record.before)
        const kinds = journalKinds.get(key) ?? new Set<string>()
        kinds.add(record.kind)
        journalKinds.set(key, kinds)
      }
    }
    if (journal.complete) {
      // Net effect per cell: a value changed and changed back is no change (unless its format changed).
      for (const [key, kinds] of journalKinds) {
        const mark = marks.get(key)
        if (!mark) continue
        const valueChanged = mark.before !== mark.after
        if (!valueChanged && !kinds.has('format')) marks.delete(key)
        else mark.kind = !valueChanged ? 'format' : kinds.has('formula') || mark.before.startsWith('=') || mark.after.startsWith('=') ? 'formula' : 'value'
      }
      for (const record of journal.records) {
        if (!('op' in record) || record.op !== 'remove' || !sheetNames[record.sheetId]) continue
        if (record.axis === 'row') deletedRows += record.count ?? 0
        else deletedCols += record.count ?? 0
      }
    }
    for (const [map, from] of [[insertedRows, forward.insertedRows], [insertedCols, forward.insertedCols]] as const) {
      for (const [sheetId, set] of from) {
        if (!sheetNames[sheetId]) continue
        for (const index of set) {
          const known = map.get(sheetId)?.get(index)
          if (known || fromJournal) line(map, sheetId, index)
        }
      }
    }
    // Who inserted rows and columns: the journal's insert records, moved forward like cells.
    const authorsOfInserts = insertAuthors(journal.records)
    for (const [map, which] of [[insertedRows, 'row'], [insertedCols, 'col']] as const) {
      for (const [sheetId, byIndex] of map) {
        for (const [index, authors] of byIndex) for (const author of authorsOfInserts.get(`${which}:${sheetId}:${index}`) ?? []) authors.add(author)
      }
    }
  }

  // Inserted rows and columns are marked as such; their cells are not listed separately.
  for (const [sheetId, byIndex] of insertedRows) {
    for (const mark of marks.values()) if (mark.sheetId === sheetId && byIndex.has(mark.row)) mark.kind = 'inserted'
  }
  for (const [sheetId, byIndex] of insertedCols) {
    for (const mark of marks.values()) if (mark.sheetId === sheetId && byIndex.has(mark.col)) mark.kind = 'inserted'
  }
  const list = [...marks.values()]
  for (const kind of ['value', 'formula', 'format', 'inserted'] as const) counts[kind] = 0
  for (const mark of list) counts[mark.kind]++
  const lines = (map: Map<string, Map<number, Set<string>>>): ChangeLine[] => [...map].flatMap(([sheetId, byIndex]) => [...byIndex].map(([index, authors]) => ({ sheetId, index, authors: [...authors] }))).sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.index - b.index)
  const perAuthor = new Map<string, number>()
  for (const mark of list) for (const id of mark.authors) perAuthor.set(id, (perAuthor.get(id) ?? 0) + 1)
  for (const map of [insertedRows, insertedCols]) {
    for (const byIndex of map.values()) for (const authors of byIndex.values()) for (const id of authors) perAuthor.set(id, (perAuthor.get(id) ?? 0) + 1)
  }
  const byAuthor = [...perAuthor].map(([id, count]) => ({ id, count, author: journal?.authors[id] ?? null })).sort((a, b) => b.count - a.count)
  list.sort((a, b) => (sheetOrderIndex(after, a.sheetId) - sheetOrderIndex(after, b.sheetId)) || a.row - b.row || a.col - b.col)
  return {
    marks: list,
    insertedRows: lines(insertedRows),
    insertedCols: lines(insertedCols),
    deletedRows,
    deletedCols,
    counts: counts as Record<MarkKind, number>,
    byAuthor,
    sheetNames,
    other,
    truncated: compare?.truncated ?? false,
    elapsedMs: (typeof performance !== 'undefined' ? performance.now() : Date.now()) - started,
  }
}

function hasFormula(snapshot: Snapshot, sheetId: string, row: number, col: number): boolean {
  const cell = snapshot.sheets?.[sheetId]?.cellData?.[row]?.[col]
  return !!cell && ((typeof cell.f === 'string' && cell.f.startsWith('=')) || !!cell.si)
}

function sheetOrderIndex(snapshot: Snapshot, sheetId: string): number {
  const index = snapshot.sheetOrder?.indexOf(sheetId) ?? -1
  return index < 0 ? Number.MAX_SAFE_INTEGER : index
}

/** `row:<sheet>:<index>` -> authors of the inserts that created that row (or column), at today's index. */
function insertAuthors(records: HistoryRecord[]): Map<string, Set<string>> {
  const out = new Map<string, Set<string>>()
  const structural = records.filter((record) => 'op' in record)
  structural.forEach((record, i) => {
    if (!('op' in record) || record.op !== 'insert' || !record.axis) return
    const later = structural.slice(i + 1).filter((r) => r.sheetId === record.sheetId)
    const sets = (result: ReturnType<typeof forwardRecords>) => (record.axis === 'row' ? result.insertedRows : result.insertedCols).get(record.sheetId)
    // This insert's rows moved forward, minus the rows the later inserts created.
    const createdLater = sets(forwardRecords(later)) ?? new Set<number>()
    for (const index of sets(forwardRecords([record, ...later])) ?? []) {
      if (createdLater.has(index)) continue
      const key = `${record.axis}:${record.sheetId}:${index}`
      const authors = out.get(key) ?? new Set<string>()
      authors.add(record.author)
      out.set(key, authors)
    }
  })
  return out
}

/** "B7" for a mark. */
export const markAddress = (mark: { row: number; col: number }) => `${columnName(mark.col)}${mark.row + 1}`

/** The marks indexed for the overlay (sheet -> row -> marks; inserted rows and columns as sets). */
export function highlightsOf(unitId: string, result: ChangesResult): Highlights {
  const cells = new Map<string, Map<number, Array<{ col: number; kind: MarkKind }>>>()
  for (const mark of result.marks) {
    let rows = cells.get(mark.sheetId)
    if (!rows) cells.set(mark.sheetId, (rows = new Map()))
    let list = rows.get(mark.row)
    if (!list) rows.set(mark.row, (list = []))
    list.push({ col: mark.col, kind: mark.kind })
  }
  const lines = (list: ChangesResult['insertedRows']) => {
    const out = new Map<string, Set<number>>()
    for (const line of list) {
      const set = out.get(line.sheetId) ?? new Set<number>()
      set.add(line.index)
      out.set(line.sheetId, set)
    }
    return out
  }
  return { unitId, cells, rows: lines(result.insertedRows), cols: lines(result.insertedCols) }
}
