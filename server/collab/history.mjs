// @ts-check
/**
 * Cell history for shared workbooks: a per-document change journal that outlives
 * log compaction.
 *
 *   <data dir>/docs/<id>/history.jsonl   one record per line, append-only
 *
 * Two kinds of record, both stamped with the revision, server time and author of
 * the change that produced them, in the order the mutations ran:
 *
 *   cell        { rev, time, author, sheetId, row, col, kind, before, after }
 *               `row`/`col` are the cell's address at that revision; `before`
 *               and `after` are { v?, f? } (null = empty); kind is value,
 *               formula, format or clear.
 *   structural  { rev, time, author, sheetId, op, axis?, at?, count?, to? }
 *               op is insert / remove / move (rows or columns, as in
 *               src/collab/ot/axis.ts), insert-sheet or remove-sheet.
 *
 * The server holds no spreadsheet engine, so the "before" of each cell comes from
 * a cell shadow (`CellShadow`): just the cell matrix of every sheet (values,
 * formulas, styles), rebuilt from the compaction snapshot plus the log and kept up
 * to date by applying the cell-level mutations the same way Univer's handlers do.
 * Everything else in a mutation (row heights, merges, comments...) is ignored.
 *
 * A cell's history follows the cell, not the address: from its current address
 * the query walks the journal backwards, undoing each row/column insert, remove
 * and move on the way, and stops where the cell was inserted (a row inserted
 * above it shifts it; a row inserted *at* it means older changes belonged to some
 * other cell). Records older than the retention age (default 90 days) are thinned
 * away; nothing else ever rewrites the file.
 */
import { appendFileSync, existsSync, readFileSync, renameSync, writeFileSync } from 'node:fs'

/**
 * @typedef {{ v?: unknown, f?: string } | null} CellSummary
 * @typedef {'value' | 'formula' | 'format' | 'clear'} CellKind
 * @typedef {{ rev: number, time: number, author: string, sheetId: string, row: number, col: number, kind: CellKind, before: CellSummary, after: CellSummary }} CellRecord
 * @typedef {'insert' | 'remove' | 'move' | 'insert-sheet' | 'remove-sheet'} StructuralOp
 * @typedef {{ rev: number, time: number, author: string, sheetId: string, op: StructuralOp, axis?: 'row' | 'col', at?: number, count?: number, to?: number }} StructuralRecord
 * @typedef {CellRecord | StructuralRecord} HistoryRecord
 * @typedef {{ kind: 'insert' | 'remove', sheet: string, axis: 'row' | 'col', at: number, count: number } | { kind: 'move', sheet: string, axis: 'row' | 'col', from: number, count: number, to: number }} Structural
 * @typedef {Record<string, unknown>} Cell
 * @typedef {Record<string, Record<string, Cell | null | undefined> | undefined>} Matrix
 */

export const DEFAULT_HISTORY_DAYS = 90
/** Most cell records one change may write; a bigger paste is journaled up to here. */
export const MAX_CELLS_PER_CHANGE = 100_000
const DAY_MS = 86_400_000

/** @param {unknown} value @returns {value is Record<string, any>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)
const clone = (/** @type {any} */ value) => (value === undefined ? value : JSON.parse(JSON.stringify(value)))
const isFormula = (/** @type {unknown} */ value) => typeof value === 'string' && value.length > 1 && value[0] === '='

// ------------------------------------------------------------------ axis arithmetic
// The same segments as src/collab/ot/axis.ts (tests/history check both agree).

/** @param {Structural} op @returns {Array<{ start: number, end: number, delta: number | null }>} */
export function segments(op) {
  if (op.kind === 'insert') return [{ start: 0, end: op.at - 1, delta: 0 }, { start: op.at, end: Infinity, delta: op.count }]
  if (op.kind === 'remove') {
    return [
      { start: 0, end: op.at - 1, delta: 0 },
      { start: op.at, end: op.at + op.count - 1, delta: null },
      { start: op.at + op.count, end: Infinity, delta: -op.count },
    ]
  }
  const { from, count, to } = /** @type {{ from: number, count: number, to: number }} */ (op)
  if (to < from) {
    return [
      { start: 0, end: to - 1, delta: 0 },
      { start: to, end: from - 1, delta: count },
      { start: from, end: from + count - 1, delta: to - from },
      { start: from + count, end: Infinity, delta: 0 },
    ]
  }
  if (to <= from + count) return [{ start: 0, end: Infinity, delta: 0 }]
  return [
    { start: 0, end: from - 1, delta: 0 },
    { start: from, end: from + count - 1, delta: to - count - from },
    { start: from + count, end: to - 1, delta: -count },
    { start: to, end: Infinity, delta: 0 },
  ]
}

/** New index of `index` after `op`, or null when it removed it. @param {Structural} op @param {number} index */
export function mapIndex(op, index) {
  for (const s of segments(op)) if (index >= s.start && index <= s.end) return s.delta === null ? null : index + s.delta
  return index
}

/** The index before `op` that ended up at `index`, or null when `op` created it (an insert). @param {Structural} op @param {number} index */
export function unmapIndex(op, index) {
  for (const s of segments(op)) {
    if (s.delta === null) continue
    const before = index - s.delta
    if (before >= s.start && before <= s.end) return before
  }
  // Only an insert leaves indices nothing maps to: the rows or columns it created.
  return op.kind === 'insert' ? null : index
}

/** A structural record as an axis op (null for sheet records). @param {StructuralRecord} record @returns {Structural | null} */
export function recordOp(record) {
  if (!record.axis || record.at === undefined || record.count === undefined) return null
  if (record.op === 'move') return { kind: 'move', sheet: record.sheetId, axis: record.axis, from: record.at, count: record.count, to: record.to ?? record.at }
  if (record.op === 'insert' || record.op === 'remove') return { kind: record.op, sheet: record.sheetId, axis: record.axis, at: record.at, count: record.count }
  return null
}

/** The row/column op a mutation performs (same as structuralOf in src/collab/ot/transform.ts). @param {{ id: string, params: any }} m @returns {Structural | null} */
export function structuralOf(m) {
  const p = m.params ?? {}
  try {
    switch (m.id) {
      case 'sheet.mutation.insert-row': return { kind: 'insert', sheet: p.subUnitId, axis: 'row', at: p.range.startRow, count: p.range.endRow - p.range.startRow + 1 }
      case 'sheet.mutation.insert-col': return { kind: 'insert', sheet: p.subUnitId, axis: 'col', at: p.range.startColumn, count: p.range.endColumn - p.range.startColumn + 1 }
      case 'sheet.mutation.remove-rows': return { kind: 'remove', sheet: p.subUnitId, axis: 'row', at: p.range.startRow, count: p.range.endRow - p.range.startRow + 1 }
      case 'sheet.mutation.remove-col': return { kind: 'remove', sheet: p.subUnitId, axis: 'col', at: p.range.startColumn, count: p.range.endColumn - p.range.startColumn + 1 }
      case 'sheet.mutation.move-rows': return { kind: 'move', sheet: p.subUnitId, axis: 'row', from: p.sourceRange.startRow, count: p.sourceRange.endRow - p.sourceRange.startRow + 1, to: p.targetRange.startRow }
      case 'sheet.mutation.move-columns': return { kind: 'move', sheet: p.subUnitId, axis: 'col', from: p.sourceRange.startColumn, count: p.sourceRange.endColumn - p.sourceRange.startColumn + 1, to: p.targetRange.startColumn }
      default: return null
    }
  } catch {
    return null
  }
}

// ------------------------------------------------------------------ cells

/** What a stored cell shows, for the journal: its formula, or its value (rich text as text); null when empty. @param {Cell | null | undefined} cell @returns {CellSummary} */
export function summarize(cell) {
  if (!cell) return null
  if (isFormula(cell.f)) return { f: /** @type {string} */ (cell.f) }
  if (cell.si && !cell.f) return { f: '=(shared formula)' }
  const text = isObject(cell.p) && isObject(cell.p.body) && typeof cell.p.body.dataStream === 'string' ? cell.p.body.dataStream.replace(/\r?\n$/, '').replace(/\r$/, '') : ''
  if (text) return { v: text }
  if (cell.v === undefined || cell.v === null || cell.v === '') return null
  return { v: cell.t === 3 ? cell.v === 1 || cell.v === true || cell.v === 'TRUE' || cell.v === '1' : cell.v }
}

const styleKey = (/** @type {Cell | null | undefined} */ cell) => (cell && cell.s ? JSON.stringify(cell.s) : '')
const sameSummary = (/** @type {CellSummary} */ a, /** @type {CellSummary} */ b) => JSON.stringify(a) === JSON.stringify(b)

/** Style `b` merged onto `a` as Univer's mergeStyle does (key by key, borders by side; null deletes). */
function mergeStyle(/** @type {Record<string, any> | null} */ a, /** @type {Record<string, any>} */ b) {
  const out = clone(a ?? {})
  for (const [key, value] of Object.entries(b)) {
    if (key === 'bd' && isObject(value)) {
      const sides = isObject(out.bd) ? { ...out.bd } : {}
      for (const [side, border] of Object.entries(value)) {
        if (border === null) delete sides[side]
        else sides[side] = clone(border)
      }
      out.bd = sides
    } else if (value === null) delete out[key]
    else out[key] = clone(value)
  }
  return out
}

const OVERWRITE = ['f', 'p', 'si', 'custom', 'ref', 'xf', 'ft', 'fd']
const FORMULA_SKIP_TRIGGERS = new Set(['sheet.command.set-style', 'sheet.command.set-border', 'sheet.command.clear-selection-format', 'sheet.command.set-range-custom-metadata'])

/** Whether every cell of a set-range-values matrix sets only a style. @param {Matrix} matrix */
function styleOnly(matrix) {
  let any = false
  for (const columns of Object.values(matrix)) {
    for (const cell of Object.values(columns ?? {})) {
      any = true
      if (!cell || Object.keys(cell).length !== 1 || !('s' in cell)) return false
    }
  }
  return any
}

/**
 * The cell after Univer's set-range-values handler writes `next` over `old`, with
 * the formula engine's pre-write rewrite folded in (see src/collab/ot/cells.ts).
 * @param {Cell | null | undefined} old @param {Cell | null} next @param {boolean} hooked @param {boolean} override
 * @returns {Cell | null}
 */
export function writeCell(old, next, hooked, override) {
  if (next === null) return null
  const out = /** @type {Cell} */ (clone(old ?? {}))
  let write = next
  if (hooked) write = isFormula(next.f) ? { si: null, v: null, t: null, ...next } : { f: null, si: null, ...next }
  for (const key of OVERWRITE) {
    if (!(key in write)) continue
    if (write[key] === null || write[key] === undefined) delete out[key]
    else out[key] = clone(write[key])
  }
  if ('v' in write) {
    if (write.v === null || write.v === undefined) {
      delete out.v
      delete out.t
    } else {
      out.v = write.v
      if (write.t !== undefined && write.t !== null) out.t = write.t
      else delete out.t
    }
  } else if ('t' in write && write.t === null) delete out.t
  if ('s' in write) {
    if (!write.s) delete out.s
    else if (override || !isObject(write.s)) out.s = clone(write.s)
    else {
      const merged = mergeStyle(isObject(out.s) ? out.s : null, write.s)
      if (Object.keys(merged).length) out.s = merged
      else delete out.s
    }
  }
  return Object.keys(out).length ? out : null
}

/** Remaps a sparse integer-keyed object through an axis op (removed keys dropped). @param {Record<string, any> | undefined} object @param {Structural} op */
function remapKeys(object, op) {
  /** @type {Record<string, any>} */
  const out = {}
  if (!object) return out
  for (const [key, value] of Object.entries(object)) {
    const next = mapIndex(op, Number(key))
    if (next !== null) out[next] = value
  }
  return out
}

/**
 * The cell matrices of a workbook, kept in step with the log: enough to know what
 * each cell held before a change, and to rebuild a cell-level snapshot at any
 * revision the log still covers.
 */
export class CellShadow {
  /** @param {Record<string, any>} workbook the app's .sheet workbook JSON */
  constructor(workbook) {
    /** @type {Record<string, any>} */
    this.base = workbook
    const styles = isObject(workbook.styles) ? workbook.styles : {}
    /** @type {Map<string, Matrix>} */
    this.sheets = new Map()
    for (const [id, sheet] of Object.entries(isObject(workbook.sheets) ? workbook.sheets : {})) {
      /** @type {Matrix} */
      const matrix = {}
      for (const [row, columns] of Object.entries(isObject(sheet?.cellData) ? sheet.cellData : {})) {
        if (!isObject(columns)) continue
        /** @type {Record<string, Cell>} */
        const out = {}
        for (const [col, cell] of Object.entries(columns)) {
          if (!isObject(cell)) continue
          const copy = { ...cell }
          if (typeof copy.s === 'string') {
            if (isObject(styles[copy.s])) copy.s = styles[copy.s]
            else delete copy.s
          }
          out[col] = copy
        }
        matrix[row] = out
      }
      this.sheets.set(id, matrix)
    }
    /** @type {string[]} */
    this.order = Array.isArray(workbook.sheetOrder) ? [...workbook.sheetOrder] : [...this.sheets.keys()]
    /** Removed sheets keep their data here, for the workbook rebuilt at a revision. @type {Map<string, Record<string, any>>} */
    this.sheetMeta = new Map(Object.entries(isObject(workbook.sheets) ? workbook.sheets : {}))
  }

  /** @param {string} sheetId @param {number} row @param {number} col */
  cell(sheetId, row, col) {
    return this.sheets.get(sheetId)?.[row]?.[col] ?? null
  }

  /**
   * Applies one change (a log entry's mutations, in order) and returns the journal
   * records it produces (without rev/time/author).
   * @param {Array<{ id: string, params: any }>} muts
   * @returns {Array<Omit<CellRecord, 'rev' | 'time' | 'author'> | Omit<StructuralRecord, 'rev' | 'time' | 'author'>>}
   */
  apply(muts) {
    /** @type {any[]} */
    const records = []
    /** Cell records of this change by address, so a cell written twice gets one record (first before, last after). @type {Map<string, any>} */
    let pending = new Map()
    let cells = 0
    const flush = () => {
      for (const record of pending.values()) {
        const now = this.cell(record.sheetId, record.row, record.col)
        const after = summarize(now)
        const formatChanged = record.style !== styleKey(now)
        if (sameSummary(record.before, after) && !formatChanged) continue
        const kind = !sameSummary(record.before, after) ? (after === null ? 'clear' : after.f !== undefined || record.before?.f !== undefined ? 'formula' : 'value') : 'format'
        records.push({ sheetId: record.sheetId, row: record.row, col: record.col, kind, before: record.before, after })
      }
      pending = new Map()
    }
    /** @param {string} sheetId @param {number} row @param {number} col */
    const touch = (sheetId, row, col) => {
      const key = `${sheetId}\u0000${row}\u0000${col}`
      if (pending.has(key) || cells >= MAX_CELLS_PER_CHANGE) return
      cells++
      const now = this.cell(sheetId, row, col)
      pending.set(key, { sheetId, row, col, before: summarize(now), style: styleKey(now) })
    }
    for (const m of muts) {
      const p = m.params ?? {}
      const op = structuralOf(m)
      if (op) {
        // Records are kept in mutation order: cell writes so far are settled first.
        flush()
        this.applyStructural(op)
        records.push(op.kind === 'move'
          ? { sheetId: op.sheet, op: 'move', axis: op.axis, at: op.from, count: op.count, to: op.to }
          : { sheetId: op.sheet, op: op.kind, axis: op.axis, at: op.at, count: op.count })
        continue
      }
      switch (m.id) {
        case 'sheet.mutation.set-range-values': {
          if (!isObject(p.cellValue)) break
          const hooked = !FORMULA_SKIP_TRIGGERS.has(p.trigger) && !styleOnly(p.cellValue)
          this.writeMatrix(p.subUnitId, p.cellValue, hooked, !!p.isOverrideStyle, touch)
          break
        }
        case 'sheet.mutation.move-range': {
          // The source cells are cleared (or rewritten), then the target written.
          if (isObject(p.from?.value)) this.writeMatrix(p.from.subUnitId, p.from.value, false, true, touch)
          if (isObject(p.to?.value)) this.writeMatrix(p.to.subUnitId, p.to.value, false, true, touch)
          break
        }
        case 'sheet.mutation.reorder-range': {
          const matrix = this.sheets.get(p.subUnitId)
          const range = p.range
          if (!matrix || !isObject(range) || !isObject(p.order)) break
          /** @type {Array<[number, number, Cell | null]>} */
          const writes = []
          for (const [row, source] of Object.entries(p.order)) {
            for (let col = range.startColumn; col <= range.endColumn; col++) writes.push([Number(row), col, clone(matrix[source]?.[col] ?? null)])
          }
          for (const [row, col] of writes) touch(p.subUnitId, row, col)
          for (const [row, col, cell] of writes) this.put(p.subUnitId, row, col, cell)
          break
        }
        case 'sheet.mutation.set.numfmt': {
          if (!isObject(p.values) || !isObject(p.refMap)) break
          for (const [id, entry] of Object.entries(p.values)) {
            const pattern = p.refMap[id]?.pattern
            if (typeof pattern !== 'string') continue
            this.eachCell(p.subUnitId, entry?.ranges, (row, col) => {
              touch(p.subUnitId, row, col)
              this.put(p.subUnitId, row, col, writeCell(this.cell(p.subUnitId, row, col), { s: { n: { pattern } } }, false, false))
            })
          }
          break
        }
        case 'sheet.mutation.remove.numfmt': {
          this.eachCell(p.subUnitId, p.ranges, (row, col) => {
            const cell = this.cell(p.subUnitId, row, col)
            if (!cell || !isObject(cell.s) || !cell.s.n) return
            touch(p.subUnitId, row, col)
            this.put(p.subUnitId, row, col, writeCell(cell, { s: { n: null } }, false, false))
          })
          break
        }
        case 'sheet.mutation.insert-sheet': {
          const sheet = isObject(p.sheet) ? p.sheet : null
          if (!sheet || typeof sheet.id !== 'string') break
          flush()
          const styles = isObject(p.styles) ? p.styles : {}
          /** @type {Matrix} */
          const matrix = {}
          for (const [row, columns] of Object.entries(isObject(sheet.cellData) ? sheet.cellData : {})) {
            if (!isObject(columns)) continue
            /** @type {Record<string, Cell>} */
            const out = {}
            for (const [col, cell] of Object.entries(columns)) {
              if (!isObject(cell)) continue
              const copy = clone(cell)
              if (typeof copy.s === 'string') copy.s = isObject(styles[copy.s]) ? styles[copy.s] : undefined
              if (copy.s === undefined) delete copy.s
              out[col] = copy
            }
            matrix[row] = out
          }
          this.sheets.set(sheet.id, matrix)
          this.sheetMeta.set(sheet.id, { ...sheet, cellData: undefined })
          const index = typeof p.index === 'number' ? Math.max(0, Math.min(p.index, this.order.length)) : this.order.length
          this.order = this.order.filter((id) => id !== sheet.id)
          this.order.splice(index, 0, sheet.id)
          records.push({ sheetId: sheet.id, op: 'insert-sheet' })
          break
        }
        case 'sheet.mutation.remove-sheet': {
          if (typeof p.subUnitId !== 'string' || !this.sheets.has(p.subUnitId)) break
          flush()
          this.sheets.delete(p.subUnitId)
          this.order = this.order.filter((id) => id !== p.subUnitId)
          records.push({ sheetId: p.subUnitId, op: 'remove-sheet' })
          break
        }
        case 'sheet.mutation.set-worksheet-name': {
          const meta = this.sheetMeta.get(p.subUnitId)
          if (meta && typeof p.name === 'string') this.sheetMeta.set(p.subUnitId, { ...meta, name: p.name })
          break
        }
        case 'sheet.mutation.set-worksheet-order': {
          if (typeof p.subUnitId === 'string' && typeof p.toOrder === 'number' && this.order.includes(p.subUnitId)) {
            this.order = this.order.filter((id) => id !== p.subUnitId)
            this.order.splice(p.toOrder, 0, p.subUnitId)
          }
          break
        }
        default:
          break
      }
    }
    flush()
    return records
  }

  /** @param {string} sheetId @param {unknown} ranges @param {(row: number, col: number) => void} each */
  eachCell(sheetId, ranges, each) {
    if (!this.sheets.has(sheetId) || !Array.isArray(ranges)) return
    let budget = MAX_CELLS_PER_CHANGE
    for (const range of ranges) {
      if (!isObject(range)) continue
      for (let row = range.startRow; row <= range.endRow; row++) {
        for (let col = range.startColumn; col <= range.endColumn; col++) {
          if (budget-- <= 0) return
          each(row, col)
        }
      }
    }
  }

  /** @param {string} sheetId @param {Matrix} values @param {boolean} hooked @param {boolean} override @param {(sheetId: string, row: number, col: number) => void} touch */
  writeMatrix(sheetId, values, hooked, override, touch) {
    if (!this.sheets.has(sheetId)) return
    for (const [row, columns] of Object.entries(values)) {
      if (!isObject(columns)) continue
      for (const [col, cell] of Object.entries(columns)) {
        if (cell === undefined) continue
        const r = Number(row)
        const c = Number(col)
        if (!Number.isInteger(r) || !Number.isInteger(c)) continue
        touch(sheetId, r, c)
        this.put(sheetId, r, c, writeCell(this.cell(sheetId, r, c), isObject(cell) ? cell : null, hooked, override))
      }
    }
  }

  /** @param {string} sheetId @param {number} row @param {number} col @param {Cell | null} cell */
  put(sheetId, row, col, cell) {
    const matrix = this.sheets.get(sheetId)
    if (!matrix) return
    if (cell) (matrix[row] ??= {})[col] = cell
    else if (matrix[row]) {
      delete matrix[row][col]
      if (!Object.keys(matrix[row]).length) delete matrix[row]
    }
  }

  /** @param {Structural} op */
  applyStructural(op) {
    const matrix = this.sheets.get(op.sheet)
    if (!matrix) return
    if (op.axis === 'row') this.sheets.set(op.sheet, remapKeys(matrix, op))
    else {
      /** @type {Matrix} */
      const next = {}
      for (const [row, columns] of Object.entries(matrix)) {
        const mapped = remapKeys(columns, op)
        if (Object.keys(mapped).length) next[row] = mapped
      }
      this.sheets.set(op.sheet, next)
    }
  }

  /**
   * The workbook as the shadow knows it: the base snapshot with each sheet's cells
   * replaced (and sheets added or removed). Everything outside cells is as of the
   * base snapshot.
   */
  workbook() {
    /** @type {Record<string, any>} */
    const sheets = {}
    for (const id of this.order) {
      const meta = this.sheetMeta.get(id) ?? { id }
      sheets[id] = { ...meta, id, cellData: this.sheets.get(id) ?? {} }
    }
    return { ...this.base, sheetOrder: [...this.order], sheets }
  }
}

// ------------------------------------------------------------------ the journal file

/**
 * One document's journal. Records are cached in memory after the first read;
 * appends go to the file and the cache together.
 */
export class HistoryJournal {
  /**
   * @param {string} path
   * @param {{ maxAgeDays?: number, now?: () => number }} [options]
   */
  constructor(path, options = {}) {
    this.path = path
    this.maxAgeMs = Math.max(0, options.maxAgeDays ?? DEFAULT_HISTORY_DAYS) * DAY_MS
    this.now = options.now ?? Date.now
    /** @type {HistoryRecord[] | null} */
    this.cache = null
    this.lastThin = 0
  }

  /** Every record, oldest first. Lines that do not parse (a torn last write) are skipped. @returns {HistoryRecord[]} */
  records() {
    if (this.cache) return this.cache
    /** @type {HistoryRecord[]} */
    const out = []
    if (existsSync(this.path)) {
      const text = readFileSync(this.path, 'utf8')
      let start = 0
      while (start < text.length) {
        let end = text.indexOf('\n', start)
        if (end < 0) end = text.length
        if (end > start) {
          try {
            const record = JSON.parse(text.slice(start, end))
            if (typeof record?.rev === 'number' && typeof record.sheetId === 'string') out.push(record)
          } catch {
            // A partial line from a crash mid-write.
          }
        }
        start = end + 1
      }
    }
    this.cache = out
    return out
  }

  /** The newest revision journaled (0 when empty). */
  lastRev() {
    const records = this.records()
    return records.length ? records[records.length - 1].rev : 0
  }

  /** @param {HistoryRecord[]} records */
  append(records) {
    if (!records.length) return
    appendFileSync(this.path, records.map((record) => `${JSON.stringify(record)}\n`).join(''))
    this.records().push(...records)
    if (this.now() - this.lastThin > DAY_MS) this.thin()
  }

  /** Drops records older than the retention age; rewrites the file only when something goes. Returns how many went. */
  thin() {
    this.lastThin = this.now()
    if (!this.maxAgeMs) return 0
    const cutoff = this.now() - this.maxAgeMs
    const records = this.records()
    let first = 0
    while (first < records.length && records[first].time < cutoff) first++
    if (!first) return 0
    // Keep whole revisions together.
    while (first < records.length && records[first].rev === records[first - 1].rev) first++
    const kept = records.slice(first)
    const tmp = `${this.path}.${process.pid}.tmp`
    writeFileSync(tmp, kept.map((record) => `${JSON.stringify(record)}\n`).join(''))
    renameSync(tmp, this.path)
    this.cache = kept
    return first
  }

  /**
   * Every change to the cell now at (sheetId, row, col) as of revision `rev`
   * (default: the newest), newest first, following it back through row/column
   * inserts, removes and moves.
   * @param {{ sheetId: string, row: number, col: number, rev?: number, limit?: number }} query
   */
  cellHistory(query) {
    return traceCell(this.records(), query)
  }

  /** Records of revisions after `rev`, oldest first. @param {number} rev */
  after(rev) {
    const records = this.records()
    let lo = 0
    let hi = records.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (records[mid].rev <= rev) lo = mid + 1
      else hi = mid
    }
    return records.slice(lo)
  }

  /** The last revision made before `time` (0 when the journal starts later), and whether the journal holds every change since then. @param {number} time */
  revisionAt(time) {
    const records = this.records()
    let rev = 0
    for (const record of records) {
      if (record.time >= time) break
      rev = record.rev
    }
    // Covered when the journal starts at the document's first change, or before `time`.
    return { rev, covered: !records.length || records[0].rev <= 1 || records[0].time < time }
  }
}

/**
 * The backwards walk behind `cellHistory` (pure, for tests and the client).
 * @param {HistoryRecord[]} records oldest first
 * @param {{ sheetId: string, row: number, col: number, rev?: number, limit?: number }} query
 */
export function traceCell(records, query) {
  let row = query.row
  let col = query.col
  const limit = query.limit ?? 500
  /** @type {Array<CellRecord & { row: number, col: number }>} */
  const changes = []
  /** @type {StructuralRecord | null} */
  let born = null
  let truncated = false
  for (let i = records.length - 1; i >= 0; i--) {
    const record = records[i]
    if (query.rev !== undefined && record.rev > query.rev) continue
    if (record.sheetId !== query.sheetId) continue
    if ('op' in record) {
      if (record.op === 'insert-sheet') {
        born = record
        break
      }
      const op = recordOp(record)
      if (!op) continue
      if (op.axis === 'row') {
        const before = unmapIndex(op, row)
        if (before === null) {
          born = record
          break
        }
        row = before
      } else {
        const before = unmapIndex(op, col)
        if (before === null) {
          born = record
          break
        }
        col = before
      }
      continue
    }
    if (record.row === row && record.col === col) {
      if (changes.length >= limit) {
        truncated = true
        break
      }
      changes.push(record)
    }
  }
  return { changes, born, truncated }
}
