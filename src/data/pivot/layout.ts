/**
 * (query result) -> cell grid. Pure.
 *
 * Takes the grouped rows that `pivotSql` asks for and lays them out as the block of
 * cells that is written to the sheet: column headers pivoted from the column keys,
 * row labels (compact: one indented column; tabular: one column per row field),
 * subtotals, grand totals and the "show values as" calculations.
 */
import { keyLabel } from '../db/filters'
import type { CellScalar } from '../model'
import {
  type AxisField, type CalculatedItem, type CellRange, MAX_PIVOT_COLUMNS, MAX_PIVOT_GROUPS, type PivotDef, type ShowAs, valueLabel,
} from './model'
import { levelsOf } from './sql'

export type CellRole = 'corner' | 'columnHeader' | 'rowHeader' | 'value' | 'subtotal' | 'total' | 'blank'

/** Which source rows a value cell stands for; used by drill-down. */
export interface CellRef {
  rowPath: CellScalar[]
  columnPath: CellScalar[]
  value: number
}

export interface GridCell {
  v: string | number | null
  role: CellRole
  /** Indent level of a compact row label. */
  indent?: number
  /** Number format pattern for a value. */
  format?: string
  ref?: CellRef
}

export interface PivotGrid {
  cells: GridCell[][]
  rows: number
  columns: number
  headerRows: number
  headerColumns: number
  /** Things the user should know: truncated columns, too many groups. */
  messages: string[]
  /** The part a chart should plot: last header row, labels and detail values, without grand totals. */
  chartArea: CellRange | null
}

interface Node {
  key: CellScalar
  path: CellScalar[]
  children: Node[]
  parent: Node | null
  /** Position among its siblings after sorting. */
  index: number
}

const pathKey = (rowPath: readonly CellScalar[], columnPath: readonly CellScalar[]) => JSON.stringify([rowPath, columnPath])

function compareKeys(a: CellScalar, b: CellScalar): number {
  if (a === b) return 0
  // Empty keys always go last, whatever the direction.
  if (a === null) return 1
  if (b === null) return -1
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b)
  const x = String(a)
  const y = String(b)
  return x < y ? -1 : x > y ? 1 : 0
}

function buildTree(paths: CellScalar[][], depth: number): Node {
  const root: Node = { key: null, path: [], children: [], parent: null, index: 0 }
  const index = new Map<string, Node>([[JSON.stringify([]), root]])
  for (const path of paths) {
    let parent = root
    for (let level = 0; level < depth; level++) {
      const prefix = path.slice(0, level + 1)
      const id = JSON.stringify(prefix)
      let node = index.get(id)
      if (!node) {
        node = { key: path[level], path: prefix, children: [], parent, index: 0 }
        index.set(id, node)
        parent.children.push(node)
      }
      parent = node
    }
  }
  return root
}

function sortTree(node: Node, fields: readonly AxisField[], level: number, measure: (path: CellScalar[], value: number) => number | null, calculated: readonly CalculatedItem[] = []): void {
  const field = fields[level]
  if (!field) return
  const direction = field.descending ? -1 : 1
  // Calculated items come after the field's own items, in the order they were made (as in Excel).
  const names = calculated.filter((item) => item.field === field.column).map((item) => item.name.toLowerCase())
  const rank = (key: CellScalar) => (typeof key === 'string' ? names.indexOf(key.toLowerCase()) : -1)
  node.children.sort((a, b) => {
    if (names.length && !field.sortBy) {
      const x = rank(a.key)
      const y = rank(b.key)
      if (x !== y) return x === -1 ? -1 : y === -1 ? 1 : x - y
    }
    if (field.sortBy) {
      const x = measure(a.path, field.sortBy.value)
      const y = measure(b.path, field.sortBy.value)
      if (x !== y) {
        if (x === null) return 1
        if (y === null) return -1
        return (x - y) * direction
      }
    } else if (a.key === null || b.key === null) {
      return compareKeys(a.key, b.key)
    }
    // Ties on a value fall back to the label so the order is stable between refreshes.
    return compareKeys(a.key, b.key) * (field.sortBy ? 1 : direction)
  })
  node.children.forEach((child, i) => {
    child.index = i
    sortTree(child, fields, level + 1, measure, calculated)
  })
}

interface Slot {
  path: CellScalar[]
  kind: 'leaf' | 'subtotal' | 'total'
  node: Node | null
}

interface Entry {
  path: CellScalar[]
  kind: 'leaf' | 'group' | 'subtotal' | 'total'
  node: Node | null
  /** Label cells, one per header column. */
  labels: Array<string | null>
  indent: number
  showValues: boolean
}

const PERCENT_FORMAT = '0.00%'
/** What a value cell shows when its calculation failed (Excel's error for a division by zero). */
export const DIV0 = '#DIV/0!'

/**
 * Lays out a pivot.
 * @param rows result rows of `pivotSql`: row keys, column keys, g, then one number per value field.
 */
export function layoutPivot(def: Pick<PivotDef, 'rows' | 'columns' | 'values' | 'options' | 'calculatedItems'>, rows: readonly CellScalar[][]): PivotGrid {
  const R = def.rows.length
  const C = def.columns.length
  const V = def.values.length
  const messages: string[] = []
  // A pivot with no fields still occupies its anchor cell, so it can be selected and edited.
  if (R + C + V === 0) {
    return { cells: [[{ v: null, role: 'corner' }]], rows: 1, columns: 1, headerRows: 1, headerColumns: 1, messages, chartArea: null }
  }
  if (rows.length > MAX_PIVOT_GROUPS) {
    messages.push(`This pivot has more than ${MAX_PIVOT_GROUPS.toLocaleString('en-US')} groups; only part of it is shown. Use fewer or coarser fields.`)
    rows = rows.slice(0, MAX_PIVOT_GROUPS)
  }

  // ---- index the result
  const cube = new Map<string, CellScalar[]>()
  const rowLeaves: CellScalar[][] = []
  const columnLeaves: CellScalar[][] = []
  for (const row of rows) {
    const { rowLevel, columnLevel } = levelsOf(Number(row[R + C]), R, C)
    const rowPath = row.slice(0, rowLevel)
    const columnPath = row.slice(R, R + columnLevel)
    cube.set(pathKey(rowPath, columnPath), row.slice(R + C + 1))
    if (rowLevel === R && columnLevel === 0 && R > 0) rowLeaves.push(rowPath)
    if (columnLevel === C && rowLevel === 0 && C > 0) columnLeaves.push(columnPath)
  }
  const raw = (rowPath: readonly CellScalar[], columnPath: readonly CellScalar[], value: number): number | null => {
    const found = cube.get(pathKey(rowPath, columnPath))?.[value]
    return typeof found === 'number' && Number.isFinite(found) ? found : null
  }

  const rowTree = buildTree(rowLeaves, R)
  const columnTree = buildTree(columnLeaves, C)
  /** A value that is an error (a division by zero in a calculated field or item). */
  const failed = (rowPath: readonly CellScalar[], columnPath: readonly CellScalar[], value: number): boolean => {
    const found = cube.get(pathKey(rowPath, columnPath))?.[value]
    return typeof found === 'number' && !Number.isFinite(found)
  }

  sortTree(rowTree, def.rows, 0, (path, value) => raw(path, [], value), def.calculatedItems)
  sortTree(columnTree, def.columns, 0, (path, value) => raw([], path, value), def.calculatedItems)

  // ---- column slots
  let slots: Slot[] = []
  if (C === 0) {
    slots.push({ path: [], kind: 'total', node: null })
  } else {
    const walk = (node: Node, level: number) => {
      for (const child of node.children) {
        if (level === C - 1) slots.push({ path: child.path, kind: 'leaf', node: child })
        else {
          walk(child, level + 1)
          if (def.columns[level].subtotal) slots.push({ path: child.path, kind: 'subtotal', node: child })
        }
      }
    }
    walk(columnTree, 0)
    const perSlot = Math.max(V, 1)
    const room = Math.floor(MAX_PIVOT_COLUMNS / perSlot) - (def.options.totalColumn ? 1 : 0)
    if (slots.length > room) {
      messages.push(`The column fields produce ${(slots.length * perSlot).toLocaleString('en-US')} columns; only the first ${Math.max(room, 0) * perSlot} are shown (the limit is ${MAX_PIVOT_COLUMNS}). Filter the column field or group it more coarsely.`)
      slots = slots.slice(0, Math.max(room, 0))
    }
    if (def.options.totalColumn) slots.push({ path: [], kind: 'total', node: null })
  }

  // ---- row entries
  const compact = def.options.layout === 'compact'
  const headerColumns = compact ? 1 : Math.max(R, 1)
  const label = (field: AxisField | undefined, key: CellScalar) => keyLabel(key, field?.group)
  const entries: Entry[] = []
  if (R === 0) {
    entries.push({ path: [], kind: 'leaf', node: null, labels: [V || C ? 'Total' : null], indent: 0, showValues: true })
  } else if (compact) {
    const walk = (node: Node, level: number) => {
      for (const child of node.children) {
        const leaf = level === R - 1
        entries.push({
          path: child.path,
          kind: leaf ? 'leaf' : 'group',
          node: child,
          labels: [label(def.rows[level], child.key)],
          indent: level,
          showValues: leaf || !!def.rows[level].subtotal,
        })
        if (!leaf) walk(child, level + 1)
      }
    }
    walk(rowTree, 0)
  } else {
    let previous: CellScalar[] | null = null
    const walk = (node: Node, level: number) => {
      for (const child of node.children) {
        if (level === R - 1) {
          const labels = child.path.map((key, i) => {
            const repeated = previous !== null && JSON.stringify(previous.slice(0, i + 1)) === JSON.stringify(child.path.slice(0, i + 1))
            // The innermost label is always written; outer ones only when they change, unless repeating is on.
            return i === R - 1 || !repeated || def.options.repeatLabels ? label(def.rows[i], key) : null
          })
          entries.push({ path: child.path, kind: 'leaf', node: child, labels, indent: 0, showValues: true })
          previous = child.path
        } else {
          walk(child, level + 1)
          if (def.rows[level].subtotal) {
            const labels: Array<string | null> = new Array(R).fill(null)
            labels[level] = `${label(def.rows[level], child.key)} Total`
            entries.push({ path: child.path, kind: 'subtotal', node: child, labels, indent: 0, showValues: true })
          }
        }
      }
    }
    walk(rowTree, 0)
  }
  if (R > 0 && def.options.totalRow) {
    const labels: Array<string | null> = new Array(headerColumns).fill(null)
    labels[0] = 'Grand Total'
    entries.push({ path: [], kind: 'total', node: null, labels, indent: 0, showValues: true })
  }

  // ---- "show values as"
  const siblingsOf = (node: Node | null): Node[] => node?.parent?.children ?? []
  /** Compares an item with its siblings along the row axis, or along the columns when there are no row fields. */
  const alongSiblings = (entry: Entry, slot: Slot, value: number, mode: 'running' | 'difference' | 'rank'): number | null => {
    const byRows = R > 0
    const node = byRows ? entry.node : slot.node
    if (!node) return null
    const at = (other: Node) => (byRows ? raw(other.path, slot.path, value) : raw(entry.path, other.path, value))
    const own = at(node)
    const siblings = siblingsOf(node)
    if (mode === 'running') {
      let sum = 0
      let any = false
      for (let i = 0; i <= node.index; i++) {
        const n = at(siblings[i])
        if (n !== null) {
          sum += n
          any = true
        }
      }
      return any ? sum : null
    }
    if (own === null) return null
    if (mode === 'difference') {
      if (node.index === 0) return null
      const before = at(siblings[node.index - 1])
      return before === null ? null : own - before
    }
    let rank = 1
    for (const other of siblings) {
      const n = at(other)
      if (n !== null && n > own) rank++
    }
    return rank
  }
  const ratio = (a: number | null, b: number | null) => (a === null || b === null || b === 0 ? null : a / b)
  const shown = (entry: Entry, slot: Slot, value: number, showAs: ShowAs): number | null => {
    const own = raw(entry.path, slot.path, value)
    switch (showAs) {
      case 'pctGrand':
        return ratio(own, raw([], [], value))
      case 'pctRow':
        return ratio(own, raw(entry.path, [], value))
      case 'pctColumn':
        return ratio(own, raw([], slot.path, value))
      case 'running':
      case 'difference':
      case 'rank':
        return alongSiblings(entry, slot, value, showAs)
      default:
        return own
    }
  }
  const formatOf = (value: number): string | undefined => {
    const field = def.values[value]
    if (field.format) return field.format
    const showAs = field.showAs ?? 'none'
    if (showAs === 'pctGrand' || showAs === 'pctRow' || showAs === 'pctColumn') return PERCENT_FORMAT
    if (showAs === 'rank' || field.aggregate === 'count' || field.aggregate === 'countDistinct') return '0'
    return undefined
  }

  // ---- header
  const valueRow = V > 1 || C === 0
  const headerRows = C + (valueRow ? 1 : 0)
  const perSlot = Math.max(V, 1)
  const columns = headerColumns + (V === 0 && C === 0 ? 0 : slots.length * perSlot)
  const cells: GridCell[][] = []
  const blank = (role: CellRole = 'blank'): GridCell => ({ v: null, role })

  for (let h = 0; h < headerRows; h++) {
    const line: GridCell[] = new Array(columns)
    for (let c = 0; c < headerColumns; c++) line[c] = blank('corner')
    cells.push(line)
  }
  if (headerRows > 0) {
    const last = cells[headerRows - 1]
    if (R === 0) last[0] = { v: null, role: 'corner' }
    else if (compact) last[0] = { v: def.rows.map((field) => field.column).join(' / '), role: 'corner' }
    else def.rows.forEach((field, i) => (last[i] = { v: field.column, role: 'corner' }))
    // With more than one header row the top-left cell is free for the column fields' names.
    if (headerRows > 1 && C > 0) cells[0][0] = { v: def.columns.map((field) => field.column).join(' / '), role: 'corner' }
  }
  if (columns > headerColumns) {
    slots.forEach((slot, s) => {
      for (let v = 0; v < perSlot; v++) {
        const at = headerColumns + s * perSlot + v
        for (let level = 0; level < C; level++) {
          let text: string | null = null
          if (slot.kind === 'total') text = level === 0 && v === 0 ? 'Grand Total' : null
          else if (slot.kind === 'subtotal') {
            const depth = slot.path.length
            if (level === depth - 1 && v === 0) text = `${label(def.columns[level], slot.path[level])} Total`
            else if (level < depth - 1) text = groupStart(slots, s, level) && v === 0 ? label(def.columns[level], slot.path[level]) : null
          } else if (level === C - 1) {
            // The innermost column label is written on every column so a chart or a lookup can use that row.
            text = v === 0 || !valueRow ? label(def.columns[level], slot.path[level]) : null
          } else text = groupStart(slots, s, level) && v === 0 ? label(def.columns[level], slot.path[level]) : null
          cells[level][at] = { v: text, role: 'columnHeader' }
        }
        if (valueRow) cells[headerRows - 1][at] = { v: V ? valueLabel(def.values[v]) : null, role: 'columnHeader' }
      }
    })
  }

  // ---- body
  const emptyText = def.options.emptyText
  for (const entry of entries) {
    const line: GridCell[] = new Array(columns)
    const labelRole: CellRole = entry.kind === 'total' ? 'total' : entry.kind === 'subtotal' || entry.kind === 'group' ? 'subtotal' : 'rowHeader'
    for (let c = 0; c < headerColumns; c++) {
      const text = entry.labels[c] ?? null
      line[c] = { v: text, role: text === null && entry.kind === 'leaf' ? 'rowHeader' : labelRole, indent: c === 0 && entry.indent ? entry.indent : undefined }
    }
    if (columns > headerColumns) {
      slots.forEach((slot, s) => {
        for (let v = 0; v < perSlot; v++) {
          const at = headerColumns + s * perSlot + v
          if (V === 0 || !entry.showValues) {
            line[at] = blank(entry.kind === 'group' ? 'subtotal' : 'blank')
            continue
          }
          const field = def.values[v]
          const showAs = field.showAs ?? 'none'
          const ownFailed = failed(entry.path, slot.path, v)
          const number = ownFailed ? null : shown(entry, slot, v, showAs)
          const role: CellRole = entry.kind === 'total' || slot.kind === 'total' && C > 0
            ? 'total'
            : entry.kind === 'subtotal' || entry.kind === 'group' || slot.kind === 'subtotal' ? 'subtotal' : 'value'
          line[at] = ownFailed
            ? { v: DIV0, role, ref: { rowPath: entry.path, columnPath: slot.path, value: v } }
            : number === null
            ? { v: emptyText || null, role, ref: { rowPath: entry.path, columnPath: slot.path, value: v } }
            : { v: number, role, format: formatOf(v), ref: { rowPath: entry.path, columnPath: slot.path, value: v } }
        }
      })
    }
    cells.push(line)
  }
  // ---- chart area: labels and detail values, no grand totals
  const bodyRows = entries.filter((entry) => entry.kind !== 'total').length
  const plottedSlots = C === 0 ? slots.length : slots.filter((slot) => slot.kind !== 'total').length
  const chartArea = V > 0 && bodyRows > 0 && plottedSlots > 0 && headerRows > 0
    ? { startRow: headerRows - 1, endRow: headerRows + bodyRows - 1, startColumn: 0, endColumn: headerColumns + plottedSlots * perSlot - 1 }
    : null

  return { cells, rows: cells.length, columns, headerRows, headerColumns, messages, chartArea }
}

/** True when slot `s` is the first of a run of slots that share the same keys down to `level`. */
function groupStart(slots: readonly Slot[], s: number, level: number): boolean {
  if (s === 0) return true
  const previous = slots[s - 1]
  if (previous.kind === 'total') return true
  return JSON.stringify(previous.path.slice(0, level + 1)) !== JSON.stringify(slots[s].path.slice(0, level + 1))
}

/**
 * The filters that select the source rows behind one value cell: one "is this item"
 * filter per row and column key of the cell.
 */
export function drillFilters(def: Pick<PivotDef, 'rows' | 'columns'>, ref: CellRef): Array<{ column: string; op: 'in'; values: CellScalar[]; group?: AxisField['group'] }> {
  return [
    ...ref.rowPath.map((key, i) => ({ column: def.rows[i].column, op: 'in' as const, values: [key], group: def.rows[i].group })),
    ...ref.columnPath.map((key, i) => ({ column: def.columns[i].column, op: 'in' as const, values: [key], group: def.columns[i].group })),
  ]
}
