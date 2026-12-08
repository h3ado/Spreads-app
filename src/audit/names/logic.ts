/**
 * Defined names, the parts that are pure: Excel's rules for what a name may
 * be, the names Create from Selection would make, and Apply Names.
 */
import { MAX_COLUMN, MAX_ROW, parseRef, quoteSheet, tokenize } from '../formula/parse'

/** Univer's marker for "the whole workbook" in a name's scope. */
export const WORKBOOK_SCOPE = 'AllDefaultWorkbook'

export interface ExistingName {
  id: string
  name: string
  /** Sheet id, or WORKBOOK_SCOPE. */
  scope: string
}

const CELL_LIKE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/
const R1C1_LIKE = /^[Rr](\d*|\[-?\d+\])?([Cc](\d*|\[-?\d+\])?)?$|^[Cc](\d*|\[-?\d+\])?$/

function columnNumber(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

/**
 * Why a name is not allowed, in words for the user; null when it is fine.
 * Excel's rules: starts with a letter, underscore or backslash; then letters, digits, periods and
 * underscores; no spaces; at most 255 characters; not something that reads as a cell reference
 * (A1, XFD1048576, R1C1, or the single letters R and C); unique within its scope, ignoring case.
 */
export function validateName(
  name: string,
  existing: ExistingName[] = [],
  scope: string = WORKBOOK_SCOPE,
  options: { selfId?: string; isFunction?: (name: string) => boolean } = {},
): string | null {
  if (!name) return 'Enter a name.'
  if (name.length > 255) return 'A name can be at most 255 characters long.'
  if (/\s/.test(name)) return 'A name cannot contain spaces. Use an underscore or a period instead.'
  if (!/^[\p{L}_\\]/u.test(name)) return 'A name must begin with a letter, an underscore or a backslash.'
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return 'A name can contain only letters, digits, periods and underscores.'
  if (/^[RrCc]$/.test(name)) return '"R" and "C" cannot be used as names: they select a row or a column.'
  const cell = CELL_LIKE.exec(name)
  if (cell && columnNumber(cell[1]) <= MAX_COLUMN + 1 && Number(cell[2]) >= 1 && Number(cell[2]) <= MAX_ROW + 1) return 'A name cannot look like a cell reference, such as A1 or Z$100.'
  if (R1C1_LIKE.test(name)) return 'A name cannot look like a cell reference, such as R1C1.'
  if (/^(true|false)$/i.test(name)) return 'TRUE and FALSE cannot be used as names.'
  if (options.isFunction?.(name)) return `"${name}" is the name of a function and cannot be used as a name.`
  const lower = name.toLowerCase()
  if (existing.some((other) => other.id !== options.selfId && other.scope === scope && other.name.toLowerCase() === lower)) {
    return scope === WORKBOOK_SCOPE ? 'That name already exists in this workbook.' : 'That name already exists on this sheet.'
  }
  return null
}

/** A label turned into a valid name the way Excel does it: spaces become underscores, other invalid characters go. */
export function nameFromLabel(label: string): string | null {
  let name = label.trim().replace(/\s+/g, '_').replace(/[^\p{L}\p{N}_.\\?]/gu, '_')
  if (!name || /^_+$/.test(name)) return null
  if (!/^[\p{L}_\\]/u.test(name)) name = `_${name}`
  // `Q1` or `R` as a label would read as a cell reference; Excel appends an underscore.
  if (validateName(name) !== null) name = `${name}_`
  return validateName(name) === null ? name.slice(0, 255) : null
}

export interface Rect {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface CreateOptions {
  top?: boolean
  left?: boolean
  bottom?: boolean
  right?: boolean
}

/** Where Excel would look for labels in a selection: text along an edge with something else beside it. */
export function guessLabelEdges(read: (row: number, column: number) => unknown, selection: Rect): CreateOptions {
  const isText = (value: unknown) => typeof value === 'string' && value.trim() !== '' && Number.isNaN(Number(value))
  const multiRow = selection.endRow > selection.startRow
  const multiColumn = selection.endColumn > selection.startColumn
  const rowIsText = (row: number) => {
    for (let c = selection.startColumn + (multiColumn ? 1 : 0); c <= selection.endColumn; c++) if (!isText(read(row, c))) return false
    return true
  }
  const columnIsText = (column: number) => {
    for (let r = selection.startRow + (multiRow ? 1 : 0); r <= selection.endRow; r++) if (!isText(read(r, column))) return false
    return true
  }
  return {
    top: multiRow && rowIsText(selection.startRow),
    left: multiColumn && columnIsText(selection.startColumn),
  }
}

/**
 * Create from Selection: one name per label, referring to the cells the label heads.
 * Labels in the top (bottom) row name the rest of their column; labels in the left (right)
 * column name the rest of their row. Label rows and columns are never part of a named range.
 */
export function namesFromSelection(
  read: (row: number, column: number) => unknown,
  selection: Rect,
  options: CreateOptions,
): Array<{ name: string; range: Rect }> {
  const bodyTop = selection.startRow + (options.top ? 1 : 0)
  const bodyBottom = selection.endRow - (options.bottom ? 1 : 0)
  const bodyLeft = selection.startColumn + (options.left ? 1 : 0)
  const bodyRight = selection.endColumn - (options.right ? 1 : 0)
  if (bodyTop > bodyBottom || bodyLeft > bodyRight) return []
  const out: Array<{ name: string; range: Rect }> = []
  const seen = new Set<string>()
  const add = (label: unknown, range: Rect) => {
    if (label === null || label === undefined || label === '') return
    const name = nameFromLabel(String(label))
    if (!name || seen.has(name.toLowerCase())) return
    seen.add(name.toLowerCase())
    out.push({ name, range })
  }
  const columnLabels = (row: number) => {
    for (let c = bodyLeft; c <= bodyRight; c++) add(read(row, c), { startRow: bodyTop, endRow: bodyBottom, startColumn: c, endColumn: c })
  }
  const rowLabels = (column: number) => {
    for (let r = bodyTop; r <= bodyBottom; r++) add(read(r, column), { startRow: r, endRow: r, startColumn: bodyLeft, endColumn: bodyRight })
  }
  if (options.top) columnLabels(selection.startRow)
  if (options.left) rowLabels(selection.startColumn)
  if (options.bottom) columnLabels(selection.endRow)
  if (options.right) rowLabels(selection.endColumn)
  // The corner label, where a label row meets a label column, names the whole body.
  if (options.top && options.left) add(read(selection.startRow, selection.startColumn), { startRow: bodyTop, endRow: bodyBottom, startColumn: bodyLeft, endColumn: bodyRight })
  return out
}

/** `Sheet1!$B$2:$B$9`, the form a name's "refers to" takes. */
export function absoluteRef(sheetName: string, range: Rect): string {
  const column = (index: number) => {
    let n = index + 1
    let text = ''
    while (n > 0) {
      text = String.fromCharCode(65 + ((n - 1) % 26)) + text
      n = Math.floor((n - 1) / 26)
    }
    return text
  }
  const a = `$${column(range.startColumn)}$${range.startRow + 1}`
  const b = `$${column(range.endColumn)}$${range.endRow + 1}`
  return `${quoteSheet(sheetName)}!${a === b ? a : `${a}:${b}`}`
}

export interface NamedRange {
  name: string
  /** The sheet the name's range is on. */
  sheet: string
  range: Rect
}

/** The range a "refers to" text points at, when it is one plain reference; null for formulas and constants. */
export function rangeOfRefersTo(refersTo: string): { sheet?: string; range: Rect } | null {
  const text = refersTo.trim().replace(/^=/, '')
  const tokens = tokenize(text)
  if (tokens.length !== 1 || tokens[0].kind !== 'ref') return null
  const ref = parseRef(tokens[0].text)
  if (!ref) return null
  return { sheet: ref.sheet, range: { startRow: ref.startRow, endRow: ref.endRow, startColumn: ref.startColumn, endColumn: ref.endColumn } }
}

/**
 * Apply Names: every reference in the formula that covers exactly the cells of one of the names
 * is replaced by that name. `$` signs are ignored (Excel's default "Ignore Relative/Absolute").
 * `sheet` is the sheet the formula is on, for references without a sheet prefix.
 */
export function applyNames(formula: string, names: NamedRange[], sheet: string): { formula: string; replaced: number } {
  let out = ''
  let at = 0
  let replaced = 0
  const tokens = tokenize(formula)
  tokens.forEach((token, index) => {
    out += formula.slice(at, token.start)
    at = token.end
    const ref = token.kind === 'ref' ? parseRef(token.text) : null
    // `A1:` as the first half of a range built with a function, and spill references, are left alone.
    const next = tokens[index + 1]
    const previous = tokens[index - 1]
    const partOfRange = (next?.kind === 'op' && (next.text === ':' || next.text === '#')) || (previous?.kind === 'op' && previous.text === ':')
    const match = ref && !partOfRange && names.find((candidate) =>
      candidate.sheet.toLowerCase() === (ref.sheet ?? sheet).toLowerCase()
      && candidate.range.startRow === ref.startRow && candidate.range.endRow === ref.endRow
      && candidate.range.startColumn === ref.startColumn && candidate.range.endColumn === ref.endColumn)
    if (match) {
      out += match.name
      replaced++
    } else out += token.text
  })
  out += formula.slice(at)
  return { formula: out, replaced }
}
