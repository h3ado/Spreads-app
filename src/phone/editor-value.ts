/**
 * The phone layout's cell editor sheet (a full-width editor above the on-screen keyboard):
 * what it starts with for a cell, which keyboard it asks for, and what the typed text
 * becomes when Done is pressed. Pure, so it is tested without the grid.
 *
 * Typed text is read the way the grid's own editor reads it: `=…` is a formula, numbers
 * (with thousands separators, a sign, a decimal point, an exponent or a trailing %) become
 * numbers, TRUE/FALSE booleans, an apostrophe first keeps the rest as text, and an empty
 * box clears the cell.
 */

/** What the editor knows about the cell it opens on. */
export interface EditorCell {
  /** The stored value (number, string, boolean) or null for an empty cell. */
  value: unknown
  /** The formula text (with `=`), or empty/undefined. */
  formula?: string | null
}

export type EditorInputMode = 'decimal' | 'text'

export interface EditorSeed {
  text: string
  /** The keyboard to ask for: numbers for a number cell, text otherwise. */
  inputMode: EditorInputMode
  isFormula: boolean
}

export type EditorResult =
  | { kind: 'empty' }
  | { kind: 'formula'; formula: string }
  | { kind: 'number'; value: number }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'text'; value: string }

/** Excel's limit on the characters in one cell. */
export const MAX_CELL_CHARS = 32767

/** The editor's starting text and keyboard for a cell. */
export function editorSeed(cell: EditorCell): EditorSeed {
  const formula = typeof cell.formula === 'string' && cell.formula.startsWith('=') ? cell.formula : ''
  if (formula) return { text: formula, inputMode: 'text', isFormula: true }
  const value = cell.value
  if (typeof value === 'number' && Number.isFinite(value)) return { text: numberText(value), inputMode: 'decimal', isFormula: false }
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', inputMode: 'text', isFormula: false }
  if (value === null || value === undefined) return { text: '', inputMode: 'text', isFormula: false }
  const text = String(value)
  // Text that would read back as a number or formula keeps its apostrophe, so Done changes nothing.
  const result = parseEditorInput(text)
  return { text: result.kind === 'text' || text === '' ? text : `'${text}`, inputMode: 'text', isFormula: false }
}

/** A number as the editor shows it: plain digits, no grouping, up to 15 significant digits. */
export function numberText(value: number): string {
  if (Number.isInteger(value) && Math.abs(value) < 1e21) return String(value)
  return String(Number(value.toPrecision(15)))
}

/** The keyboard to ask for while typing: numbers once the text so far reads as a number. */
export function inputModeFor(text: string, seed: EditorInputMode): EditorInputMode {
  if (text === '') return seed
  return parseEditorInput(text).kind === 'number' ? 'decimal' : seed === 'decimal' && /^[-+.,\d]*$/.test(text) ? 'decimal' : 'text'
}

const NUMBER = /^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)?(?:\.\d+)?(?:e[+-]?\d+)?$/i

/** What the typed text becomes in the cell. */
export function parseEditorInput(input: string): EditorResult {
  const text = input.length > MAX_CELL_CHARS ? input.slice(0, MAX_CELL_CHARS) : input
  if (text.trim() === '') return { kind: 'empty' }
  if (text.startsWith("'")) return { kind: 'text', value: text.slice(1) }
  if (text.startsWith('=') && text.trim().length > 1) return { kind: 'formula', formula: text.trim() }
  const trimmed = text.trim()
  const upper = trimmed.toUpperCase()
  if (upper === 'TRUE' || upper === 'FALSE') return { kind: 'boolean', value: upper === 'TRUE' }
  const percent = trimmed.endsWith('%')
  const body = percent ? trimmed.slice(0, -1).trim() : trimmed
  if (body !== '' && /\d/.test(body) && NUMBER.test(body)) {
    const value = Number(body.replace(/,/g, ''))
    if (Number.isFinite(value)) return { kind: 'number', value: percent ? round15(value / 100) : value }
  }
  return { kind: 'text', value: text }
}

/** Division by 100 without binary noise (12.3% → 0.123, not 0.12300000000000001). */
function round15(value: number): number {
  return Number(value.toPrecision(15))
}

/** Univer cell data for a result (one cell): a formula, a value, or nothing (clear). */
export function cellDataFor(result: EditorResult): { f?: string | null; v?: string | number | boolean | null; t?: number; p?: null; si?: null } {
  switch (result.kind) {
    case 'empty':
      return { v: null, f: null, si: null, p: null }
    case 'formula':
      return { f: result.formula, si: null, p: null }
    case 'number':
      // Univer's CellValueType: 2 = number, 3 = boolean, 1 = string.
      return { v: result.value, t: 2, f: null, si: null, p: null }
    case 'boolean':
      return { v: result.value ? 1 : 0, t: 3, f: null, si: null, p: null }
    case 'text':
      return { v: result.value, t: 1, f: null, si: null, p: null }
  }
}
