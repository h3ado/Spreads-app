/**
 * Excel's dot syntax for linked data types, as formula text.
 *
 *   =A2.Price              -> FIELDVALUE(A2,"Price")
 *   =A2.[52 week high]     -> FIELDVALUE(A2,"52 week high")
 *   ='My Sheet'!A2.Capital -> FIELDVALUE('My Sheet'!A2,"Capital")
 *   =A2:A5.Price           -> FIELDVALUE(A2:A5,"Price")   (spills, one value per cell)
 *
 * `rewriteLinkedFields` is one of the engine-only rewrites chained in
 * src/functions/rewrite.ts: the engine parses the FIELDVALUE call while the cell
 * keeps the dot form the user typed. The same scan writes Excel's own file form,
 * `_FV(A2,"Price")`, on .xlsx export, and `fromExcelFieldValues` turns that back
 * into the dot form on import.
 *
 * A dot only counts directly after a cell reference that starts a token and
 * before a field name that is not called like a function, so decimals (`1.5`),
 * dotted function names (`STDEV.S`, `FORECAST.ETS`), sheet names with dots,
 * text in quotes, structured references and array constants are left alone.
 *
 * Pure: no engine, no DOM. Part of the worker bundle through src/functions.
 */
import { type Node, parseFormula } from '../audit/formula/parse'
import { fieldReference } from './model'

const WIDE = '\\u00A1-\\uFFFF'
const SHEET = `(?:'(?:[^']|'')+'|[A-Za-z0-9_.${WIDE}]+)!`
const CELL = '\\$?([A-Za-z]{1,3})\\$?([0-9]{1,7})'
const FIELD = `(?:\\[((?:[^\\]']|'.)*)\\]|([A-Za-z_${WIDE}][A-Za-z0-9_${WIDE}]*))`
/** Reference (cell or range, optional sheet) + `.` + field. Groups: 1 reference, 2/3 first cell, 4/5 last cell, 6 bracketed field, 7 bare field. */
const DOTTED = new RegExp(`^((?:${SHEET})?${CELL}(?::(?:${SHEET})?${CELL})?)\\.${FIELD}`)
/** A character that continues a name, a number or a reference: a dotted reference cannot start after one. */
const CONTINUES = new RegExp(`[A-Za-z0-9_.$'!\\]\\\\${WIDE}]`)
/** After the field: a field followed by one of these is part of something longer (or a function call). */
const FIELD_CONTINUES = new RegExp(`[A-Za-z0-9_.(\\[!${WIDE}]`)
/** Cheap test before the scan: a digit, a dot and a field's first character. */
const MAY_HAVE_FIELD = new RegExp(`[0-9]\\.[A-Za-z_\\[${WIDE}]`)

const MAX_COLUMN = 16384

function columnNumber(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

const validCell = (letters: string | undefined, digits: string | undefined) =>
  !letters || (columnNumber(letters) <= MAX_COLUMN && Number(digits) >= 1 && Number(digits) <= 1_048_576)

/** Offset after the string that starts at `from` (a `"`). */
function skipString(text: string, from: number): number {
  for (let i = from + 1; i < text.length; i++) {
    if (text[i] !== '"') continue
    if (text[i + 1] === '"') i++
    else return i + 1
  }
  return text.length
}

/** Offset after the bracket or brace group that starts at `from`, honouring nesting and strings. */
function skipGroup(text: string, from: number, open: string, close: string): number {
  let depth = 0
  for (let i = from; i < text.length; i++) {
    const ch = text[i]
    if (ch === '"' && open === '{') {
      i = skipString(text, i) - 1
    } else if (ch === "'" && open === '[') i++ // escape inside a structured reference
    else if (ch === open) depth++
    else if (ch === close && --depth === 0) return i + 1
  }
  return text.length
}

/** Offset after a quoted sheet name starting at `from` (a `'`). */
function skipQuoted(text: string, from: number): number {
  for (let i = from + 1; i < text.length; i++) {
    if (text[i] !== "'") continue
    if (text[i + 1] === "'") i++
    else return i + 1
  }
  return text.length
}

/** The text inside `[...]` of a field, with Excel's `'` escapes removed. */
const unescapeField = (text: string) => text.replace(/'(.)/g, '$1')
const quote = (text: string) => `"${text.replace(/"/g, '""')}"`

export interface DottedField {
  /** Offsets into the formula text, `end` exclusive. */
  start: number
  end: number
  /** The reference as written (`A2`, `Sheet1!A2:A5`). */
  ref: string
  field: string
}

/** Every `reference.field` in a formula, outside strings, brackets and array constants. */
export function findDottedFields(formula: string): DottedField[] {
  const found: DottedField[] = []
  if (typeof formula !== 'string' || !MAY_HAVE_FIELD.test(formula)) return found
  let i = formula.startsWith('=') ? 1 : 0
  while (i < formula.length) {
    const ch = formula[i]
    if (ch === '"') {
      i = skipString(formula, i)
      continue
    }
    if (ch === '[') {
      i = skipGroup(formula, i, '[', ']')
      continue
    }
    if (ch === '{') {
      i = skipGroup(formula, i, '{', '}')
      continue
    }
    const atStart = i === 0 || !CONTINUES.test(formula[i - 1])
    if (atStart && /[A-Za-z$'¡-￿]/.test(ch)) {
      const match = DOTTED.exec(formula.slice(i))
      if (match && validCell(match[2], match[3]) && validCell(match[4], match[5])) {
        const end = i + match[0].length
        const next = formula[end]
        if (next === undefined || !FIELD_CONTINUES.test(next)) {
          const field = match[6] !== undefined ? unescapeField(match[6]) : match[7]
          if (field.trim()) {
            found.push({ start: i, end, ref: match[1], field })
            i = end
            continue
          }
        }
      }
      // A quoted sheet name is skipped whole: it may hold anything.
      if (ch === "'") {
        i = skipQuoted(formula, i)
        continue
      }
    }
    i++
  }
  return found
}

function replaceFields(formula: string, call: string): string {
  const fields = findDottedFields(formula)
  if (!fields.length) return formula
  let out = ''
  let at = 0
  for (const { start, end, ref, field } of fields) {
    out += `${formula.slice(at, start)}${call}(${ref},${quote(field)})`
    at = end
  }
  return out + formula.slice(at)
}

/** What the engine is given for dot syntax: `A2.Price` -> `FIELDVALUE(A2,"Price")`. Unchanged when there is none. */
export function rewriteLinkedFields(formula: string): string {
  return replaceFields(formula, 'FIELDVALUE')
}

/** Excel's stored form of dot syntax: `A2.Price` -> `_FV(A2,"Price")` (the text written to .xlsx). */
export function toExcelFieldValues(formula: string): string {
  return replaceFields(formula, '_FV')
}

const isReference = (node: Node | null): boolean =>
  !!node && (node.kind === 'ref' || (node.kind === 'binary' && node.op === ':' && node.left.kind === 'ref' && node.right.kind === 'ref'))

/**
 * Excel's stored `_FV(A2,"Price")` back to the dot form a user types (`A2.Price`,
 * `A2.[52 week high]`). A first argument that is not a plain reference becomes FIELDVALUE.
 * Formulas without `_FV(` come back unchanged.
 */
export function fromExcelFieldValues(formula: string): string {
  if (!/_FV\s*\(/i.test(formula)) return formula
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    return formula.replace(/(^|[^A-Za-z0-9_.])_FV\s*\(/gi, '$1FIELDVALUE(')
  }
  const edits: Array<{ start: number; end: number; text: string }> = []
  const visit = (node: Node | null): void => {
    if (!node) return
    if (node.kind === 'call' && node.name.toUpperCase() === '_FV') {
      const [target, field] = node.args
      if (isReference(target) && field?.kind === 'string' && node.args.length <= 3) {
        const name = field.text.slice(1, -1).replace(/""/g, '"')
        edits.push({ start: node.start, end: node.end, text: `${formula.slice(target!.start, target!.end)}.${fieldReference(name)}` })
        return
      }
      edits.push({ start: node.start, end: node.nameEnd, text: 'FIELDVALUE' })
    }
    switch (node.kind) {
      case 'call': node.args.forEach(visit); break
      case 'invoke': visit(node.callee); node.args.forEach(visit); break
      case 'unary': case 'postfix': visit(node.operand); break
      case 'binary': visit(node.left); visit(node.right); break
      case 'paren': visit(node.inner); break
    }
  }
  visit(root)
  edits.sort((a, b) => b.start - a.start)
  let out = formula
  for (const edit of edits) out = out.slice(0, edit.start) + edit.text + out.slice(edit.end)
  return out
}

/** A sequence node of Univer's formula lexer (what its reference-updating code works on). */
export type SequenceNode = string | { nodeType: number; token: string; startIndex: number; endIndex: number }

/**
 * Univer's sequence nodes for a formula with dot syntax. Univer's own lexer reads `A2.Price` as
 * one name, so inserting rows, copying, filling and the editor's reference colours would miss the
 * reference. This asks `build` (the lexer) for the formula without its fields, then puts each
 * `.Field` back as plain text right after the reference it belongs to, so whatever Univer does
 * to the reference (shift it, make it #REF!) the field stays attached. Null when the result
 * cannot be lined up (the caller then uses the lexer's own answer).
 */
export function sequenceWithFields(formula: string, build: (text: string) => SequenceNode[] | undefined): SequenceNode[] | undefined | null {
  const fields = findDottedFields(formula)
  if (!fields.length) return null
  const prefix = formula.startsWith('=') ? 1 : 0
  let stripped = ''
  let at = 0
  let removed = 0
  const cuts: Array<{ cut: number; text: string }> = []
  for (const field of fields) {
    const refEnd = field.start + field.ref.length
    stripped += formula.slice(at, refEnd)
    const text = formula.slice(refEnd, field.end)
    // Index (in the lexer's coordinates, after the "=") just past the reference, in the stripped text.
    cuts.push({ cut: refEnd - prefix - removed, text })
    removed += text.length
    at = field.end
  }
  stripped += formula.slice(at)
  const nodes = build(stripped)
  if (!nodes) return nodes
  const out: SequenceNode[] = []
  let shift = 0
  let next = 0
  for (const node of nodes) {
    if (typeof node === 'string') {
      out.push(node)
      continue
    }
    out.push({ ...node, startIndex: node.startIndex + shift, endIndex: node.endIndex + shift })
    if (next < cuts.length && node.endIndex + 1 === cuts[next].cut) {
      out.push(cuts[next].text)
      shift += cuts[next].text.length
      next++
    }
  }
  return next === cuts.length ? out : null
}
