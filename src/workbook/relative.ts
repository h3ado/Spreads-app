/**
 * A formula written relative to its own cell (R1C1-like), so the same formula
 * moved by an inserted row reads the same: `=A5*2` in B5 and `=A6*2` in B6 are
 * both `=R[0]C[-1]*2`. Used to compare formulas in rows that moved.
 *
 * A light scan, not a parser: string literals and quoted sheet names are kept
 * as they are, and A1 cell references elsewhere are rewritten. Absolute parts
 * (`$A$1`) stay absolute. Function names (`LOG10(`) and names are left alone.
 *
 * Pure: no engine, no DOM.
 */

const CELL = /(^|[^A-Za-z0-9_.$\]])(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})(?![A-Za-z0-9_(.])/g
const LITERAL = /"(?:[^"]|"")*"|'(?:[^']|'')*'/g

function columnNumber(letters: string): number {
  let n = 0
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.toUpperCase().charCodeAt(i) - 64)
  return n - 1
}

function rewrite(segment: string, row: number, column: number): string {
  return segment.replace(CELL, (_all, lead: string, colAbs: string, letters: string, rowAbs: string, digits: string) => {
    const c = columnNumber(letters)
    if (c > 16383) return `${lead}${colAbs}${letters}${rowAbs}${digits}`
    const r = Number(digits) - 1
    return `${lead}R${rowAbs ? r + 1 : `[${r - row}]`}C${colAbs ? c + 1 : `[${c - column}]`}`
  })
}

/** `formula` (with its `=`) as seen from the cell at `row`, `column` (zero-based). */
export function relativeFormula(formula: string, row: number, column: number): string {
  if (!/[0-9]/.test(formula)) return formula
  let out = ''
  let at = 0
  LITERAL.lastIndex = 0
  for (let match = LITERAL.exec(formula); match; match = LITERAL.exec(formula)) {
    out += rewrite(formula.slice(at, match.index), row, column) + match[0]
    at = match.index + match[0].length
  }
  return out + rewrite(formula.slice(at), row, column)
}
