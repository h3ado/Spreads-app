/**
 * Moving the references inside a formula through row/column inserts and removals, the way
 * Excel adjusts them (src/util/ref-shift.ts does one reference; this finds them in formula
 * text). Used by the three-way merge to bring a formula written on one side into the merged
 * workbook's coordinates, where the other side's inserted or deleted rows also apply. Pure.
 *
 * A light scan, not a parser (like src/workbook/relative.ts): string literals are kept, and
 * A1 cell and range references, with or without a sheet (`Sheet2!B3`, `'My sheet'!A1:B4`),
 * are shifted. Whole-row/column references (`A:A`, `3:3`), names and structured references
 * are left as they are.
 */
import { type InsertRemove, type RefTextContext, shiftRefTextOne } from '../util/ref-shift'

const CELL = String.raw`\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}`
const SHEET = String.raw`(?:'(?:[^']|'')+'|[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*)!`
const TOKEN = new RegExp(String.raw`"(?:[^"]|"")*"|(${SHEET})?(${CELL}(?::${CELL})?)`, 'g')

/**
 * `formula` (with its `=`) after each change in turn. `renameSheet` gives a sheet's new name
 * for a reference to it by its old one (a sheet renamed on the other side), or null.
 */
export function shiftFormula(formula: string, changes: readonly InsertRemove[], context: RefTextContext, renameSheet?: (name: string) => string | null): string {
  if ((!changes.length && !renameSheet) || !/[0-9]/.test(formula)) return formula
  TOKEN.lastIndex = 0
  return formula.replace(TOKEN, (match: string, sheet: string | undefined, ref: string | undefined, offset: number) => {
    if (!ref) return match // a string literal
    const before = offset > 0 ? formula[offset - 1] : ''
    const after = formula[offset + match.length] ?? ''
    // Part of a longer name or a function call (LOG10(, A1B), or a range end handled by the match.
    if (/[A-Za-z0-9_.$\]]/.test(before) || /[A-Za-z0-9_(.!]/.test(after)) return match
    let text = match
    for (const change of changes) text = shiftRefTextOne(text, change, context)
    if (sheet && renameSheet && text.startsWith(sheet)) {
      const name = sheet.slice(0, -1)
      const plain = name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name
      const renamed = renameSheet(plain)
      if (renamed !== null && renamed !== plain) text = `${quoteSheet(renamed)}!${text.slice(sheet.length)}`
    }
    return text
  })
}

/** A sheet name as written before `!` in a formula. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*$/.test(name) && !/^[A-Za-z]{1,3}[0-9]+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/**
 * The inserts and removals that take indices of one side to the merged sequence. `entries`
 * is the merged sequence including the entries dropped from it: for each, whether the side
 * has it and whether the merged result keeps it. Consecutive changes of one kind are joined.
 */
export function axisChanges(entries: ReadonlyArray<{ inSide: boolean; inMerged: boolean }>, axis: 'row' | 'column', sheetId: string): InsertRemove[] {
  const out: InsertRemove[] = []
  let position = 0
  const push = (kind: 'insert' | 'remove') => {
    const last = out[out.length - 1]
    if (last && last.kind === kind && (kind === 'remove' ? last.at === position : last.at + last.count === position)) last.count++
    else out.push({ kind, axis, sheetId, at: position, count: 1 })
  }
  for (const entry of entries) {
    if (entry.inSide && entry.inMerged) position++
    else if (entry.inSide) push('remove')
    else if (entry.inMerged) {
      push('insert')
      position++
    }
  }
  return out
}
