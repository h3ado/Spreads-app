/**
 * The first step of the engine-only rewrite (src/functions/rewrite.ts): structured
 * references made into A1 references using the table layout this thread holds
 * (layout.ts). `at` is the cell whose formula is parsed (engine.ts reads it off the
 * engine); without one, `@` and table-less references use position-free fallbacks.
 * Pure: no engine, no DOM.
 */
import { contextFor, hasTables, type LayoutSnapshot, tableLayout } from './layout'
import { mayHaveStructuredReferences, rewriteStructuredReferencesDetailed, tableNamePattern } from './structured-refs'

export interface FormulaPosition {
  unitId?: string
  sheetId?: string
  row?: number
  column?: number
}

let namesPattern: RegExp | null = null
let patternFor: LayoutSnapshot | null = null

function names(): RegExp | null {
  const layout = tableLayout()
  if (patternFor !== layout) {
    patternFor = layout
    namesPattern = tableNamePattern([...new Set(layout.tables.map((table) => table.name))])
  }
  return namesPattern
}

/** Whether the text may hold a structured reference (cheap; false for nearly every formula). */
export function mayHaveTableReferences(formula: string): boolean {
  return mayHaveStructuredReferences(formula, hasTables() ? names() : null)
}

let engineTables: ((unitId: string | undefined, name: string) => boolean) | null = null

/** Tables the engine has registered by itself (Univer's own table registry), which are left to it when the layout does not list them. */
export function setEngineTableCheck(check: ((unitId: string | undefined, name: string) => boolean) | null): void {
  engineTables = check
}

/** Structured references made into A1 references for the formula at `at`. Unchanged text for anything else. */
export function rewriteTableReferences(formula: string, at?: FormulaPosition): string {
  if (typeof formula !== 'string' || !mayHaveTableReferences(formula)) return formula
  const ctx = contextFor(at?.unitId, at)
  if (engineTables) {
    const check = engineTables
    ctx.knownElsewhere = (name) => check(at?.unitId, name)
  }
  return rewriteStructuredReferencesDetailed(formula, ctx).text
}

export const positionKey = (at: FormulaPosition) => `${at.unitId ?? ''}\0${at.sheetId ?? ''}\0${at.row ?? ''}\0${at.column ?? ''}`
