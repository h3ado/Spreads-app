/**
 * Model check: the error-checking rules that matter in financial models, run over
 * a whole workbook at once (Formulas/Finance > Model Check), with a severity and a
 * one-line reason per finding.
 *
 *  - circular references (as the engine reported them after the last calculation);
 *  - inconsistent formulas: the R1C1 form differs from both neighbours in its row
 *    or column run (Excel's "inconsistent formula" rule), where a formula that
 *    follows its row's pattern is not compared with the line items above and below;
 *  - totals that omit adjacent cells (Excel's "formula omits adjacent cells");
 *  - hard-coded numbers inside formulas, with a configurable allow-list;
 *  - numbers stored as text;
 *  - references to empty cells.
 *
 * The rules themselves are the error-checking ones in errors/rules.ts; this file
 * decides which cells to run them on (the formula cells of the reference graph and
 * the text constants) and runs in the formula worker through the audit engine
 * (engine.ts `modelCheck`), so a big sheet is checked without blocking the grid.
 * The pure part, `runModelCheck`, takes plain sheets and is what the tests call.
 */
import type { ICellData, Injector, Nullable, Workbook } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { type CellInfo, createChecker, hardCodedNumbers, looksNumeric, type RuleSheet } from './errors/rules'
import type { GraphCell } from './graph'
import { DEFAULT_RULES, type RuleId } from './store'

export const MODEL_RULES = ['circular', 'inconsistentFormula', 'omittedCells', 'hardCoded', 'numberAsText', 'emptyReference'] as const
export type ModelRule = typeof MODEL_RULES[number]
export type Severity = 'high' | 'medium' | 'low'

export const MODEL_RULE_INFO: Record<ModelRule, { label: string; severity: Severity }> = {
  circular: { label: 'Circular reference', severity: 'high' },
  inconsistentFormula: { label: 'Inconsistent formula', severity: 'high' },
  omittedCells: { label: 'Formula omits adjacent cells', severity: 'medium' },
  hardCoded: { label: 'Hard-coded number in formula', severity: 'medium' },
  numberAsText: { label: 'Number stored as text', severity: 'medium' },
  emptyReference: { label: 'Formula refers to empty cells', severity: 'low' },
}

export interface ModelFinding {
  rule: ModelRule
  severity: Severity
  sheetId: string
  row: number
  column: number
  /** One line: what is wrong with this cell. */
  reason: string
  formula: string | null
}

export interface ModelSheet {
  sheetId: string
  sheet: RuleSheet
  /** Formula cells, `[row, column]`. */
  formulas: Array<[number, number]>
  /** Constant cells holding text, `[row, column]` (candidates for numbers stored as text). */
  texts: Array<[number, number]>
}

export interface ModelCheckOptions {
  /** Numbers that are never "hard-coded" (0, 1, 12, 100…). */
  allow: readonly number[]
  /** Rules to run; all of them by default. */
  rules?: Partial<Record<ModelRule, boolean>>
  /** Stop after this many findings. */
  limit?: number
}

export interface ModelCheckRequest extends ModelCheckOptions {
  unitId: string
  /** Sheets to check; every sheet by default. */
  sheetIds?: string[]
  /**
   * Cells in circular references, when the caller knows them. In the app the engine reports
   * loops to the UI thread's formula data, not the worker's, so the UI passes them in;
   * on a single thread (tests) they are read from the engine when this is left out.
   */
  circular?: GraphCell[]
}

export interface ModelCheckResult {
  findings: ModelFinding[]
  formulas: number
  truncated: boolean
  ms: number
}

const DEFAULT_LIMIT = 20_000

const CHECKER_RULES: Partial<Record<ModelRule, RuleId>> = {
  inconsistentFormula: 'inconsistentFormula',
  omittedCells: 'omittedCells',
  hardCoded: 'hardCoded',
  numberAsText: 'numberAsText',
  emptyReference: 'emptyReference',
}

function reasonFor(rule: ModelRule, info: CellInfo | null, numbers?: number[]): string {
  switch (rule) {
    case 'circular': return 'Depends on its own result, directly or through other cells.'
    case 'inconsistentFormula': return 'Differs from the formulas on both sides of it, which share one pattern.'
    case 'omittedCells': return 'Its range stops short of adjacent numbers that look like part of the total.'
    case 'hardCoded': return `Number${numbers && numbers.length > 1 ? 's' : ''} ${(numbers ?? []).slice(0, 4).join(', ')} typed into the formula; inputs belong in their own cells.`
    case 'numberAsText': return `"${String(info?.value ?? '')}" is stored as text, so SUM and other formulas skip it.`
    case 'emptyReference': return 'Refers to cells that are empty.'
  }
}

/** Runs the model check over plain sheets. */
export function runModelCheck(sheets: ModelSheet[], circular: GraphCell[], options: ModelCheckOptions): { findings: ModelFinding[]; truncated: boolean } {
  const on = (rule: ModelRule) => options.rules?.[rule] !== false
  const limit = options.limit ?? DEFAULT_LIMIT
  const findings: ModelFinding[] = []
  const plain = new Set(options.allow)
  const add = (finding: Omit<ModelFinding, 'severity'>) => {
    findings.push({ ...finding, severity: MODEL_RULE_INFO[finding.rule].severity })
    return findings.length >= limit
  }

  const bySheet = new Map(sheets.map((s) => [s.sheetId, s]))
  if (on('circular')) {
    for (const cell of circular) {
      if (!bySheet.has(cell.sheetId)) continue
      const info = bySheet.get(cell.sheetId)?.sheet.cell(cell.row, cell.column) ?? null
      if (add({ rule: 'circular', sheetId: cell.sheetId, row: cell.row, column: cell.column, reason: reasonFor('circular', info), formula: info?.formula ?? null })) return { findings, truncated: true }
    }
  }

  // Only the rules the model check owns; the other error-checking rules stay with the corner triangles.
  const enabled = Object.fromEntries(Object.keys(DEFAULT_RULES).map((id) => [id, false])) as Record<RuleId, boolean>
  for (const [rule, id] of Object.entries(CHECKER_RULES) as Array<[ModelRule, RuleId]>) enabled[id] = on(rule)
  const textEnabled = { ...enabled, inconsistentFormula: false, omittedCells: false, hardCoded: false, emptyReference: false }

  for (const { sheetId, sheet, formulas, texts } of sheets) {
    const checker = createChecker(sheet, enabled, { plainNumbers: plain, runAware: true })
    for (const [row, column] of formulas) {
      for (const issue of checker.checkAll(row, column)) {
        const rule = issue.rule as ModelRule
        if (!(rule in CHECKER_RULES)) continue
        const info = sheet.cell(row, column)
        const numbers = rule === 'hardCoded' && info?.formula ? [...new Set(hardCodedNumbers(info.formula, plain))] : undefined
        if (add({ rule, sheetId, row, column, reason: reasonFor(rule, info, numbers), formula: info?.formula ?? null })) return { findings, truncated: true }
      }
    }
    if (!textEnabled.numberAsText) continue
    const textChecker = createChecker(sheet, textEnabled)
    for (const [row, column] of texts) {
      const issue = textChecker.check(row, column)
      if (issue?.rule !== 'numberAsText') continue
      if (add({ rule: 'numberAsText', sheetId, row, column, reason: reasonFor('numberAsText', sheet.cell(row, column)), formula: null })) return { findings, truncated: true }
    }
  }
  return { findings, truncated: false }
}

// ---------------------------------------------------------------------------
// Reading a workbook (in the formula worker, or the thread that calculates)
// ---------------------------------------------------------------------------

const CELL_TEXT = 1
const CELL_BOOLEAN = 3
const CELL_FORCE_TEXT = 4

type SpillValues = Record<string, Record<string, Record<number, Record<number, Nullable<ICellData>>>> | undefined>

/**
 * The sheets of a workbook as the model check reads them. Formula positions come from the
 * reference graph's entries (`formulaCells`), so every formula the engine knows is checked;
 * formula text comes from the engine's formula data, values from the sheet and its spills.
 */
export function readModelSheets(injector: Injector, unitId: string, formulaCells: GraphCell[], sheetIds?: string[]): ModelSheet[] {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  if (!workbook) return []
  const model = injector.get(FormulaDataModel)
  const spills = (model.getArrayFormulaCellData() as unknown as SpillValues)[unitId] ?? {}
  const wanted = sheetIds ? new Set(sheetIds) : null
  const formulasBySheet = new Map<string, Array<[number, number]>>()
  for (const cell of formulaCells) {
    let list = formulasBySheet.get(cell.sheetId)
    if (!list) formulasBySheet.set(cell.sheetId, (list = []))
    list.push([cell.row, cell.column])
  }

  const readerOf = (sheetId: string) => {
    const worksheet = workbook.getSheetBySheetId(sheetId)
    if (!worksheet) return null
    const spilled = spills[sheetId]
    return (row: number, column: number): CellInfo | null => {
      const raw = worksheet.getCellRaw(row, column) as Nullable<ICellData>
      const spill = raw ? null : spilled?.[row]?.[column]
      const source = raw ?? spill
      if (!source) return null
      const formula = raw ? (typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : raw.si != null ? model.getFormulaStringByCell(row, column, sheetId, unitId) ?? null : null) : null
      let value = (source.v ?? null) as CellInfo['value']
      if (value === '') value = null
      if (source.t === CELL_BOOLEAN && value !== null) value = value === 1 || value === true || value === 'TRUE'
      const text = !spill && typeof value === 'string' && (source.t === CELL_TEXT || source.t === CELL_FORCE_TEXT || source.t == null)
      if (value === null && !formula) return null
      return { value, formula, text }
    }
  }

  const sheets: ModelSheet[] = []
  const readers = new Map<string, ReturnType<typeof readerOf>>()
  for (const worksheet of workbook.getSheets()) {
    const sheetId = worksheet.getSheetId()
    if (wanted && !wanted.has(sheetId)) continue
    const read = readerOf(sheetId)
    if (!read) continue
    const texts: Array<[number, number]> = []
    worksheet.getCellMatrix().forValue((row, column, cell) => {
      if (typeof cell?.v === 'string' && !cell.f && cell.si == null && /\d/.test(cell.v) && looksNumeric(cell.v)) texts.push([row, column])
    })
    sheets.push({
      sheetId,
      formulas: (formulasBySheet.get(sheetId) ?? []).sort((a, b) => a[0] - b[0] || a[1] - b[1]),
      texts,
      sheet: {
        rowCount: worksheet.getRowCount(),
        columnCount: worksheet.getColumnCount(),
        cell: read,
        cellOn: (name, row, column) => {
          const other = workbook.getSheets().find((candidate) => candidate.getName().toLowerCase() === name.toLowerCase())
          if (!other) return undefined
          const id = other.getSheetId()
          if (!readers.has(id)) readers.set(id, readerOf(id))
          return readers.get(id)!?.(row, column) ?? null
        },
        protection: null,
        tables: [],
      },
    })
  }
  return sheets
}

/** Circular references as the engine reported them after its last calculation. */
export function circularCells(injector: Injector, unitId: string): GraphCell[] {
  try {
    return injector.get(FormulaDataModel).getCircularReferences(unitId).filter((cell) => !(cell as { broken?: boolean }).broken).map(({ sheetId, row, column }) => ({ sheetId, row, column }))
  } catch {
    return []
  }
}
