/**
 * "Audit this model": the read-only checks Claude calls (audit_* tools). Each runs one
 * of the app's own checkers over the whole workbook and returns findings in one shape:
 *
 *  - audit_model_check: the finance model check (src/audit/model-check.ts) — circularity,
 *    inconsistent formulas in rows/columns, omitted cells, hard-coded numbers, numbers as
 *    text, empty references — plus the model integrity checks (src/finance/integrity):
 *    forecast hard-codes, mixed units, sign conventions, totals and balance checks that
 *    don't tie, circularity without a breaker, period mix-ups in totals;
 *  - audit_error_checks: the error-checking rules the model check leaves to the corner
 *    triangles (error values, two-digit years, inconsistent calculated columns);
 *  - audit_lint: the formula linter (src/lint/engine.ts) per formula cell with its
 *    neighbours, batched and capped;
 *  - audit_tests: failing spreadsheet tests (src/checks);
 *  - audit_inputs: typed numbers inside a row or column of formulas, and labelled input
 *    numbers no formula reads.
 *
 * Results sent to Claude are capped (counts stay complete); the runner keeps the full
 * list (up to the checkers' own caps) for the report's counts and the cell links.
 * Nothing here writes to the workbook.
 */
import { cellAddress, quoteSheet } from '../a1'
import { checksApi } from '../../checks/current'
import type { GraphCell } from '../../audit/graph'
import { MODEL_RULE_INFO, readModelSheets } from '../../audit/model-check'
import { createChecker, RULE_LABELS } from '../../audit/errors/rules'
import { DEFAULT_RULES, type RuleId } from '../../audit/store'
import { toRelativeForm } from '../../audit/formula/parse'
import { lintContextFor } from '../../lint/context'
import { lintFormula } from '../../lint/engine'
import { LINT_RULE_INFO, type LintRuleId } from '../../lint/rules'
import { tableLayout } from '../../tables/layout'
import { checkIntegrity } from '../../finance/integrity/check'
import { integrityStatus } from '../../finance/integrity/status'
import { emptyIntegritySettings, INTEGRITY_RULE_INFO, type IntegritySeverity } from '../../finance/integrity/types'
import { formulasOn, injectorOf, precedentEdges, runModelCheck } from '../tools/engine'
import { rowLabel } from '../tools/model'
import type { ToolContext } from '../tools/read'
import { activeWorkbook, readCell, spillsOf, usedRange } from '../tools/workbook'
import type { LinkTarget } from './links'

export type AuditSource = 'model_check' | 'error_checks' | 'lint' | 'tests' | 'inputs'
export type AuditSeverity = 'high' | 'medium' | 'low'

export const AUDIT_TOOL_SOURCES: Record<string, AuditSource> = {
  audit_model_check: 'model_check',
  audit_error_checks: 'error_checks',
  audit_lint: 'lint',
  audit_tests: 'tests',
  audit_inputs: 'inputs',
}

export interface AuditFinding {
  source: AuditSource
  rule: string
  label: string
  severity: AuditSeverity
  /** `Sheet!A1` (or a range for a test). */
  cell: string
  sheetName: string
  target: LinkTarget
  reason: string
  formula?: string
  /** The formula the cell's pattern implies (a typed number among formulas). */
  suggested?: string
}

export interface AuditToolOutput {
  /** What Claude reads (capped). */
  result: Record<string, unknown>
  /** Every finding found (up to the checker's cap), for the report and links. */
  findings: AuditFinding[]
}

/** Findings listed per tool result; counts are always complete. */
export const MAX_LISTED = 40
/** Formula cells the linter looks at in one audit. */
export const MAX_LINT_CELLS = 2_000
/** Findings kept per tool. */
const MAX_KEPT = 500
/** Cells looked at while expanding the ranges formulas read (unused inputs). */
const MAX_VISITS = 300_000
const MAX_FORMULA = 200

const LINT_SEVERITY: Record<LintRuleId, AuditSeverity> = {
  'ref-error': 'high',
  'sum-includes-total': 'high',
  'range-short': 'high',
  'unknown-function': 'high',
  unclosed: 'medium',
  'mixed-anchor': 'medium',
  'hardcoded-number': 'medium',
  'approx-lookup': 'medium',
  'empty-ref': 'low',
  'forecast-break': 'medium',
  'unit-mix': 'medium',
  'double-negative': 'medium',
}

const ERROR_RULES: Partial<Record<RuleId, AuditSeverity>> = { errorValue: 'high', inconsistentColumn: 'high', twoDigitYear: 'low' }

const clip = (text: string, max = MAX_FORMULA) => (text.length > max ? `${text.slice(0, max)}…` : text)
const key = (sheetId: string, row: number, column: number) => `${sheetId}!${row},${column}`

/** Counts and the capped list, as Claude reads them. */
export function summarise(source: AuditSource, findings: AuditFinding[], extra: Record<string, unknown> = {}): Record<string, unknown> {
  const bySeverity = { high: 0, medium: 0, low: 0 }
  const byRule = new Map<string, { rule: string; label: string; severity: AuditSeverity; count: number }>()
  for (const f of findings) {
    bySeverity[f.severity]++
    const entry = byRule.get(f.rule) ?? { rule: f.rule, label: f.label, severity: f.severity, count: 0 }
    entry.count++
    byRule.set(f.rule, entry)
  }
  const order: Record<AuditSeverity, number> = { high: 0, medium: 1, low: 2 }
  const listed = [...findings].sort((a, b) => order[a.severity] - order[b.severity]).slice(0, MAX_LISTED)
  return {
    source,
    total: findings.length,
    by_severity: bySeverity,
    by_rule: [...byRule.values()].sort((a, b) => order[a.severity] - order[b.severity] || b.count - a.count),
    findings: listed.map((f) => ({ cell: f.cell, rule: f.rule, severity: f.severity, reason: f.reason, ...(f.formula ? { formula: f.formula } : {}), ...(f.suggested ? { pattern_formula: f.suggested } : {}) })),
    ...(findings.length > listed.length ? { more: findings.length - listed.length, note: `Only the first ${MAX_LISTED} are listed (highest severity first); counts are complete.` } : {}),
    ...extra,
  }
}

interface Book {
  unitId: string
  sheets: ReturnType<ReturnType<typeof activeWorkbook>['getSheets']>
  nameOf(sheetId: string): string
  finding(source: AuditSource, rule: string, label: string, severity: AuditSeverity, cell: GraphCell, reason: string, formula?: string | null): AuditFinding
}

function book(ctx: ToolContext): Book {
  const workbook = activeWorkbook(ctx.univerAPI)
  const sheets = workbook.getSheets()
  const names = new Map(sheets.map((s) => [s.getSheetId(), s.getSheetName()]))
  const nameOf = (sheetId: string) => names.get(sheetId) ?? sheetId
  return {
    unitId: workbook.getId(),
    sheets,
    nameOf,
    finding: (source, rule, label, severity, cell, reason, formula) => ({
      source, rule, label, severity, reason,
      cell: `${quoteSheet(nameOf(cell.sheetId))}!${cellAddress(cell.row, cell.column)}`,
      sheetName: nameOf(cell.sheetId),
      target: { sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column },
      ...(formula ? { formula: clip(formula) } : {}),
    }),
  }
}

async function allFormulas(ctx: ToolContext, b: Book): Promise<GraphCell[]> {
  const out: GraphCell[] = []
  for (const sheet of b.sheets) {
    const model = sheet.getSheet()
    out.push(...await formulasOn(ctx, sheet.getSheetId(), model.getRowCount(), model.getColumnCount()))
  }
  return out
}

// ------------------------------------------------------------------ the tools

const INTEGRITY_SEVERITY: Record<IntegritySeverity, AuditSeverity> = { error: 'high', warning: 'medium', info: 'low' }

export async function auditModelCheck(ctx: ToolContext): Promise<AuditToolOutput> {
  const b = book(ctx)
  const { findings: raw, truncated } = await runModelCheck(ctx)
  const findings = raw.slice(0, MAX_KEPT).map((f) => b.finding('model_check', f.rule, MODEL_RULE_INFO[f.rule].label, f.severity, f, f.reason, f.formula))
  // The integrity checks, with this workbook's settings (rules off, severities, ignored cells).
  let integrity: Record<string, unknown> = {}
  try {
    const settings = integrityStatus()?.settings(b.unitId) ?? emptyIntegritySettings()
    const result = await checkIntegrity(injectorOf(ctx), ctx.univerAPI, b.unitId, settings, { includeIgnored: false })
    const sheets = new Map(b.sheets.map((s) => [s.getSheetId(), s]))
    for (const f of result.findings.slice(0, MAX_KEPT)) {
      const sheet = sheets.get(f.sheetId)
      const formula = sheet ? readCell(sheet, f.row, f.column).formula : null
      findings.push(b.finding('model_check', f.rule, INTEGRITY_RULE_INFO[f.rule].label, INTEGRITY_SEVERITY[f.severity], f, `${f.message}${f.fix ? ` Suggested fix: ${f.fix.label}.` : ''}`, formula))
    }
    integrity = { integrity: { total: result.findings.length, counts: result.counts, ignored_by_user: result.ignored, formulas_checked: result.formulas, ...(result.truncated ? { truncated: true } : {}) } }
  } catch (error) {
    integrity = { integrity: { error: error instanceof Error ? error.message : String(error) } }
  }
  return { findings, result: summarise('model_check', findings, { ...(truncated ? { truncated: true } : {}), ...integrity }) }
}

export async function auditErrorChecks(ctx: ToolContext): Promise<AuditToolOutput> {
  const b = book(ctx)
  const injector = injectorOf(ctx)
  const formulas = await allFormulas(ctx, b)
  const enabled = Object.fromEntries(Object.keys(DEFAULT_RULES).map((id) => [id, id in ERROR_RULES])) as Record<RuleId, boolean>
  const findings: AuditFinding[] = []
  const tables = tableLayout().tables.filter((t) => t.unitId === b.unitId)
  for (const model of readModelSheets(injector, b.unitId, formulas)) {
    const sheet = {
      ...model.sheet,
      tables: tables.filter((t) => t.sheetId === model.sheetId).map((t) => ({ ...t.range, header: t.hasHeader })),
    }
    const checker = createChecker(sheet, enabled)
    const cells: Array<[number, number]> = [...model.formulas]
    // Text cells for the two-digit-year rule (a capped scan), and table cells for calculated columns.
    const fSheet = b.sheets.find((s) => s.getSheetId() === model.sheetId)
    let scanned = 0
    fSheet?.getSheet().getCellMatrix().forValue((row, column, cell) => {
      if (++scanned > 50_000) return false
      if (typeof cell?.v === 'string' && !cell.f && cell.si == null && /\d/.test(cell.v)) cells.push([row, column])
    })
    for (const [row, column] of cells) {
      const issue = checker.check(row, column)
      const severity = issue ? ERROR_RULES[issue.rule] : undefined
      if (!issue || !severity) continue
      const info = sheet.cell(row, column)
      findings.push(b.finding('error_checks', issue.rule, RULE_LABELS[issue.rule], severity, { sheetId: model.sheetId, row, column }, `${issue.title}: ${issue.detail}`, info?.formula))
      if (findings.length >= MAX_KEPT) break
    }
    if (findings.length >= MAX_KEPT) break
  }
  return { findings, result: summarise('error_checks', findings) }
}

export async function auditLint(ctx: ToolContext): Promise<AuditToolOutput> {
  const b = book(ctx)
  const injector = injectorOf(ctx)
  const formulas = await allFormulas(ctx, b)
  const checked = formulas.slice(0, MAX_LINT_CELLS)
  const findings: AuditFinding[] = []
  const sheets = new Map(b.sheets.map((s) => [s.getSheetId(), s]))
  for (const cell of checked) {
    const sheet = sheets.get(cell.sheetId)
    const formula = sheet ? readCell(sheet, cell.row, cell.column).formula : null
    if (!formula) continue
    const context = lintContextFor(injector, { unitId: b.unitId, ...cell })
    if (!context) continue
    // Stored formulas are complete: the "still typing" rule does not apply.
    for (const problem of lintFormula(formula, context, { unclosed: false })) {
      findings.push(b.finding('lint', problem.rule, LINT_RULE_INFO[problem.rule].label, LINT_SEVERITY[problem.rule], cell, problem.message, formula))
      if (findings.length >= MAX_KEPT) break
    }
    if (findings.length >= MAX_KEPT) break
  }
  return {
    findings,
    result: summarise('lint', findings, {
      formula_cells: formulas.length,
      checked: checked.length,
      ...(formulas.length > checked.length ? { not_checked: formulas.length - checked.length } : {}),
    }),
  }
}

export async function auditTests(ctx: ToolContext): Promise<AuditToolOutput> {
  const b = book(ctx)
  const checks = checksApi()
  if (!checks) return { findings: [], result: { source: 'tests', total: 0, available: false, note: 'Spreadsheet tests are not available here.' } }
  const summary = (await checks.runAll()) ?? checks.results()
  const findings: AuditFinding[] = []
  for (const result of summary.results) {
    if (result.status !== 'fail' && result.status !== 'invalid') continue
    const first = result.cells[0]
    if (!first) continue
    const severity: AuditSeverity = result.status === 'invalid' ? 'medium' : result.severity === 'error' ? 'high' : 'medium'
    const finding = b.finding('tests', result.kind, `Test: ${result.name}`, severity, first, `${result.status === 'invalid' ? 'Cannot run' : 'Fails'}: ${result.detail}${result.failed > 1 ? ` (${result.failed} cells)` : ''}`)
    findings.push(finding)
  }
  return { findings, result: summarise('tests', findings, { passed: summary.passed, failed: summary.failed, tests: summary.results.length }) }
}

export async function auditInputs(ctx: ToolContext): Promise<AuditToolOutput> {
  const b = book(ctx)
  const formulas = await allFormulas(ctx, b)
  const formulaKeys = new Set(formulas.map((f) => key(f.sheetId, f.row, f.column)))
  const findings: AuditFinding[] = []
  const sheets = new Map(b.sheets.map((s) => [s.getSheetId(), s]))

  // Hard-coded inputs: a typed number between two formulas that share one pattern (row or column).
  const relative = new Map<string, string | null>()
  const formOf = (sheetId: string, row: number, column: number): string | null => {
    const k = key(sheetId, row, column)
    if (!formulaKeys.has(k)) return null
    if (!relative.has(k)) {
      const formula = readCell(sheets.get(sheetId)!, row, column).formula
      relative.set(k, formula ? toRelativeForm(formula, row, column) : null)
    }
    return relative.get(k) ?? null
  }
  const sheetsWithFormulas = new Set(formulas.map((f) => f.sheetId))
  let scanned = 0
  for (const sheet of b.sheets) {
    const sheetId = sheet.getSheetId()
    if (!sheetsWithFormulas.has(sheetId)) continue
    sheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
      if (++scanned > 200_000 || findings.length >= MAX_KEPT) return false
      if (typeof cell?.v !== 'number' || cell.f || cell.si != null) return
      const across = [formOf(sheetId, row, column - 1), formOf(sheetId, row, column + 1)]
      const down = [formOf(sheetId, row - 1, column), formOf(sheetId, row + 1, column)]
      const run = (pair: Array<string | null>) => pair[0] !== null && pair[0] === pair[1]
      if (!run(across) && !run(down)) return
      const finding = b.finding('inputs', 'hardcodedInput', 'Typed number among formulas', 'high', { sheetId, row, column },
        `${cell.v} is typed in, but the cells ${run(across) ? 'to its left and right' : 'above and below'} calculate it with one formula; it will not update.`)
      // The neighbour's formula moved here: what the pattern implies (shown to Claude, never applied by itself).
      const from = run(across) ? { row, column: column - 1, dx: 1, dy: 0 } : { row: row - 1, column, dx: 0, dy: 1 }
      const neighbour = readCell(sheets.get(sheetId)!, from.row, from.column).formula
      try {
        if (neighbour) finding.suggested = clip(ctx.univerAPI.getFormula().moveFormulaRefOffset(neighbour, from.dx, from.dy))
      } catch {
        // No suggestion; the finding stands.
      }
      findings.push(finding)
    })
  }

  // Unused inputs: labelled numbers on a model sheet that no formula reads.
  const { edges, truncated } = await precedentEdges(ctx, formulas)
  const read = new Set<string>()
  let visits = 0
  let capped = truncated
  for (const { from } of edges) {
    const sheet = sheets.get(from.sheetId)
    const bounds = sheet ? usedRange(ctx.univerAPI, sheet) : null
    if (!bounds) continue
    const endRow = Math.min(from.endRow, bounds.endRow)
    const endColumn = Math.min(from.endColumn, bounds.endColumn)
    for (let row = from.startRow; row <= endRow && !capped; row++) {
      for (let column = from.startColumn; column <= endColumn; column++) {
        if (++visits > MAX_VISITS) {
          capped = true
          break
        }
        read.add(key(from.sheetId, row, column))
      }
    }
  }
  let unused = 0
  if (!capped) {
    const hardcoded = new Set(findings.map((f) => key(f.target.sheetId, f.target.startRow, f.target.startColumn)))
    for (const sheet of b.sheets) {
      const sheetId = sheet.getSheetId()
      if (!sheetsWithFormulas.has(sheetId)) continue
      const spills = spillsOf(ctx.univerAPI, sheet)
      sheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
        if (findings.length >= MAX_KEPT) return false
        if (typeof cell?.v !== 'number' || cell.f || cell.si != null) return
        const k = key(sheetId, row, column)
        if (read.has(k) || hardcoded.has(k)) return
        const label = rowLabel(sheet, row, column)
        if (!label) return
        // A block of data (numbers beside it in the row) is not an input.
        const left = readCell(sheet, row, column - 1, spills).value
        if (typeof left === 'number') return
        unused++
        findings.push(b.finding('inputs', 'unusedInput', 'Input no formula reads', 'low', { sheetId, row, column },
          `"${label}" = ${cell.v} is not used by any formula; it may be left over, or a formula may point at the wrong cell.`))
      })
    }
  }
  return {
    findings,
    result: summarise('inputs', findings, {
      ...(capped ? { note: 'The workbook is large: unused inputs were not checked.' } : { unused_inputs: unused }),
    }),
  }
}

export const AUDIT_TOOLS: Record<string, (ctx: ToolContext) => Promise<AuditToolOutput>> = {
  audit_model_check: auditModelCheck,
  audit_error_checks: auditErrorChecks,
  audit_lint: auditLint,
  audit_tests: auditTests,
  audit_inputs: auditInputs,
}

/** Counts by severity over the findings of every tool run, without counting a cell twice for one rule. */
export function severityCounts(findings: readonly AuditFinding[]): Record<AuditSeverity, number> {
  const seen = new Set<string>()
  const counts = { high: 0, medium: 0, low: 0 }
  for (const f of findings) {
    const id = `${f.source}|${f.rule}|${f.cell}`
    if (seen.has(id)) continue
    seen.add(id)
    counts[f.severity]++
  }
  return counts
}
