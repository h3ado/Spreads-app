/**
 * Scenario Manager, the pure part: validating and combining scenarios, and
 * laying out the Scenario Summary report. Evaluating result cells and writing
 * to the workbook are the controller's job.
 */
import type { CellValue } from './refs'
import type { Scenario, ScenarioCell } from './state'

/** Excel's limit on changing cells per scenario. */
export const MAX_CHANGING_CELLS = 32

export interface ScenarioDraft {
  name: string
  comment: string
  cells: ScenarioCell[]
}

/** The message to show instead of saving a scenario, or null when it is fine. `editingId` is the scenario being replaced. */
export function scenarioProblem(draft: ScenarioDraft, existing: Scenario[], editingId?: string): string | null {
  const name = draft.name.trim()
  if (!name) return 'Enter a name for the scenario.'
  if (existing.some((scenario) => scenario.id !== editingId && scenario.name.toLowerCase() === name.toLowerCase())) {
    return `A scenario named "${name}" already exists on this sheet. Choose another name.`
  }
  if (!draft.cells.length) return 'Enter at least one changing cell.'
  if (draft.cells.length > MAX_CHANGING_CELLS) return `A scenario can have at most ${MAX_CHANGING_CELLS} changing cells.`
  return null
}

/** A name not yet in `taken`: the name itself, or the name with the source and a number appended. */
function uniqueName(name: string, source: string, taken: Set<string>): string {
  if (!taken.has(name.toLowerCase())) return name
  for (let n = 1; ; n++) {
    const candidate = n === 1 ? `${name} (${source})` : `${name} (${source} ${n})`
    if (!taken.has(candidate.toLowerCase())) return candidate
  }
}

/**
 * Scenarios of another sheet added to this sheet's list. Cell positions carry over as they are
 * (Excel does the same: merging assumes the sheets share a layout); clashing names get the
 * source sheet's name appended.
 */
export function mergeScenarios(target: Scenario[], source: Scenario[], sourceName: string, newId: () => string, now: number): Scenario[] {
  const taken = new Set(target.map((scenario) => scenario.name.toLowerCase()))
  const merged = [...target]
  for (const scenario of source) {
    const name = uniqueName(scenario.name, sourceName, taken)
    taken.add(name.toLowerCase())
    merged.push({ ...scenario, id: newId(), name, cells: scenario.cells.map((cell) => ({ ...cell })), modifiedAt: now })
  }
  return merged
}

/** Every changing cell used by any of the scenarios, in order of first use. */
export function changingCells(scenarios: Scenario[]): Array<{ row: number; column: number }> {
  const seen = new Set<string>()
  const cells: Array<{ row: number; column: number }> = []
  for (const scenario of scenarios) {
    for (const { row, column } of scenario.cells) {
      const key = `${row},${column}`
      if (seen.has(key)) continue
      seen.add(key)
      cells.push({ row, column })
    }
  }
  return cells
}

/** The value a scenario gives a cell; `undefined` when the scenario leaves that cell alone. */
export function scenarioValue(scenario: Scenario, row: number, column: number): CellValue | undefined {
  return scenario.cells.find((cell) => cell.row === row && cell.column === column)?.value
}

// ---------------------------------------------------------------------------
// Summary report
// ---------------------------------------------------------------------------

export type SummaryStyle = 'title' | 'heading' | 'section' | 'label' | 'changed' | 'note'

export interface SummaryCell {
  row: number
  column: number
  value: CellValue
  style?: SummaryStyle
  /** Number format to carry over from the model cell the value came from. */
  format?: string | null
}

export interface SummaryInput {
  scenarios: Scenario[]
  /** One per changing cell (see `changingCells`): how to label it, its value now and its number format. */
  changing: Array<{ row: number; column: number; label: string; current: CellValue; format?: string | null }>
  /** One per result cell: `values[i]` is its value under `scenarios[i]`. */
  results: Array<{ label: string; current: CellValue; values: CellValue[]; format?: string | null }>
}

/**
 * Excel's "Scenario summary" layout: changing cells down the side with their current values
 * and one column per scenario, then the result cells under each scenario.
 */
export function buildSummary({ scenarios, changing, results }: SummaryInput): SummaryCell[] {
  const cells: SummaryCell[] = []
  const put = (row: number, column: number, value: CellValue, style?: SummaryStyle, format?: string | null) => {
    cells.push({ row, column, value, ...(style ? { style } : {}), ...(format ? { format } : {}) })
  }
  // Column B holds section names, C the cell labels, D the current values, E onwards one scenario each.
  put(1, 1, 'Scenario Summary', 'title')
  put(2, 3, 'Current Values:', 'heading')
  scenarios.forEach((scenario, i) => put(2, 4 + i, scenario.name, 'heading'))
  let row = 3
  if (scenarios.some((scenario) => scenario.comment)) {
    scenarios.forEach((scenario, i) => { if (scenario.comment) put(row, 4 + i, scenario.comment, 'note') })
    row++
  }
  put(row++, 1, 'Changing Cells:', 'section')
  for (const cell of changing) {
    put(row, 2, cell.label, 'label')
    put(row, 3, cell.current, undefined, cell.format)
    scenarios.forEach((scenario, i) => {
      const value = scenarioValue(scenario, cell.row, cell.column)
      // A scenario that does not change this cell shows what the cell holds now.
      put(row, 4 + i, value === undefined ? cell.current : value, value === undefined ? undefined : 'changed', cell.format)
    })
    row++
  }
  if (results.length) {
    put(row++, 1, 'Result Cells:', 'section')
    for (const result of results) {
      put(row, 2, result.label, 'label')
      put(row, 3, result.current, undefined, result.format)
      scenarios.forEach((_, i) => put(row, 4 + i, result.values[i] ?? null, undefined, result.format))
      row++
    }
  }
  put(row++, 1, 'Notes:  Current Values column represents values of changing cells at', 'note')
  put(row++, 1, 'time Scenario Summary Report was created.  Changing cells for each', 'note')
  put(row, 1, 'scenario are highlighted in gray.', 'note')
  return cells
}

/**
 * The flat alternative (what Excel offers as "Scenario PivotTable report"): one row per
 * scenario and result cell, ready for a pivot table or a chart.
 */
export function buildFlatSummary({ scenarios, results }: SummaryInput): SummaryCell[] {
  const cells: SummaryCell[] = [
    { row: 0, column: 0, value: 'Scenario', style: 'heading' },
    { row: 0, column: 1, value: 'Result Cell', style: 'heading' },
    { row: 0, column: 2, value: 'Value', style: 'heading' },
  ]
  let row = 1
  scenarios.forEach((scenario, i) => {
    for (const result of results) {
      cells.push({ row, column: 0, value: scenario.name })
      cells.push({ row, column: 1, value: result.label })
      cells.push({ row, column: 2, value: result.values[i] ?? null, ...(result.format ? { format: result.format } : {}) })
      row++
    }
  })
  return cells
}
