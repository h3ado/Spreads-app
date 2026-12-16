/**
 * What applying a recognition writes, as plain data: the `MDL_` defined names, the cells to
 * recolour ("Apply input colouring", off unless ticked) and the "Model Map" report sheet.
 * Pure; ./apply.ts puts it into the workbook as one undo step.
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { INPUT_FONT } from '../convention'
import { areaAddress, BLOCK_LABEL, COLOUR_ISSUE_LABEL, type DetectedBlock, type DetectedLine, type DetectedTimeline, type Recognition, type ScalarInput } from './detect'

/** Comment on every name this feature writes (how a later run finds its own names). */
export const NAME_COMMENT = 'Recognised model structure (Finance › Model › Recognise Model Structure)'

export const REPORT_SHEET = 'Model Map'

/** What the user kept ticked (and corrected) in the review dialog. */
export interface RecognitionChoice {
  timelines: DetectedTimeline[]
  blocks: DetectedBlock[]
  lines: DetectedLine[]
  scalarInputs: ScalarInput[]
  /** Colour inputs blue, formulas black and links green (the model's own colours are kept otherwise). */
  colourInputs: boolean
  /** Add the "Model Map" report sheet. */
  report: boolean
}

export interface PlannedName {
  name: string
  ref: string
  comment: string
}

/** The defined names: blocks, key lines and outputs, scalar inputs. */
export function plannedNames(choice: RecognitionChoice, sheetName: (sheetId: string) => string | null): PlannedName[] {
  const out: PlannedName[] = []
  const seen = new Set<string>()
  const add = (name: string, ref: string) => {
    if (seen.has(name.toUpperCase())) return
    seen.add(name.toUpperCase())
    out.push({ name, ref, comment: NAME_COMMENT })
  }
  for (const block of choice.blocks) {
    const sheet = sheetName(block.area.sheetId)
    if (sheet !== null) add(block.name, areaAddress(block.area, sheet, true))
  }
  for (const line of choice.lines) {
    const sheet = sheetName(line.area.sheetId)
    if (sheet !== null) add(line.name, areaAddress(line.area, sheet, true))
  }
  for (const input of choice.scalarInputs) {
    const sheet = sheetName(input.sheetId)
    if (sheet !== null) add(input.name, areaAddress({ sheetId: input.sheetId, startRow: input.row, endRow: input.row, startColumn: input.column, endColumn: input.column }, sheet, true))
  }
  return out
}

/** Defined-name rules (Excel's): letters, digits, _ and ., not a cell reference, at most 255 characters. */
export function validDefinedName(name: string): boolean {
  if (!/^[A-Za-z_\\][A-Za-z0-9_.]{0,254}$/.test(name)) return false
  if (/^[A-Za-z]{1,3}\d+$/.test(name) || /^R\d*C\d*$/i.test(name)) return false
  return true
}

// ------------------------------------------------------------------ the report sheet

const TEXT = 1
const NUMBER = 2

const STYLE: Record<string, IStyleData> = {
  title: { bl: 1, fs: 14 },
  note: { it: 1, cl: { rgb: '#595959' } },
  section: { bl: 1, fs: 12 },
  head: { bl: 1, bg: { rgb: '#DDE6F0' } },
  warn: { cl: { rgb: '#9C0006' } },
}

export interface ReportInput {
  recognition: Recognition
  choice: RecognitionChoice
  sheetName(sheetId: string): string
  /** Value of an output cell, for the outputs table. */
  value?(sheetId: string, row: number, column: number): number | string | boolean | null
  when: string
}

/** Cells of the "Model Map" sheet, keyed by row and column. */
export function reportCells(input: ReportInput): { cells: Record<number, Record<number, ICellData>>; rows: number } {
  const { recognition: r, choice } = input
  const cells: Record<number, Record<number, ICellData>> = {}
  let row = 0
  const put = (values: Array<string | number | null>, style?: IStyleData) => {
    const line: Record<number, ICellData> = {}
    values.forEach((v, c) => {
      if (v === null || v === '') return
      line[c] = { v, t: typeof v === 'number' ? NUMBER : TEXT, ...(style ? { s: style } : {}) }
    })
    cells[row++] = line
  }
  const gap = () => row++
  const pct = (n: number) => `${Math.round(n * 100)}%`

  put(['Model Map: recognised structure'], STYLE.title)
  put([`Finance › Model › Recognise Model Structure, ${input.when}. Names start with MDL_; timelines are registered over the model's own header rows (nothing in the model was rewritten).`], STYLE.note)
  gap()

  put(['Timelines'], STYLE.section)
  put(['Sheet', 'Name', 'Header row', 'Columns', 'Periodicity', 'First period', 'Periods', 'Year end month', 'Actuals through', 'Confidence'], STYLE.head)
  if (!choice.timelines.length) put(['(none)'])
  for (const t of choice.timelines) put([t.sheetName, t.name, t.headerRow + 1, `${columnLabel(t.columns[0])}:${columnLabel(t.columns[t.columns.length - 1])}`, t.periodicity, t.firstPeriodStart, t.count, t.fiscalYearEndMonth, t.actualsThrough ?? 'all forecast', pct(t.confidence)])
  gap()

  put(['Inputs and calculations per sheet'], STYLE.section)
  put(['Sheet', 'Inputs', 'Formulas', 'Links to other sheets', 'Inputs in blue', 'Formulas in blue', 'Links in green'], STYLE.head)
  for (const s of r.inputs) put([s.sheetName, s.inputs, s.formulas, s.links, s.blueInputs, s.blueFormulas, s.greenLinks])
  put([r.convention.inputsBlue ? `Colour convention found: ${pct(r.convention.blueShare)} of inputs are blue.` : `No colour convention found (${pct(r.convention.blueShare)} of inputs are blue).${choice.colourInputs ? ' Input colouring was applied.' : ''}`], STYLE.note)
  gap()

  put(['Blocks'], STYLE.section)
  put(['Name', 'Kind', 'Sheet', 'Range', 'Subtotal rows', 'Found by', 'Confidence'], STYLE.head)
  if (!choice.blocks.length) put(['(none)'])
  for (const b of choice.blocks) put([b.name, BLOCK_LABEL[b.kind], input.sheetName(b.area.sheetId), areaAddress(b.area, input.sheetName(b.area.sheetId)).replace(/^.*!/, ''), b.subtotals.map((s) => s.row + 1).join(', ') || '–', b.evidence.join('; ').slice(0, 200), pct(b.confidence)])
  gap()

  put(['Key lines and outputs'], STYLE.section)
  put(['Name', 'Label', 'Kind', 'Refers to', 'Value'], STYLE.head)
  if (!choice.lines.length && !choice.scalarInputs.length) put(['(none)'])
  for (const l of choice.lines) {
    const value = l.kind === 'output' ? input.value?.(l.area.sheetId, l.area.startRow, l.area.startColumn) ?? null : null
    put([l.name, l.label, l.kind === 'output' ? 'output' : 'line', areaAddress(l.area, input.sheetName(l.area.sheetId)), typeof value === 'number' || typeof value === 'string' ? value : null])
  }
  for (const s of choice.scalarInputs) put([s.name, s.label, 'input', areaAddress({ sheetId: s.sheetId, startRow: s.row, endRow: s.row, startColumn: s.column, endColumn: s.column }, input.sheetName(s.sheetId)), s.value])
  gap()

  put(['Checks the structure enables'], STYLE.section)
  put([`Balance check (total assets = total liabilities and equity): ${r.checks.balance ? 'yes' : 'no, the lines were not found'}`])
  put([`Cash tie (balance sheet cash = cash flow ending cash): ${r.checks.cash ? 'yes' : 'no, the lines were not found'}`])
  put([`Hard-coded numbers in forecast columns: ${r.checks.forecastColumns ? 'yes' : 'no forecast columns known'}`])
  put(['Run them with Finance › Model › Check Model.'], STYLE.note)
  gap()

  put(['Inconsistencies'], STYLE.section)
  put(['Sheet', 'Cell', 'Issue'], STYLE.head)
  if (!r.colourIssues.length) put([r.convention.inputsBlue ? '(none: the colours follow the convention)' : '(not checked: the model has no colour convention)'])
  for (const issue of r.colourIssues.slice(0, 500)) put([input.sheetName(issue.sheetId), `${columnLabel(issue.column)}${issue.row + 1}`, COLOUR_ISSUE_LABEL[issue.kind]], STYLE.warn)
  if (r.colourIssues.length > 500) put([`… and ${r.colourIssues.length - 500} more`], STYLE.note)
  return { cells, rows: row }
}

/** Style changes for "Apply input colouring": inputs blue, formulas black, links green. */
export function colourCells(recognition: Recognition): Map<string, Record<number, Record<number, ICellData>>> {
  const out = new Map<string, Record<number, Record<number, ICellData>>>()
  const set = (list: Recognition['inputCells'], rgb: string) => {
    for (const c of list) {
      let sheet = out.get(c.sheetId)
      if (!sheet) out.set(c.sheetId, (sheet = {}))
      ;(sheet[c.row] ??= {})[c.column] = { s: { cl: { rgb } } }
    }
  }
  set(recognition.formulaCells, '#000000')
  set(recognition.linkCells, '#008000')
  set(recognition.inputCells, INPUT_FONT)
  return out
}
