/**
 * A small writer for workbook snapshots, used to build the finance templates in
 * code. It produces exactly what `workbook.save()` produces (and what a `.sheet`
 * file holds): cells with shared styles, column widths, defined names, and the
 * what-if resource for data tables.
 *
 * Conventions of the templates: inputs are blue, formulas black, links to other
 * sheets green (the colour-by-type convention), with finance number formats.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { parseCell, parseRange } from '../../io/a1'
import type { DataTable } from '../../whatif/datatable'
import { WHATIF_RESOURCE } from '../../whatif/store'
import { INPUT_FILL } from '../convention'
import { TYPE_COLOURS } from '../format'

const DEFINED_NAME_RESOURCE = 'SHEET_DEFINED_NAME_PLUGIN'
const WORKBOOK_SCOPE = 'AllDefaultWorkbook'

export const FMT = {
  money: '#,##0.0_);(#,##0.0)',
  money0: '#,##0_);(#,##0)',
  currency: '$#,##0.00_);($#,##0.00)',
  percent: '0.0%',
  multiple: '0.0"x"',
  integer: '0',
  date: 'yyyy-mm-dd',
  factor: '0.0000',
} as const

export type Format = typeof FMT[keyof typeof FMT]

export type CellKind = 'input' | 'formula' | 'link' | 'label' | 'title' | 'header' | 'check' | 'note'

interface CellSpec {
  kind: CellKind
  value?: string | number | boolean
  formula?: string
  format?: Format
  bold?: boolean
}

const BASE: Record<CellKind, IStyleData> = {
  input: { cl: { rgb: TYPE_COLOURS.input }, bg: { rgb: INPUT_FILL } },
  formula: { cl: { rgb: TYPE_COLOURS.formula } },
  link: { cl: { rgb: TYPE_COLOURS.link } },
  label: {},
  title: { bl: 1, fs: 14 },
  header: { bl: 1, bg: { rgb: '#DDE6F0' } },
  check: { bl: 1, cl: { rgb: '#006100' }, bg: { rgb: '#E2EFDA' } },
  note: { it: 1, cl: { rgb: '#666666' } },
}

/** The style the templates give a kind of cell (also used for timeline headers, src/finance/timeline). */
export function cellStyle(kind: CellKind, format?: string, bold = false): IStyleData {
  const style: IStyleData = { ...BASE[kind] }
  if (bold) style.bl = 1
  if (format) style.n = { pattern: format }
  return style
}

/** Reads another sheet: shown green under the colour convention. */
export const readsOtherSheet = (formula: string) => /(^|[^A-Za-z0-9_."])('[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!/.test(formula.replace(/"(?:[^"]|"")*"/g, '""'))

export class SheetBuilder {
  readonly cells = new Map<string, CellSpec>()
  readonly widths: Record<number, number> = {}
  frozen: { rows: number; columns: number } | null = null

  constructor(readonly id: string, readonly name: string) {}

  /** A label (text), optionally bold. */
  label(address: string, text: string, bold = false): this {
    this.cells.set(address, { kind: 'label', value: text, bold })
    return this
  }

  title(address: string, text: string): this {
    this.cells.set(address, { kind: 'title', value: text })
    return this
  }

  note(address: string, text: string): this {
    this.cells.set(address, { kind: 'note', value: text })
    return this
  }

  header(address: string, value: string | number, format?: Format): this {
    this.cells.set(address, { kind: 'header', value, format })
    return this
  }

  /** A number the user is meant to change: blue on a light background. */
  input(address: string, value: number | string, format?: Format): this {
    this.cells.set(address, { kind: 'input', value, format })
    return this
  }

  /** A formula; green when it reads another sheet. `formula` without its "=". */
  formula(address: string, formula: string, format?: Format, bold = false): this {
    this.cells.set(address, { kind: readsOtherSheet(formula) ? 'link' : 'formula', formula: `=${formula}`, format, bold })
    return this
  }

  /** A check: a formula that is TRUE when the model is consistent. */
  check(address: string, formula: string): this {
    this.cells.set(address, { kind: 'check', formula: `=${formula}` })
    return this
  }

  /** The same formula across columns: `fill('D', 'H', 10, (c, p) => \`${c}9*${p}9\`)`, with c the column and p the one before. */
  across(first: string, last: string, row: number, make: (column: string, previous: string) => string, format?: Format, bold = false): this {
    const from = first.charCodeAt(0)
    for (let code = from; code <= last.charCodeAt(0); code++) {
      const column = String.fromCharCode(code)
      this.formula(`${column}${row}`, make(column, String.fromCharCode(code - 1)), format, bold)
    }
    return this
  }

  width(column: string, px: number): this {
    this.widths[column.charCodeAt(0) - 65] = px
    return this
  }

  freeze(rows: number, columns: number): this {
    this.frozen = { rows, columns }
    return this
  }
}

export interface TemplateInfo {
  id: string
  title: string
  description: string
  /** Cells that must be TRUE when the model is consistent, as `Sheet!A1`. */
  checks: string[]
}

export class WorkbookBuilder {
  private readonly sheets: SheetBuilder[] = []
  private readonly names: Array<{ name: string; ref: string; comment?: string }> = []
  private readonly tables: Record<string, DataTable[]> = {}
  private readonly styles = new Map<string, { id: string; style: IStyleData }>()
  private readonly extra: Array<{ name: string; data: string }> = []

  constructor(readonly bookName: string) {}

  /** Another plugin resource saved with the workbook (charts in SHEET_DRAWING_PLUGIN, for example). */
  resource(name: string, data: unknown): this {
    this.extra.push({ name, data: JSON.stringify(data) })
    return this
  }

  sheet(id: string, name: string): SheetBuilder {
    const sheet = new SheetBuilder(id, name)
    this.sheets.push(sheet)
    return sheet
  }

  /** A workbook-scope name for one cell, e.g. `name('WACC', 'DCF', 'B21')`. */
  name(name: string, sheet: SheetBuilder, address: string, comment?: string): this {
    const cell = parseCell(address)!
    const column = address.replace(/\d+$/, '')
    const quoted = /^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`
    this.names.push({ name, ref: `${quoted}!$${column}$${cell.row + 1}`, comment })
    return this
  }

  /** A what-if data table (kept calculated by src/whatif). Inputs are cells on the same sheet. */
  dataTable(sheet: SheetBuilder, range: string, inputs: { row?: string; column?: string }): this {
    const at = (address: string) => ({ sheetId: sheet.id, ...parseCell(address)! })
    const table: DataTable = {
      id: `${sheet.id}-table-${(this.tables[sheet.id]?.length ?? 0) + 1}`,
      range: parseRange(range)!,
      ...(inputs.row ? { rowInput: at(inputs.row) } : {}),
      ...(inputs.column ? { columnInput: at(inputs.column) } : {}),
    }
    ;(this.tables[sheet.id] ??= []).push(table)
    return this
  }

  private styleId(spec: CellSpec): string {
    const style = cellStyle(spec.kind, spec.format, spec.bold)
    const key = JSON.stringify(style)
    let entry = this.styles.get(key)
    if (!entry) {
      entry = { id: `fin-${this.styles.size + 1}`, style }
      this.styles.set(key, entry)
    }
    return entry.id
  }

  build(): Partial<IWorkbookData> {
    const sheets: Record<string, Partial<IWorksheetData>> = {}
    for (const sheet of this.sheets) {
      const cellData: Record<number, Record<number, ICellData>> = {}
      let maxRow = 0
      let maxColumn = 0
      for (const [address, spec] of sheet.cells) {
        const { row, column } = parseCell(address)!
        maxRow = Math.max(maxRow, row)
        maxColumn = Math.max(maxColumn, column)
        const cell: ICellData = { s: this.styleId(spec) }
        if (spec.formula) cell.f = spec.formula
        else if (typeof spec.value === 'number') {
          cell.v = spec.value
          cell.t = 2
        } else if (typeof spec.value === 'boolean') {
          cell.v = spec.value ? 1 : 0
          cell.t = 3
        } else if (spec.value !== undefined) {
          cell.v = spec.value
          cell.t = 1
        }
        ;(cellData[row] ??= {})[column] = cell
      }
      sheets[sheet.id] = {
        id: sheet.id,
        name: sheet.name,
        rowCount: Math.max(200, maxRow + 50),
        columnCount: Math.max(26, maxColumn + 5),
        cellData,
        columnData: Object.fromEntries(Object.entries(sheet.widths).map(([column, w]) => [column, { w }])),
        ...(sheet.frozen ? { freeze: { xSplit: sheet.frozen.columns, ySplit: sheet.frozen.rows, startRow: sheet.frozen.rows, startColumn: sheet.frozen.columns } } : {}),
        showGridlines: 1,
      }
    }
    const resources: Array<{ name: string; data: string }> = []
    if (this.names.length) {
      const names = Object.fromEntries(this.names.map((item, i) => {
        const id = `fin-name-${i + 1}`
        return [id, { id, name: item.name, formulaOrRefString: item.ref, localSheetId: WORKBOOK_SCOPE, ...(item.comment ? { comment: item.comment } : {}) }]
      }))
      resources.push({ name: DEFINED_NAME_RESOURCE, data: JSON.stringify(names) })
    }
    if (Object.keys(this.tables).length) resources.push({ name: WHATIF_RESOURCE, data: JSON.stringify({ version: 1, tables: this.tables, scenarios: {} }) })
    resources.push(...this.extra)
    return {
      name: this.bookName,
      sheetOrder: this.sheets.map((sheet) => sheet.id),
      styles: Object.fromEntries([...this.styles.values()].map(({ id, style }) => [id, style])),
      sheets,
      resources,
    }
  }
}
