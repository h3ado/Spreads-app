/**
 * The objects a script sees (`workbook`, worksheets, ranges), built where the
 * script runs (the sandbox worker, or in-process in tests). Every method turns
 * into a message for the host (src/scripts/api.ts); see protocol.ts for the
 * ordering rules. No DOM, no Univer: this file is bundled into the worker.
 */
import type { BindSpec, CellValue, FormatSpec, SortKey } from './protocol'

export interface Transport {
  /** Fixes what `token` refers to, now (in call order). */
  bind(token: string, spec: BindSpec, stack?: string): void
  call(op: string, target: string | undefined, args: unknown[], stack?: string): Promise<unknown>
}

let tokens = 0
const nextToken = () => `h${++tokens}`
const here = () => new Error().stack

export class Range {
  /** @internal */
  constructor(private readonly t: Transport, readonly token: string) {}
  private call<T>(op: string, ...args: unknown[]): Promise<T> {
    return this.t.call(op, this.token, args, here()) as Promise<T>
  }
  private derive(spec: BindSpec): Range {
    const token = nextToken()
    this.t.bind(token, spec, here())
    return new Range(this.t, token)
  }
  getAddress(): Promise<string> { return this.call('range.getAddress') }
  getRowCount(): Promise<number> { return this.call('range.getRowCount') }
  getColumnCount(): Promise<number> { return this.call('range.getColumnCount') }
  getRowIndex(): Promise<number> { return this.call('range.getRowIndex') }
  getColumnIndex(): Promise<number> { return this.call('range.getColumnIndex') }
  getValues(): Promise<CellValue[][]> { return this.call('range.getValues') }
  getValue(): Promise<CellValue> { return this.call('range.getValue') }
  getTexts(): Promise<string[][]> { return this.call('range.getTexts') }
  getText(): Promise<string> { return this.call('range.getText') }
  getFormulas(): Promise<CellValue[][]> { return this.call('range.getFormulas') }
  getFormula(): Promise<CellValue> { return this.call('range.getFormula') }
  getNumberFormats(): Promise<string[][]> { return this.call('range.getNumberFormats') }
  setValues(values: CellValue[][]): Promise<void> { return this.call('range.setValues', values) }
  setValue(value: CellValue): Promise<void> { return this.call('range.setValue', value) }
  setFormulas(formulas: CellValue[][]): Promise<void> { return this.call('range.setFormulas', formulas) }
  setFormula(formula: string): Promise<void> { return this.call('range.setFormula', formula) }
  getFormat(): Promise<Required<FormatSpec>> { return this.call('range.getFormat') }
  setFormat(format: FormatSpec): Promise<void> { return this.call('range.setFormat', format) }
  setNumberFormat(numberFormat: string): Promise<void> { return this.call('range.setFormat', { numberFormat }) }
  clear(applyTo: 'all' | 'contents' | 'formats' = 'all'): Promise<void> { return this.call('range.clear', applyTo) }
  select(): Promise<void> { return this.call('range.select') }
  merge(): Promise<void> { return this.call('range.merge') }
  unmerge(): Promise<void> { return this.call('range.unmerge') }
  sort(keys: SortKey[] = [{ key: 0, ascending: true }], hasHeader = false): Promise<void> { return this.call('range.sort', keys, hasHeader) }
  applyFilter(): Promise<void> { return this.call('range.applyFilter') }
  getCell(row: number, column: number): Range { return this.derive({ kind: 'cell', parent: this.token, row, column }) }
  getOffsetRange(rows: number, columns: number): Range { return this.derive({ kind: 'offset', parent: this.token, rows, columns }) }
  getResizedRange(deltaRows: number, deltaColumns: number): Range { return this.derive({ kind: 'resize', parent: this.token, rows: deltaRows, columns: deltaColumns }) }
  getEntireRow(): Range { return this.derive({ kind: 'entireRow', parent: this.token }) }
  getEntireColumn(): Range { return this.derive({ kind: 'entireColumn', parent: this.token }) }
}

export class Worksheet {
  /** @internal */
  constructor(private readonly t: Transport, readonly token: string) {}
  private call<T>(op: string, ...args: unknown[]): Promise<T> {
    return this.t.call(op, this.token, args, here()) as Promise<T>
  }
  private range(spec: BindSpec): Range {
    const token = nextToken()
    this.t.bind(token, spec, here())
    return new Range(this.t, token)
  }
  getName(): Promise<string> { return this.call('sheet.getName') }
  getId(): Promise<string> { return this.call('sheet.getId') }
  getPosition(): Promise<number> { return this.call('sheet.getPosition') }
  setName(name: string): Promise<void> { return this.call('sheet.setName', name) }
  activate(): Promise<void> { return this.call('sheet.activate') }
  delete(): Promise<void> { return this.call('sheet.delete') }
  getRange(address = 'A1'): Range { return this.range({ kind: 'range', sheet: this.token, address }) }
  getCell(row: number, column: number): Range {
    const sheetOrigin = this.range({ kind: 'range', sheet: this.token, address: 'A1' })
    return sheetOrigin.getCell(row, column)
  }
  getUsedRange(valuesOnly = false): Range { return this.range({ kind: 'usedRange', sheet: this.token, valuesOnly }) }
  insertRows(beforeRow: number, count = 1): Promise<void> { return this.call('sheet.insertRows', beforeRow, count) }
  deleteRows(startRow: number, count = 1): Promise<void> { return this.call('sheet.deleteRows', startRow, count) }
  insertColumns(beforeColumn: string | number, count = 1): Promise<void> { return this.call('sheet.insertColumns', beforeColumn, count) }
  deleteColumns(startColumn: string | number, count = 1): Promise<void> { return this.call('sheet.deleteColumns', startColumn, count) }
  freezePanes(rows: number, columns = 0): Promise<void> { return this.call('sheet.freezePanes', rows, columns) }
  setColumnWidth(column: string | number, width: number): Promise<void> { return this.call('sheet.setColumnWidth', column, width) }
  setRowHeight(row: number, height: number): Promise<void> { return this.call('sheet.setRowHeight', row, height) }
  setTabColor(color: string): Promise<void> { return this.call('sheet.setTabColor', color) }
  removeFilter(): Promise<void> { return this.call('sheet.removeFilter') }
}

export class Workbook {
  /** @internal */
  constructor(private readonly t: Transport) {}
  private sheet(spec: BindSpec): Worksheet {
    const token = nextToken()
    this.t.bind(token, spec, here())
    return new Worksheet(this.t, token)
  }
  getName(): Promise<string> { return this.t.call('workbook.getName', undefined, [], here()) as Promise<string> }
  getActiveWorksheet(): Worksheet { return this.sheet({ kind: 'activeSheet' }) }
  getWorksheet(name: string): Worksheet { return this.sheet({ kind: 'sheet', name: String(name) }) }
  hasWorksheet(name: string): Promise<boolean> { return this.t.call('workbook.hasWorksheet', undefined, [name], here()) as Promise<boolean> }
  async getWorksheets(): Promise<Worksheet[]> {
    const list = (await this.t.call('workbook.getWorksheets', undefined, [], here())) as Array<{ id: string }>
    return list.map((entry) => this.sheet({ kind: 'sheetId', id: entry.id }))
  }
  addWorksheet(name?: string): Worksheet { return this.sheet({ kind: 'addSheet', name }) }
  getSelectedRange(): Range {
    const token = nextToken()
    this.t.bind(token, { kind: 'selection' }, here())
    return new Range(this.t, token)
  }
  getActiveCell(): Range { return this.getSelectedRange().getCell(0, 0) }
  calculate(): Promise<void> { return this.t.call('workbook.calculate', undefined, [], here()) as Promise<void> }
  getTestResults(): Promise<unknown> { return this.t.call('workbook.getTestResults', undefined, [], here()) }
  getDataModel(): Promise<unknown> { return this.t.call('workbook.getDataModel', undefined, [], here()) }
}
