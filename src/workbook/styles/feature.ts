/**
 * Cell styles on the UI thread: the gallery's list (built-in styles in the
 * active theme plus the workbook's custom styles), applying one to the
 * selection as one undo step, and New/Delete Cell Style.
 *
 * Custom styles and the names of built-in styles in use are the
 * SHEET_CELL_STYLES_PLUGIN resource; src/io/xlsx/cell-styles.ts writes them to
 * <cellStyles>/<cellStyleXfs> on export.
 */
import type { Injector, Workbook } from '@univerjs/presets'
import type { GraphRange } from '../../audit/graph'
import { cellsOf, clipToUsed, restyleCells, styleOf } from '../cells'
import { ResourceStore, runAsOneStep } from '../store'
import type { WorkbookTheme } from '../themes/catalog'
import { ALL_INCLUDES, applyNamedStyle, builtinStyles, type CustomStyle, type NamedStyle, pickIncluded, readCustomStyles, type StyleIncludes } from './catalog'

/** Stored in files: never rename. */
export const CELL_STYLES_RESOURCE = 'SHEET_CELL_STYLES_PLUGIN'
export const SET_CELL_STYLES_MUTATION = 'workbook.mutation.set-cell-styles'

export interface CellStylesState {
  version: 1
  custom: CustomStyle[]
  /** Built-in styles applied in this workbook (written to Excel's style list on export). */
  used: string[]
}

export function readCellStyles(raw: unknown): CellStylesState {
  const used = (raw as { used?: unknown } | null)?.used
  return { version: 1, custom: readCustomStyles(raw), used: Array.isArray(used) ? [...new Set(used.filter((n): n is string => typeof n === 'string'))] : [] }
}

export class CellStylesFeature {
  readonly store: ResourceStore<CellStylesState>

  constructor(
    private readonly injector: Injector,
    private readonly workbookOf: (unitId: string) => Workbook | null,
    private readonly themeOf: (unitId: string) => WorkbookTheme,
  ) {
    this.store = new ResourceStore<CellStylesState>(injector, {
      name: CELL_STYLES_RESOURCE,
      mutationId: SET_CELL_STYLES_MUTATION,
      empty: () => ({ version: 1, custom: [], used: [] }),
      read: readCellStyles,
      isEmpty: (state) => !state.custom.length && !state.used.length,
    })
  }

  /** Custom styles first (as in Excel's gallery), then the built-in ones in the workbook's theme. */
  list(unitId: string): NamedStyle[] {
    const theme = this.themeOf(unitId)
    const custom: NamedStyle[] = this.store.get(unitId).custom.map((style) => ({ ...style, category: 'custom' }))
    const builtin = builtinStyles(theme.palette, theme.majorFont).filter((style) => !custom.some((c) => c.name === style.name))
    return [...custom, ...builtin]
  }

  find(unitId: string, name: string): NamedStyle | null {
    return this.list(unitId).find((style) => style.name.toLowerCase() === name.toLowerCase()) ?? null
  }

  /** Applies a named style to ranges of a sheet as one undo step. Returns the cells changed, or -1 for an unknown style. */
  apply(unitId: string, sheetId: string, ranges: GraphRange[], name: string): number {
    const workbook = this.workbookOf(unitId)
    const sheet = workbook?.getSheetBySheetId(sheetId)
    const named = this.find(unitId, name)
    if (!workbook || !sheet || !named) return -1
    const boxes = ranges.map((range) => clipToUsed(sheet, range))
    const cells = restyleCells(workbook, sheet, cellsOf(boxes), (current) => applyNamedStyle(current, named))
    const state = this.store.get(unitId)
    const steps = [cells]
    if (named.category !== 'custom' && named.name !== 'Normal' && !state.used.includes(named.name)) {
      const { redo, undo } = this.store.mutations(unitId, { ...state, used: [...state.used, named.name] })
      steps.push({ redo: [redo], undo: [undo], count: 0 })
    }
    runAsOneStep(this.injector, unitId, steps)
    return cells.count
  }

  /** New Cell Style from a cell's formatting. Replaces a custom style of the same name. */
  create(unitId: string, name: string, from: { sheetId: string; row: number; column: number }, includes: StyleIncludes = ALL_INCLUDES): boolean {
    const clean = name.trim()
    const workbook = this.workbookOf(unitId)
    const sheet = workbook?.getSheetBySheetId(from.sheetId)
    if (!clean || !workbook || !sheet) return false
    const style = pickIncluded(styleOf(workbook, sheet, from.row, from.column), includes)
    return this.store.update(unitId, (state) => ({ ...state, custom: [...state.custom.filter((s) => s.name.toLowerCase() !== clean.toLowerCase()), { name: clean, style, includes }] }))
  }

  remove(unitId: string, name: string): boolean {
    return this.store.update(unitId, (state) => ({ ...state, custom: state.custom.filter((s) => s.name !== name) }))
  }

  dispose(): void {
    this.store.dispose()
  }
}
