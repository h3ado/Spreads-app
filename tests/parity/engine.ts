import type { ICellData, Injector, IWorkbookData } from '@univerjs/presets'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { createUniver, LocaleType, mergeLocales, type Plugin, type PluginCtor } from '@univerjs/presets'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { ImageFormulaCellInterceptorController, UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { formulaFunctions, installFormulaExtensions } from '../../src/functions'
import { readSpills } from '../../src/functions/spills'

import '@univerjs/sheets/facade'
import '@univerjs/engine-formula/facade'
import '@univerjs/sheets-formula/facade'

/**
 * The real formula engine, running headlessly in Node.
 *
 * Same plugins as the app's formula worker (src/univer/worker.ts) minus the RPC
 * channel, so formulas calculate on this thread with this repo's custom functions
 * and engine guard installed exactly as they are in the browser.
 */

export type CellValue = string | number | boolean | null

export interface HeadlessEngine {
  univerAPI: ReturnType<typeof createUniver>['univerAPI']
  /** Writes values or formulas (text starting with `=`) and waits for the recalculation to finish. */
  set(cells: Record<string, CellValue>): Promise<void>
  /** Calculated value of one cell; `null` when empty. Booleans come back as TRUE/FALSE. */
  get(address: string): CellValue
  /** Calculated values of a range, row by row. */
  getRange(range: string): CellValue[][]
  /** Enters a formula in a scratch cell and returns its result (top-left cell when it spills). */
  evaluate(formula: string): Promise<CellValue>
  /** Enters many formulas at once (one recalculation) and returns each one's top-left result. */
  evaluateAll(formulas: string[]): Promise<CellValue[]>
  /** Enters a formula in a scratch cell and returns everything it spills. */
  evaluateArray(formula: string): Promise<CellValue[][]>
  /** Snapshot as saved to a file, plus the engine's spill ranges. */
  snapshot(): IWorkbookData
  dispose(): void
}

const CALCULATION_TIMEOUT_MS = 10_000
/** Column BA: single results go here, to the right of the block (AA:AZ) used for spilled results. */
const SCRATCH_COLUMN = 52

export interface HeadlessEngineOptions {
  /** Set to false to run the stock engine without this repo's guard and functions (for reproducing engine bugs). */
  extensions?: boolean
  /** Set to false to leave out the recalculation speed-ups (src/functions/perf), for before/after comparisons. */
  perf?: boolean
  /** Set to false to register Univer's own SUMIFS/XLOOKUP/… instead of the fast versions (src/functions/fast). */
  fast?: boolean
  workbook?: Partial<IWorkbookData>
  /** More Univer plugins, registered after the formula ones (import their facade in the test too). */
  plugins?: Array<PluginCtor<Plugin> | [PluginCtor<Plugin>, unknown]>
}

/**
 * IMAGE() results are sized on the UI thread with the DOM `Image` class, which Node lacks.
 * This stand-in reports every picture as failing to load, so that code path settles.
 */
function stubDomImage(): void {
  const scope = globalThis as { Image?: unknown }
  if (scope.Image) return
  scope.Image = class {
    onload: (() => void) | null = null
    onerror: (() => void) | null = null
    width = 0
    height = 0
    set src(_value: string) {
      queueMicrotask(() => this.onerror?.())
    }
  }
}

export function createHeadlessEngine(options: HeadlessEngineOptions = {}): HeadlessEngine {
  stubDomImage()
  const extensions = options.extensions !== false
  const { univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [
      UniverSheetsPlugin,
      [UniverFormulaEnginePlugin, { function: extensions ? formulaFunctions({ fast: options.fast !== false }) : [] }],
      UniverSheetsFormulaPlugin,
      ...(options.plugins ?? []),
    ],
  })
  if (extensions) installFormulaExtensions({ univerAPI, thread: 'worker', perf: options.perf !== false })
  // IMAGE() asks the grid to repaint once a picture has been measured; there is no grid here.
  const injector = (univerAPI as unknown as { _injector: Injector })._injector
  univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, () => {
    try {
      injector.get(ImageFormulaCellInterceptorController).registerRefreshRenderFunction(() => {})
    } catch {
      // Not registered yet at this lifecycle stage; a later stage sets it.
    }
  })

  const workbook = univerAPI.createWorkbook(options.workbook ?? {
    id: 'parity',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 50000, columnCount: 60 } },
  })
  const sheet = workbook.getActiveSheet()
  const formula = univerAPI.getFormula()
  let scratchRow = 2000

  const settle = async () => {
    let timer: ReturnType<typeof setTimeout> | undefined
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new Error('Formula calculation did not finish: the engine has stopped.')), CALCULATION_TIMEOUT_MS)
    })
    try {
      await Promise.race([formula.onCalculationResultApplied(), timeout])
    } finally {
      clearTimeout(timer)
    }
  }

  const normalise = (cell: ICellData | null | undefined | void): CellValue => {
    const v = cell?.v
    if (v === undefined || v === null || v === '') return null
    // Univer stores booleans as 1/0 with a boolean cell type.
    if (cell?.t === 3) return v === 1 || v === true || v === 'TRUE'
    return v
  }

  /**
   * Stored values at full precision. The facade's own getters return what the grid displays,
   * rounded to about twelve significant digits, which is too coarse to compare against Excel.
   * Spilled cells are not stored in the sheet at all; they live in the formula engine.
   */
  const read = (row: number, column: number, spills = readSpills(univerAPI)[sheet.getSheetId()]): CellValue => {
    const stored = sheet.getSheet().getCellRaw(row, column)
    if (stored?.v !== undefined && stored.v !== null && stored.v !== '') return normalise(stored)
    return normalise(spills?.cells[row]?.[column])
  }

  const engine: HeadlessEngine = {
    univerAPI,
    async set(cells) {
      for (const [address, value] of Object.entries(cells)) sheet.getRange(address).setValue(value ?? '')
      await settle()
    },
    get(address) {
      const { startRow, startColumn } = sheet.getRange(address).getRange()
      return read(startRow, startColumn)
    },
    getRange(range) {
      const { startRow, endRow, startColumn, endColumn } = sheet.getRange(range).getRange()
      const spills = readSpills(univerAPI)[sheet.getSheetId()]
      const rows: CellValue[][] = []
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = []
        for (let c = startColumn; c <= endColumn; c++) row.push(read(r, c, spills))
        rows.push(row)
      }
      return rows
    },
    async evaluate(text) {
      const address = `BA${++scratchRow}`
      await engine.set({ [address]: text })
      return engine.get(address)
    },
    async evaluateAll(texts) {
      const first = scratchRow + 1
      scratchRow += texts.length
      sheet.getRange(first - 1, SCRATCH_COLUMN, texts.length, 1).setValues(texts.map((text) => [text]))
      await settle()
      const spills = readSpills(univerAPI)[sheet.getSheetId()]
      return texts.map((_, i) => read(first - 1 + i, SCRATCH_COLUMN, spills))
    },
    async evaluateArray(text) {
      // Each spill gets its own block of rows so earlier results never obstruct it.
      scratchRow += 40
      const row = scratchRow
      await engine.set({ [`AA${row}`]: text })
      const block = engine.getRange(`AA${row}:AZ${row + 39}`)
      const height = block.reduce<number>((last, cells, i) => (cells.some((v) => v !== null) ? i + 1 : last), 0)
      const width = block.reduce<number>((max, cells) => Math.max(max, cells.reduce<number>((last, v, i) => (v !== null ? i + 1 : last), 0)), 0)
      return block.slice(0, height).map((cells) => cells.slice(0, width))
    },
    snapshot() {
      return workbook.save()
    },
    dispose() {
      univerAPI.dispose()
    },
  }
  return engine
}
