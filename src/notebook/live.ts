/**
 * Keeps an open notebook's values current. After every recalculation and cell
 * edit (debounced), the blocks of the notebook in view are evaluated again:
 * formulas and inline references by the workbook's own formula engine
 * (`executeFormulas`, Univer's batch evaluation: nothing is written to any
 * cell, nothing enters the undo stack, and =AI()/=IMAGE() keep their consent
 * rules because it is the same engine), ranges/tables/pivots/queries read from
 * the live sheet with their number formats.
 *
 * Each block's result is compared with the last one; only blocks whose result
 * changed notify their listeners, so a view re-renders just those blocks.
 * Nothing runs while no notebook is watched. No DOM: runs headless in tests.
 */
import type { FUniver, IDisposable, Workbook } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import type { ChartSpec } from '../charts/model'
import { createSpec } from '../charts/model'
import { findRefs } from './markdown'
import type { Block, Notebook } from './model'
import { contextSheet, readCellView, readTable, resolveRef, type ResolveContext, type TableView, type Target } from './resolve'
import type { NotebookStore } from './store'
import { type Scalar, scalarOf, type ShownValue, showValue } from './values'

export type BlockResult =
  | { kind: 'text'; values: ShownValue[] }
  | { kind: 'value'; value: ShownValue }
  | { kind: 'table'; table: TableView }
  | { kind: 'chart'; spec: ChartSpec; source: string; data: string }
  | { kind: 'error'; message: string }
  | { kind: 'none' }

export interface NamedTarget {
  id: string
  name: string
  target: Target | null
  /** Why there is no target (e.g. a query that loads into a data table). */
  note?: string
}

export interface LiveSources {
  /** An existing chart's spec, by its drawing id. */
  chart?(unitId: string, chartId: string): ChartSpec | null
  pivots?(unitId: string): NamedTarget[]
  queries?(unitId: string): NamedTarget[]
}

export interface LiveOptions {
  /** Quiet time after the last change before evaluating, ms. Default 120. */
  delay?: number
  sources?: LiveSources
}

/** Mutations after which every block is evaluated again. */
const WATCHED = /^(sheet\.mutation\.(set-range-values|insert-|remove-|move-|set-worksheet-name|remove-sheet|insert-sheet|set-drawing-apply|set-worksheet-row|set-worksheet-col|set-row-|set-col-)|formula\.mutation\.(set|remove)-defined-name|data\.mutation\.set-pivot|query\.|sheet\.mutation\.(add|set|delete)-table|tables\.)/

/** Cells read into a chart's change signature, at most. */
const CHART_SIGNATURE_CELLS = 5000

const errorOf = (e: unknown) => (e instanceof Error ? e.message : String(e))

export class NotebookLive {
  private readonly disposables: IDisposable[] = []
  private readonly results = new Map<string, BlockResult>()
  private readonly signatures = new Map<string, string>()
  private readonly blockListeners = new Map<string, Set<() => void>>()
  private readonly listeners = new Set<() => void>()
  /** Rows to show per block beyond its own limit ("Show more"). */
  private readonly extra = new Map<string, number>()
  private watched: { unitId: string; notebookId: string } | null = null
  private timer: ReturnType<typeof setTimeout> | null = null
  private running: Promise<void> | null = null
  private rerun = false
  readonly delay: number
  /** Evaluations so far (tests, console). */
  runs = 0

  constructor(private readonly api: FUniver, private readonly store: NotebookStore, private readonly options: LiveOptions = {}) {
    this.delay = options.delay ?? 120
    this.disposables.push({ dispose: store.subscribe((event) => {
      if (this.watched && event.unitId === this.watched.unitId) this.schedule()
    }) })
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, ({ id, type }) => {
      if (this.watched && type === CommandType.MUTATION && WATCHED.test(id)) this.schedule()
    }))
    this.disposables.push(api.getFormula().calculationResultApplied(() => {
      if (this.watched) this.schedule()
    }))
  }

  /** Starts keeping one notebook current (null: stop). Evaluates straight away. */
  watch(unitId: string | null, notebookId: string | null): Promise<void> {
    this.watched = unitId && notebookId ? { unitId, notebookId } : null
    if (!this.watched) {
      if (this.timer) clearTimeout(this.timer)
      this.timer = null
      return Promise.resolve()
    }
    return this.refresh()
  }

  watching(): { unitId: string; notebookId: string } | null {
    return this.watched
  }

  result(blockId: string): BlockResult | undefined {
    return this.results.get(blockId)
  }

  /** Re-renders when this block's result changes. */
  subscribeBlock(blockId: string, listener: () => void): () => void {
    let set = this.blockListeners.get(blockId)
    if (!set) this.blockListeners.set(blockId, set = new Set())
    set.add(listener)
    return () => {
      set.delete(listener)
      if (!set.size) this.blockListeners.delete(blockId)
    }
  }

  /** After every evaluation. */
  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  /** "Show more": `rows` more rows for a table block. */
  showMore(blockId: string, rows: number): void {
    this.extra.set(blockId, (this.extra.get(blockId) ?? 0) + rows)
    void this.refresh()
  }

  schedule(): void {
    if (this.timer) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      void this.refresh()
    }, this.delay)
  }

  /** Evaluates the watched notebook now. */
  async refresh(): Promise<void> {
    if (this.running) {
      this.rerun = true
      await this.running
      return
    }
    this.running = this.run()
    try {
      await this.running
    } finally {
      this.running = null
      if (this.rerun) {
        this.rerun = false
        this.schedule()
      }
    }
  }

  private async run(): Promise<void> {
    const watched = this.watched
    if (!watched) return
    const notebook = this.store.notebook(watched.unitId, watched.notebookId)
    const fWorkbook = this.api.getWorkbook(watched.unitId)
    if (!notebook || !fWorkbook) return
    const fresh = await this.evaluate(fWorkbook.getWorkbook(), notebook)
    // The notebook may have been switched while the engine answered.
    if (this.watched?.notebookId !== watched.notebookId) return
    this.runs++
    const changed: string[] = []
    for (const [blockId, result] of fresh) {
      const signature = JSON.stringify(result)
      if (this.signatures.get(blockId) === signature) continue
      this.signatures.set(blockId, signature)
      this.results.set(blockId, result)
      changed.push(blockId)
    }
    for (const blockId of changed) for (const listener of [...(this.blockListeners.get(blockId) ?? [])]) listener()
    for (const listener of [...this.listeners]) listener()
  }

  /** Every block's result for a notebook (also used by export, for any notebook). */
  async evaluate(workbook: Workbook, notebook: Notebook): Promise<Map<string, BlockResult>> {
    const unitId = workbook.getUnitId()
    const ctx: ResolveContext = {
      workbook,
      definedName: (name) => {
        try {
          return this.api.getWorkbook(unitId)?.getDefinedName(name)?.getFormulaOrRefString() ?? null
        } catch {
          return null
        }
      },
    }
    const out = new Map<string, BlockResult>()
    // Formulas of every block, evaluated in one batch.
    const formulas: string[] = []
    const plans = new Map<string, Array<{ slot: number; format: string } | { shown: ShownValue }>>()
    const want = (formula: string | null, format: string): { slot: number; format: string } | { shown: ShownValue } => {
      if (!formula) return { shown: { text: '', kind: 'empty' } }
      const text = formula.trim().startsWith('=') ? formula.trim() : `=${formula.trim()}`
      // A one-cell reference without a format of its own shows the cell as the sheet does.
      if (!format) {
        const target = resolveRef(text, ctx)
        if (!('error' in target) && target.range.startRow === target.range.endRow && target.range.startColumn === target.range.endColumn) {
          const sheet = workbook.getSheetBySheetId(target.sheetId)
          if (sheet) {
            const cell = readCellView(sheet, target.range.startRow, target.range.startColumn)
            return { shown: { text: cell.text, kind: cell.kind } }
          }
        }
      }
      formulas.push(text)
      return { slot: formulas.length - 1, format }
    }
    for (const block of notebook.blocks) {
      if (block.type === 'text' || block.type === 'callout') plans.set(block.id, findRefs(block.text).map((ref) => want(ref.formula, ref.format)))
      else if (block.type === 'formula') plans.set(block.id, [want(block.formula.trim() ? block.formula : null, block.format)])
    }
    const values = formulas.length ? await this.runFormulas(unitId, workbook, formulas) : []
    const shownOf = (plan: { slot: number; format: string } | { shown: ShownValue }): ShownValue => ('shown' in plan ? plan.shown : showValue(values[plan.slot] ?? null, plan.format))

    for (const block of notebook.blocks) {
      try {
        out.set(block.id, this.blockResult(block, workbook, ctx, plans.get(block.id)?.map(shownOf) ?? []))
      } catch (error) {
        out.set(block.id, { kind: 'error', message: errorOf(error) })
      }
    }
    return out
  }

  private blockResult(block: Block, workbook: Workbook, ctx: ResolveContext, shown: ShownValue[]): BlockResult {
    const unitId = workbook.getUnitId()
    const table = (target: Target | { error: string } | null, maxRows: number, missing: string): BlockResult => {
      if (!target) return { kind: 'error', message: missing }
      if ('error' in target) return { kind: 'error', message: target.error }
      const read = readTable(workbook, target, maxRows + (this.extra.get(block.id) ?? 0))
      return 'error' in read ? { kind: 'error', message: read.error } : { kind: 'table', table: read }
    }
    switch (block.type) {
      case 'text':
      case 'callout':
        return { kind: 'text', values: shown }
      case 'formula':
        return block.formula.trim() ? { kind: 'value', value: shown[0] ?? { text: '', kind: 'empty' } } : { kind: 'none' }
      case 'range':
        return block.ref.trim() ? table(resolveRef(block.ref, ctx), block.maxRows, '') : { kind: 'none' }
      case 'pivot': {
        if (!block.pivotId) return { kind: 'none' }
        const found = this.options.sources?.pivots?.(unitId).find((p) => p.id === block.pivotId)
        return table(found ? found.target ?? { error: found.note ?? 'The pivot table has not been drawn yet.' } : null, block.maxRows, 'The pivot table was deleted.')
      }
      case 'query': {
        if (!block.queryId) return { kind: 'none' }
        const found = this.options.sources?.queries?.(unitId).find((q) => q.id === block.queryId)
        return table(found ? found.target ?? { error: found.note ?? 'The query has not been loaded to a sheet yet.' } : null, block.maxRows, 'The query was deleted.')
      }
      case 'chart':
        return this.chartResult(block, workbook, ctx)
      case 'divider':
        return { kind: 'none' }
    }
  }

  private chartResult(block: Extract<Block, { type: 'chart' }>, workbook: Workbook, ctx: ResolveContext): BlockResult {
    const unitId = workbook.getUnitId()
    let spec: ChartSpec | null = null
    if (block.chartId) {
      spec = this.options.sources?.chart?.(unitId, block.chartId) ?? null
      if (!spec) return { kind: 'error', message: 'The chart was deleted, or charts are still loading.' }
    } else if (block.ref.trim()) {
      const target = resolveRef(block.ref, ctx)
      if ('error' in target) return { kind: 'error', message: target.error }
      spec = createSpec({ id: `notebook-${block.id}`, type: block.chartType, source: { sheetId: target.sheetId, range: target.range }, title: block.title || null })
    } else return { kind: 'none' }
    // What the chart reads, so the block re-renders only when that changes.
    const sheet = workbook.getSheetBySheetId(spec.source.sheetId)
    const { startRow, endRow, startColumn, endColumn } = spec.source.range
    const cells: unknown[] = []
    for (let r = startRow; r <= endRow && cells.length < CHART_SIGNATURE_CELLS; r++) {
      for (let c = startColumn; c <= endColumn; c++) cells.push(sheet?.getCell(r, c)?.v ?? null)
    }
    return { kind: 'chart', spec, source: sheet?.getName() ?? '', data: JSON.stringify(cells) }
  }

  private async runFormulas(unitId: string, workbook: Workbook, formulas: string[]): Promise<Scalar[]> {
    const sheet = contextSheet(workbook)
    if (!sheet) return formulas.map(() => ({ error: '#REF!' }))
    const sheetId = sheet.getSheetId()
    try {
      const request = { [unitId]: { [sheetId]: { 0: { 0: formulas } } } }
      const answer = await this.api.getFormula().executeFormulas(request as never, 30_000) as unknown as Record<string, Record<string, Record<number, Record<number, Array<{ value?: unknown }>>>>>
      const list = answer?.[unitId]?.[sheetId]?.[0]?.[0] ?? []
      return formulas.map((_f, i) => scalarOf(list[i]?.value))
    } catch {
      return formulas.map(() => ({ error: '#CALC!' }))
    }
  }

  dispose(): void {
    if (this.timer) clearTimeout(this.timer)
    this.watched = null
    this.disposables.forEach((d) => d.dispose())
    this.blockListeners.clear()
    this.listeners.clear()
  }
}
