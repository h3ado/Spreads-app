/**
 * Runs the workbook's spreadsheet tests after every recalculation (debounced),
 * and on demand. No DOM: the markers and panel (markers.ts, ui/) only read the
 * results, so this runs the same headless in the tests.
 *
 * Values are read from the live sheet on this thread (formula results are
 * already here once a calculation has been applied). A custom formula rule is
 * evaluated by the formula engine with `executeFormulas`, Univer's batch
 * evaluation, which calculates formula text in the context of a sheet without
 * writing it anywhere: no helper cells, no undo entries, the user's sheets are
 * untouched.
 *
 * Cost: a run reads only the rules' own ranges. After an edit or a calculation
 * only the rules reading a sheet that changed run again (custom formulas
 * always do, since they can read anything); the rest keep their results.
 */
import type { FUniver, IDisposable, Workbook } from '@univerjs/presets'
import { CommandType } from '@univerjs/presets'
import { type CheckReader, type CheckValue, evaluateRule, sheetsOf } from './evaluate'
import type { CheckResult, CheckRule, ChecksSummary } from './model'
import type { ChecksStore } from './store'

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA', '#CYCLE!', '#CONNECT!', '#BLOCKED!', '#FIELD!', '#UNKNOWN!', '#BUSY!'])
/** Mutations after which every rule runs again (cells may have moved). */
const STRUCTURE = /^sheet\.mutation\.(insert-|remove-|move-|set-worksheet-name|remove-sheet|insert-sheet)/

export function liveReader(workbook: Workbook): CheckReader {
  const extents = new Map<string, { endRow: number; endColumn: number }>()
  return {
    sheetIdOf(name) {
      const lower = name.toLowerCase()
      return workbook.getSheets().find((sheet) => sheet.getName().toLowerCase() === lower)?.getSheetId() ?? null
    },
    value(sheetId, row, column) {
      const sheet = workbook.getSheetBySheetId(sheetId)
      // The stored cell first (fast); an empty one may still show a spilled value, which only getCell has.
      let cell = sheet?.getCellRaw(row, column)
      if (cell?.v === undefined || cell.v === null) cell = sheet?.getCell(row, column)
      const v = cell?.v
      if (v === undefined || v === null || v === '') return null
      if (cell?.t === 3) return v === 1 || v === true || v === 'TRUE'
      if (typeof v === 'number' || typeof v === 'boolean') return v
      const text = String(v)
      return ERRORS.has(text) ? { error: text } : text
    },
    extent(sheetId) {
      let extent = extents.get(sheetId)
      if (!extent) {
        const range = workbook.getSheetBySheetId(sheetId)?.getCellMatrix().getDataRange()
        extent = { endRow: Math.max(0, range?.endRow ?? 0), endColumn: Math.max(0, range?.endColumn ?? 0) }
        extents.set(sheetId, extent)
      }
      return extent
    },
  }
}

function summarise(results: CheckResult[], elapsedMs: number): ChecksSummary {
  let passed = 0
  let failed = 0
  let errors = 0
  let warnings = 0
  let invalid = 0
  for (const result of results) {
    if (result.status === 'pass') passed++
    else if (result.status === 'fail') {
      failed++
      if (result.severity === 'error') errors++
      else warnings++
    } else if (result.status === 'invalid') invalid++
  }
  return { passed, failed, errors, warnings, invalid, results, at: Date.now(), elapsedMs }
}

const plainValue = (value: unknown): CheckValue => {
  let v = value
  while (Array.isArray(v)) v = v[0]
  if (v === undefined || v === null || v === '') return null
  if (typeof v === 'number' || typeof v === 'boolean') return v
  const text = String(v)
  return ERRORS.has(text) ? { error: text } : text
}

export interface RunnerOptions {
  /** Wait after the last change before running, ms. Default 150. */
  delay?: number
}

export class ChecksRunner {
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private readonly byUnit = new Map<string, Map<string, CheckResult>>()
  private summaries = new Map<string, ChecksSummary>()
  private timer: ReturnType<typeof setTimeout> | null = null
  /** Sheets changed since the last run; null means "run everything". */
  private touched: Set<string> | null = new Set()
  private running: Promise<ChecksSummary | null> | null = null
  private rerun = false
  readonly delay: number
  /** Runs so far (for tests and the console). */
  runs = 0

  constructor(private readonly api: FUniver, private readonly store: ChecksStore, options: RunnerOptions = {}) {
    this.delay = options.delay ?? 150
    this.disposables.push({ dispose: store.subscribe(() => this.schedule(null)) })
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, ({ id, type, params }) => {
      if (type !== CommandType.MUTATION || !this.hasRules()) return
      if (id === 'sheet.mutation.set-range-values') this.schedule(new Set([(params as { subUnitId?: string }).subUnitId ?? '']))
      else if (STRUCTURE.test(id)) this.schedule(null)
    }))
    this.disposables.push(api.getFormula().calculationResultApplied((result) => {
      if (!this.hasRules()) return
      const data = (result as { unitData?: Record<string, Record<string, unknown>> }).unitData
      const sheets = new Set<string>()
      for (const unit of Object.values(data ?? {})) for (const sheetId of Object.keys(unit ?? {})) sheets.add(sheetId)
      this.schedule(sheets.size ? sheets : null)
    }))
  }

  private unitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  private hasRules(): boolean {
    const unitId = this.unitId()
    return !!unitId && this.store.get(unitId).rules.length > 0
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(): void {
    for (const listener of [...this.listeners]) listener()
  }

  /** Runs after `delay` ms of quiet. `sheets` null: every rule. */
  schedule(sheets: Set<string> | null): void {
    if (this.touched && sheets) for (const id of sheets) this.touched.add(id)
    else this.touched = null
    if (this.timer) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      void this.run(false)
    }, this.delay)
  }

  /** The latest results of the open workbook. */
  results(): ChecksSummary {
    const unitId = this.unitId()
    return (unitId && this.summaries.get(unitId)) || summarise([], 0)
  }

  /** "Run all": every rule now. */
  runAll(): Promise<ChecksSummary | null> {
    if (this.timer) clearTimeout(this.timer)
    this.timer = null
    this.touched = null
    return this.run(true)
  }

  private async run(all: boolean): Promise<ChecksSummary | null> {
    if (this.running) {
      this.rerun = true
      if (all) this.touched = null
      await this.running
      return this.results()
    }
    this.running = this.runNow(all)
    try {
      return await this.running
    } finally {
      this.running = null
      if (this.rerun) {
        this.rerun = false
        this.schedule(new Set())
      }
    }
  }

  private async runNow(all: boolean): Promise<ChecksSummary | null> {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return null
    const unitId = fWorkbook.getId()
    const workbook = fWorkbook.getWorkbook()
    const started = performance.now()
    const rules = this.store.get(unitId).rules
    const touched = all ? null : this.touched
    this.touched = new Set()
    const reader = liveReader(workbook)
    const previous = this.byUnit.get(unitId) ?? new Map<string, CheckResult>()
    const next = new Map<string, CheckResult>()
    const formulas: CheckRule[] = []
    for (const rule of rules) {
      if (rule.kind === 'formula' && rule.enabled !== false) {
        formulas.push(rule)
        continue
      }
      const old = previous.get(rule.id)
      const stale = !touched || !old || [...sheetsOf(rule, reader)].some((id) => touched.has(id))
      next.set(rule.id, stale ? evaluateRule(rule, reader) : old)
    }
    if (formulas.length) {
      const values = await this.evaluateFormulas(unitId, formulas)
      formulas.forEach((rule, i) => next.set(rule.id, evaluateRule(rule, reader, values[i])))
    }
    this.byUnit.set(unitId, next)
    const summary = summarise(rules.map((rule) => next.get(rule.id)!).filter(Boolean), performance.now() - started)
    this.summaries.set(unitId, summary)
    this.runs++
    this.emit()
    return summary
  }

  /** Custom formulas through the engine's batch evaluation, grouped by sheet. */
  private async evaluateFormulas(unitId: string, rules: CheckRule[]): Promise<CheckValue[]> {
    const request: Record<string, Record<number, Record<number, string[]>>> = {}
    const slots: Array<{ sheetId: string; index: number }> = []
    for (const rule of rules) {
      const list = ((request[rule.sheetId] ??= {})[0] ??= {})[0] ??= []
      slots.push({ sheetId: rule.sheetId, index: list.length })
      const text = rule.formula ?? ''
      list.push(text.startsWith('=') ? text : `=${text}`)
    }
    try {
      const answer = await this.api.getFormula().executeFormulas({ [unitId]: request } as never, 30_000) as unknown as Record<string, Record<string, Record<number, Record<number, Array<{ value?: unknown }>>>>>
      return slots.map(({ sheetId, index }) => plainValue(answer[unitId]?.[sheetId]?.[0]?.[0]?.[index]?.value))
    } catch {
      return slots.map(() => ({ error: '#CALC!' }))
    }
  }

  dispose(): void {
    if (this.timer) clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.listeners.clear()
  }
}
