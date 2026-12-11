/**
 * The panel's state and actions (lazy chunk with the panel itself).
 */
import type { FUniver } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { rangeName } from '../io/a1'
import type { CheckResult, CheckRule, ChecksSummary } from './model'
import type { ChecksRunner } from './runner'
import type { ChecksStore } from './store'
import { ChecksPanel } from './ui/ChecksPanel'

export class ChecksPanelController {
  open = false
  private version = 0
  private readonly listeners = new Set<() => void>()
  private root: Root | null = null
  private element: HTMLElement | null = null
  private readonly off: Array<() => void>

  constructor(private readonly api: FUniver, private readonly store: ChecksStore, private readonly runner: ChecksRunner) {
    this.off = [runner.subscribe(() => this.changed()), store.subscribe(() => this.changed())]
  }

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<ChecksPanel controller={this} />)
    }
    this.open = true
    this.changed()
    void this.runner.runAll()
  }

  close(): void {
    this.open = false
    this.changed()
  }

  rules(): CheckRule[] {
    const unitId = this.api.getActiveWorkbook()?.getId()
    return unitId ? this.store.get(unitId).rules : []
  }

  results(): ChecksSummary {
    return this.runner.results()
  }

  runAll(): Promise<ChecksSummary | null> {
    return this.runner.runAll()
  }

  /** The selection as a reference, to start a new rule with. */
  selectionText(): string {
    const range = this.api.getActiveWorkbook()?.getActiveSheet()?.getSelection()?.getActiveRange()?.getRange()
    return range ? rangeName(range) : ''
  }

  save(draft: Partial<CheckRule>): void {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return
    const unitId = fWorkbook.getId()
    const state = this.store.get(unitId)
    const rule = { ...draft, id: draft.id ?? `check-${Date.now().toString(36)}`, sheetId: draft.sheetId ?? fWorkbook.getActiveSheet().getSheetId() } as CheckRule
    const exists = state.rules.some((r) => r.id === rule.id)
    this.store.set(unitId, { ...state, rules: exists ? state.rules.map((r) => (r.id === rule.id ? rule : r)) : [...state.rules, rule] })
  }

  remove(id: string): void {
    const unitId = this.api.getActiveWorkbook()?.getId()
    if (!unitId) return
    const state = this.store.get(unitId)
    this.store.set(unitId, { ...state, rules: state.rules.filter((r) => r.id !== id) })
  }

  /** Selects the failing cells (the first one's sheet). */
  reveal(result: CheckResult): void {
    const first = result.cells[0]
    const fWorkbook = this.api.getActiveWorkbook()
    const sheet = first && fWorkbook?.getSheetBySheetId(first.sheetId)
    if (!fWorkbook || !sheet) return
    fWorkbook.setActiveSheet(sheet)
    const same = result.cells.filter((c) => c.sheetId === first.sheetId)
    const rows = same.map((c) => c.row)
    const columns = same.map((c) => c.column)
    const startRow = Math.min(...rows)
    const startColumn = Math.min(...columns)
    sheet.getRange(startRow, startColumn, Math.max(...rows) - startRow + 1, Math.max(...columns) - startColumn + 1).activate()
  }

  dispose(): void {
    this.off.forEach((off) => off())
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

export function startPanel(api: FUniver, store: ChecksStore, runner: ChecksRunner): ChecksPanelController {
  return new ChecksPanelController(api, store, runner)
}
