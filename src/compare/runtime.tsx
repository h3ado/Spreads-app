/**
 * Workbook compare on the UI thread: the dialog's state, the sources, running
 * the compare and exporting the report. Loaded on first use (lazy chunk).
 */
import type { FUniver } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { useSyncExternalStore } from 'react'
import { saveFileAs } from '../app/files'
import type { Snapshot } from '../workbook/diff'
import { type CompareResult, compareWorkbooks, type Difference } from './compare'
import { reportCsv, reportWorkbook } from './report'
import { type CompareSource, fileSource, listVersions, openWorkbookSource, pickFileSource, versionSource, type VersionInfo } from './sources'
import { CompareDialog } from './ui/CompareDialog'
import './ui/compare.css'

export type SideChoice = { kind: 'open' } | { kind: 'file' } | { kind: 'version'; id: string } | { kind: 'bytes'; name: string; bytes: Uint8Array }

export interface CompareState {
  open: boolean
  before: CompareSource | null
  after: CompareSource | null
  result: CompareResult | null
  busy: boolean
  error: string | null
}

export class CompareController {
  state: CompareState = { open: false, before: null, after: null, result: null, busy: false, error: null }
  private version = 0
  private readonly listeners = new Set<() => void>()
  private root: Root | null = null
  private element: HTMLElement | null = null

  constructor(private readonly api: FUniver) {}

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private set(patch: Partial<CompareState>): void {
    this.state = { ...this.state, ...patch }
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  /** Opens the dialog; the open workbook starts on the "Changed" side. */
  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'cmp-host'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host controller={this} />)
    }
    this.set({ open: true, after: this.state.after ?? openWorkbookSource(this.api), error: null })
  }

  close(): void {
    this.set({ open: false })
  }

  /** Opens the dialog on two given sides and runs the compare (branches: Compare with main, merge preview). */
  async showWith(before: CompareSource, after: CompareSource): Promise<CompareResult | null> {
    this.show()
    this.set({ before, after, result: null, error: null })
    return this.run()
  }

  async versions(): Promise<VersionInfo[]> {
    return listVersions(this.api)
  }

  async choose(side: 'before' | 'after', choice: SideChoice): Promise<CompareSource | null> {
    try {
      let source: CompareSource | null = null
      if (choice.kind === 'open') source = openWorkbookSource(this.api)
      else if (choice.kind === 'file') source = await pickFileSource()
      else if (choice.kind === 'version') source = await versionSource(choice.id)
      else source = await fileSource(choice.name, choice.bytes)
      if (source) this.set({ [side]: source, result: null, error: null })
      return source
    } catch (error) {
      this.set({ error: `Could not read that workbook: ${error instanceof Error ? error.message : String(error)}` })
      return null
    }
  }

  swap(): void {
    this.set({ before: this.state.after, after: this.state.before, result: null })
  }

  async run(): Promise<CompareResult | null> {
    const { before, after } = this.state
    if (!before || !after) return null
    this.set({ busy: true, error: null })
    // Let the dialog show "Comparing…" before the work starts.
    await new Promise((resolve) => setTimeout(resolve, 0))
    try {
      const result = compareWorkbooks(before.snapshot, after.snapshot)
      this.set({ result, busy: false })
      return result
    } catch (error) {
      this.set({ busy: false, error: `The compare failed: ${error instanceof Error ? error.message : String(error)}` })
      return null
    }
  }

  /** Compares two snapshots directly (scripts and tests). */
  compare(before: Snapshot, after: Snapshot): CompareResult {
    return compareWorkbooks(before, after)
  }

  reportBytes(format: 'xlsx' | 'csv'): Promise<Uint8Array> {
    const result = this.state.result
    if (!result) throw new Error('Compare first.')
    if (format === 'csv') return Promise.resolve(new TextEncoder().encode(`﻿${reportCsv(result)}`))
    const labels = { before: this.state.before?.label ?? 'Original', after: this.state.after?.label ?? 'Changed' }
    return import('../io/xlsx').then(({ workbookToXlsx }) => workbookToXlsx(reportWorkbook(result, labels)))
  }

  async exportReport(format: 'xlsx' | 'csv'): Promise<void> {
    try {
      const bytes = await this.reportBytes(format)
      await saveFileAs(`Compare report.${format}`, bytes, format)
    } catch (error) {
      this.set({ error: `The report could not be exported: ${error instanceof Error ? error.message : String(error)}` })
    }
  }

  /** Selects the difference's cell in the open workbook, when the "Changed" side is the open workbook. */
  reveal(difference: Difference): boolean {
    if (this.state.after?.kind !== 'open' || !difference.sheetId || difference.row === undefined) return false
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(difference.sheetId)
    if (!workbook || !sheet) return false
    workbook.setActiveSheet(sheet)
    sheet.getRange(difference.row, difference.column ?? 0).activate()
    return true
  }

  dispose(): void {
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
    this.listeners.clear()
  }
}

function Host({ controller }: { controller: CompareController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  return controller.state.open ? <CompareDialog controller={controller} /> : null
}

export function startCompare(api: FUniver): CompareController {
  return new CompareController(api)
}
