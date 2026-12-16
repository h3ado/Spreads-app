/**
 * The notebook page's actions (lazy chunk): which notebook is shown, edits as
 * undoable store writes, range picking on a sheet, export, and the optional
 * "Draft with Claude" proposal for a text block.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { saveFileAs } from '../app/files'
import { getPresentActions } from '../present/sources'
import { getController as getChartController, loadCharts } from '../charts/current'
import type { ChartSpec } from '../charts/model'
import { buildOption, emptyOption } from '../charts/options'
import { echarts } from '../charts/render/echarts'
import { dataStore } from '../data'
import { rangeName } from '../io/a1'
import { getQueryController } from '../query/current'
import { type ExportBlock, notebookHtml, notebookMarkdown, notebookPages, type NotebookSnapshot } from './export'
import { NotebookLive, type NamedTarget } from './live'
import { type Block, type BlockType, insertBlock, moveBlock, newBlock, newNotebook, type Notebook, removeBlock, updateBlock } from './model'
import type { NotebookStore } from './store'
import type { NotebookUiState } from './ui-state'

export type ExportKind = 'html' | 'pdf' | 'md'

const quote = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`)

export class NotebookController {
  readonly live: NotebookLive
  /** Block being edited (one at a time). */
  editing: string | null = null
  /** Block to focus after the next render (after a move or insert). */
  focusBlock: string | null = null
  /** Picking a range for this block and field. */
  pick: { blockId: string; field: 'ref'; apply: (ref: string) => void } | null = null
  status: { text: string; kind: 'info' | 'error' } | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  private readonly off: Array<() => void> = []

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }, readonly store: NotebookStore, readonly ui: NotebookUiState) {
    const api = engine.univerAPI
    this.live = new NotebookLive(api, store, {
      sources: {
        chart: (unitId, chartId) => getChartController()?.find(chartId, unitId)?.spec ?? null,
        pivots: (unitId) => this.pivots(unitId),
        queries: (unitId) => this.queries(unitId),
      },
    })
    this.off.push(store.subscribe(() => this.changed()), ui.subscribe(() => this.syncWatch()), this.live.subscribe(() => this.changed()))
    this.syncWatch()
  }

  get api(): FUniver {
    return this.engine.univerAPI
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  unitId(): string {
    return this.api.getActiveWorkbook()?.getId() ?? ''
  }

  notebooks(): Notebook[] {
    return this.store.get(this.unitId()).notebooks
  }

  /** The notebook in view: the chosen one, else the first. */
  current(): Notebook | null {
    const list = this.notebooks()
    return list.find((n) => n.id === this.ui.state.notebookId) ?? list[0] ?? null
  }

  private syncWatch(): void {
    const notebook = this.ui.state.open ? this.current() : null
    const unitId = this.unitId()
    const watched = this.live.watching()
    if (this.ui.state.open && this.ui.state.unitId !== unitId) this.ui.set({ unitId })
    if (!notebook) {
      if (watched) void this.live.watch(null, null)
    } else if (watched?.notebookId !== notebook.id || watched.unitId !== unitId) {
      void this.live.watch(unitId, notebook.id)
      if (notebook.blocks.some((b) => b.type === 'chart')) void this.ensureCharts()
    }
    this.changed()
  }

  /** Starts the charts chunk (chart blocks need its controller), then evaluates again. */
  async ensureCharts(): Promise<void> {
    if (getChartController()) return
    await loadCharts()
    void this.live.refresh()
  }

  // ------------------------------------------------------------------ notebooks

  private write(notebook: Notebook): void {
    this.store.set(this.unitId(), notebook.id, notebook)
  }

  private edit(change: (notebook: Notebook) => Notebook): void {
    const notebook = this.current()
    if (notebook) this.write(change(notebook))
  }

  createNotebook(): string {
    const taken = new Set(this.notebooks().map((n) => n.title))
    let n = this.notebooks().length + 1
    while (taken.has(`Notebook ${n}`)) n++
    const notebook = newNotebook(`Notebook ${n}`, [newBlock('text', { text: '## Summary\n\nWrite here. Live values update as the cells change: A1 is {{=A1}}. Type `{{=A1*2}}` or `{{SomeName}}` to add one.' } as Partial<Block>)])
    this.write(notebook)
    this.ui.set({ notebookId: notebook.id, mode: 'edit' })
    this.editing = null
    this.changed()
    return notebook.id
  }

  select(notebookId: string): void {
    this.editing = null
    this.ui.set({ notebookId })
  }

  rename(title: string): void {
    const clean = title.trim().slice(0, 200)
    if (clean) this.edit((n) => ({ ...n, title: clean }))
  }

  deleteNotebook(): void {
    const notebook = this.current()
    if (!notebook) return
    this.store.set(this.unitId(), notebook.id, null)
    this.ui.set({ notebookId: this.notebooks()[0]?.id ?? null })
    this.notify(`Deleted ${notebook.title}. Undo brings it back.`)
  }

  setMode(mode: 'read' | 'edit'): void {
    this.editing = null
    this.ui.set({ mode })
  }

  // ------------------------------------------------------------------ blocks

  insert(type: BlockType, index: number): void {
    const block = newBlock(type)
    this.edit((n) => insertBlock(n, block, index))
    this.editing = type === 'divider' ? null : block.id
    this.focusBlock = block.id
    if (type === 'chart') void this.ensureCharts()
    this.changed()
  }

  update(blockId: string, patch: Partial<Block>): void {
    this.edit((n) => updateBlock(n, blockId, patch))
    if (patch && 'chartId' in patch) void this.ensureCharts()
  }

  move(blockId: string, delta: number): void {
    this.edit((n) => moveBlock(n, blockId, delta))
    this.focusBlock = blockId
    this.changed()
  }

  remove(blockId: string): void {
    const notebook = this.current()
    const index = notebook?.blocks.findIndex((b) => b.id === blockId) ?? -1
    this.edit((n) => removeBlock(n, blockId))
    if (this.editing === blockId) this.editing = null
    const next = notebook?.blocks[index + 1] ?? notebook?.blocks[index - 1]
    this.focusBlock = next && next.id !== blockId ? next.id : null
    this.changed()
  }

  startEditing(blockId: string | null): void {
    this.editing = blockId
    if (blockId === null && this.focusBlock === null) this.focusBlock = null
    this.changed()
  }

  stopEditing(blockId: string): void {
    if (this.editing === blockId) this.editing = null
    this.focusBlock = blockId
    this.changed()
  }

  showMore(blockId: string): void {
    this.live.showMore(blockId, 50)
  }

  undo(): void {
    void this.api.executeCommand('univer.command.undo')
  }

  redo(): void {
    void this.api.executeCommand('univer.command.redo')
  }

  // ------------------------------------------------------------------ choices for editors

  sheetNames(): string[] {
    return this.api.getActiveWorkbook()?.getSheets().map((s) => s.getSheetName()) ?? []
  }

  charts(): Array<{ id: string; label: string }> {
    const controller = getChartController()
    if (!controller) return []
    const unitId = this.unitId()
    return controller.charts(unitId).map((chart, i) => ({ id: chart.id, label: `${chart.spec.title || `Chart ${i + 1}`} (${controller.sheetName(unitId, chart.sheetId) ?? ''})` }))
  }

  pivots(unitId = this.unitId()): NamedTarget[] {
    const workbook = this.api.getWorkbook(unitId)?.getWorkbook()
    return (dataStore()?.pivots(unitId) ?? []).map((pivot) => {
      const sheet = workbook?.getSheetBySheetId(pivot.anchor.sheetId)
      const size = pivot.footprint
      const target = sheet && size && size.rows > 0 && size.columns > 0
        ? { sheetId: sheet.getSheetId(), sheetName: sheet.getName(), table: true, range: { startRow: pivot.anchor.row, startColumn: pivot.anchor.column, endRow: pivot.anchor.row + size.rows - 1, endColumn: pivot.anchor.column + size.columns - 1 } }
        : null
      return { id: pivot.id, name: pivot.name, target, note: sheet ? 'The pivot table has not been drawn yet.' : 'The sheet of the pivot table was deleted.' }
    })
  }

  queries(unitId = this.unitId()): NamedTarget[] {
    const workbook = this.api.getWorkbook(unitId)?.getWorkbook()
    return (getQueryController()?.store.list(unitId) ?? []).map((query) => {
      const area = query.area
      const sheet = area ? workbook?.getSheetBySheetId(area.sheetId) : null
      const target = area && sheet && area.rows > 0 && area.columns > 0
        ? { sheetId: sheet.getSheetId(), sheetName: sheet.getName(), table: true, range: { startRow: area.row, startColumn: area.column, endRow: area.row + area.rows - 1, endColumn: area.column + area.columns - 1 } }
        : null
      const note = query.destination.kind === 'duckdb' ? 'This query loads into a data table, not a sheet. Load it to a sheet to show it here.'
        : query.destination.kind === 'none' ? 'This query is a connection only. Load it to a sheet to show it here.'
          : 'The query has not been loaded to a sheet yet (Refresh it).'
      return { id: query.id, name: query.name, target, note }
    })
  }

  // ------------------------------------------------------------------ picking a range on a sheet

  startPick(blockId: string, apply: (ref: string) => void): void {
    this.pick = { blockId, field: 'ref', apply }
    this.ui.set({ picking: true })
    this.changed()
  }

  /** The selection on the sheet as a reference with its sheet name. */
  selectionRef(): string | null {
    const sheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()?.getRange()
    return sheet && range ? `${quote(sheet.getSheetName())}!${rangeName(range)}` : null
  }

  finishPick(use: boolean): void {
    const pick = this.pick
    this.pick = null
    const ref = use ? this.selectionRef() : null
    if (pick && ref) pick.apply(ref)
    this.focusBlock = pick?.blockId ?? null
    this.ui.set({ picking: false, open: true })
    this.changed()
  }

  // ------------------------------------------------------------------ export

  notify(text: string, kind: 'info' | 'error' = 'info'): void {
    this.status = { text, kind }
    this.changed()
  }

  /** The notebook in view as a static snapshot of its current values. */
  async snapshot(notebookId?: string): Promise<NotebookSnapshot | null> {
    const notebook = notebookId ? this.notebooks().find((n) => n.id === notebookId) ?? null : this.current()
    const fWorkbook = this.api.getActiveWorkbook()
    if (!notebook || !fWorkbook) return null
    if (notebook.blocks.some((b) => b.type === 'chart')) await this.ensureCharts()
    const results = await this.live.evaluate(fWorkbook.getWorkbook(), notebook)
    const blocks: ExportBlock[] = []
    for (const block of notebook.blocks) {
      const result = results.get(block.id)
      const item: ExportBlock = { block, result }
      if (block.type === 'chart' && result?.kind === 'chart') item.image = chartPng(fWorkbook.getId(), result.spec, 760, block.height)
      blocks.push(item)
    }
    const name = document.querySelector('.app-bar__name')?.textContent?.trim() ?? ''
    return { title: notebook.title, workbook: name, blocks, date: new Date() }
  }

  async export(kind: ExportKind): Promise<boolean> {
    try {
      const snapshot = await this.snapshot()
      if (!snapshot) return false
      const name = snapshot.title.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').trim() || 'Notebook'
      let bytes: Uint8Array
      if (kind === 'html') bytes = new TextEncoder().encode(notebookHtml(snapshot))
      else if (kind === 'md') bytes = new TextEncoder().encode(notebookMarkdown(snapshot))
      else {
        const [{ writePdf }, { rasterizeText }] = await Promise.all([import('../print/pdf'), import('../print/raster')])
        bytes = await writePdf(notebookPages(snapshot), { title: snapshot.title, rasterize: rasterizeText })
      }
      const saved = await saveFileAs(name, bytes, kind)
      if (saved) this.notify(`Exported ${saved.name}.`)
      return !!saved
    } catch (error) {
      this.notify(`Export failed: ${error instanceof Error ? error.message : String(error)}`, 'error')
      return false
    }
  }

  /** Export › PowerPoint / Word: one slide (or heading) per section, through src/present. */
  async exportOffice(kind: 'pptx' | 'docx'): Promise<boolean> {
    try {
      const actions = getPresentActions()
      if (!actions) throw new Error('Presentation output is not available.')
      const saved = await actions.exportNotebook(kind, () => this.snapshot())
      if (saved) this.notify(`Exported ${saved}.`)
      return !!saved
    } catch (error) {
      this.notify(`Export failed: ${error instanceof Error ? error.message : String(error)}`, 'error')
      return false
    }
  }

  /** Export › Board pack…: the cover-page dialog, then a PDF or Word board pack of the notebook in view. */
  openBoardPack(format: 'pdf' | 'docx'): void {
    const notebook = this.current()
    const actions = getPresentActions()
    if (!notebook || !actions) return
    const workbook = document.querySelector('.app-bar__name')?.textContent?.trim().replace(/\.(sheet|xlsx|xlsm|xls|csv|ods)$/i, '') ?? ''
    actions.openBoardPack(format, () => this.snapshot(notebook.id), { title: notebook.title, company: workbook })
  }

  // ------------------------------------------------------------------ AI draft (a proposal; nothing changes until the user uses it)

  async draft(instruction: string, current: string): Promise<string> {
    const { draftText } = await import('./draft')
    return draftText(instruction, current)
  }

  dispose(): void {
    this.off.forEach((off) => off())
    this.live.dispose()
    this.listeners.clear()
  }
}

/** The ECharts option for a chart spec, with the table the charts controller reads for it. */
export function chartOption(unitId: string, spec: ChartSpec, width: number, height: number): object {
  const controller = getChartController()
  if (!controller) return emptyOption('Charts are still loading.')
  // A notebook's own chart of a range is in no sheet's index: read its cells afresh.
  if (spec.id.startsWith('notebook-')) controller.forget(spec.id)
  const data = controller.getData(unitId, spec)
  const map = spec.type === 'map' ? controller.mapStateOf(spec.subtype) : null
  return data.error ? emptyOption(data.error) : buildOption(spec, data.table, { width, height, refs: data.refs, linkedTitle: data.linkedTitle, regions: map?.regions, mapError: map?.error }) as object
}

/** A chart drawn off screen as a PNG data URL (export). */
export function chartPng(unitId: string, spec: ChartSpec, width: number, height: number): string | null {
  if (!getChartController() || typeof document === 'undefined') return null
  const host = document.createElement('div')
  host.style.cssText = `position:fixed;left:-10000px;top:0;width:${width}px;height:${height}px`
  document.body.appendChild(host)
  const instance = echarts.init(host, null, { renderer: 'canvas', width, height, devicePixelRatio: 2 })
  try {
    instance.setOption({ ...chartOption(unitId, spec, width, height), animation: false }, { notMerge: true })
    return instance.getDataURL({ type: 'png', pixelRatio: 2, backgroundColor: '#ffffff' })
  } catch {
    return null
  } finally {
    instance.dispose()
    host.remove()
  }
}
