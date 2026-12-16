/**
 * The Query Editor's state: a draft of one query, the selected step, the preview
 * at that step, and the editor's own undo history. Nothing reaches the workbook
 * until Close & Load (or Save), which is one undoable resource mutation.
 */
import type { CellScalar, Column } from '../data/model'
import type { ByExampleResult } from './by-example'
import { combineAsNew, mergeReport as reportMerge } from './combine'
import type { CompiledQuery, MergeReport } from './compile'
import type { Preview, QueryController } from './controller'
import { newStepId, type Query, type QueryDestination, type Step, type StepBody, type StepType } from './model'

export interface StepFormRequest {
  type: StepType
  /** Settings to start from (a new step from a column menu, or the step being edited). */
  initial?: Partial<StepBody>
  /** Editing this step instead of adding one. */
  stepId?: string
}

/** Clean by example / Add column from examples, in progress. */
export interface ByExampleState {
  mode: 'replace' | 'add'
  /** Columns the result comes from (replace: the one column cleaned). */
  sources: string[]
  /** Add: the new column's name. Replace: the column. */
  target: string
  /** Wanted outputs typed so far, by row of the preview. */
  examples: Record<number, string>
  /** Columns and rows (of the step the preview showed when it opened) the examples refer to. */
  columns: Column[]
  rows: CellScalar[][]
  /** Steps are inserted after this step (-1: the source). */
  after: number
  /** The latest synthesis (null until there is an example). */
  result: ByExampleResult | null
  /** Synthesis is waiting for typing to pause. */
  pending: boolean
}

/** Rows of the preview shown (and searched first) in the by-example panel. */
export const BY_EXAMPLE_ROWS = 50

export interface EditorState {
  draft: Query
  isNew: boolean
  /** Step shown in the preview: -1 is the source. */
  selected: number
  preview: Preview | null
  loading: boolean
  /** Rows at the selected step (counted after the preview, separately). */
  rowCount: number | null
  /** Change type step: values that failed to convert, per changed column. */
  conversionErrors: number[] | null
  /** Selected columns of the preview (for column commands). */
  columns: string[]
  form: StepFormRequest | null
  loadDialog: boolean
  busy: boolean
  message: string | null
  byExample: ByExampleState | null
  /** A merge step is selected: what it matched (or why that cannot be told). */
  mergeReport: MergeReport | string | null
}

export class QueryEditor {
  state: EditorState
  private version = 0
  private readonly listeners = new Set<() => void>()
  private readonly past: Query[] = []
  private readonly future: Query[] = []
  private previewSeq = 0
  private synthTimer: ReturnType<typeof setTimeout> | null = null
  private synthSeq = 0
  /** Opens by-example mode once the first preview has arrived (Data › Clean by Example on a sheet). */
  private pendingByExample: { mode: 'replace' | 'add'; columnIndex: number } | null = null
  closed = false

  constructor(readonly controller: QueryController, draft: Query, isNew: boolean, private readonly onClose: () => void) {
    this.state = {
      draft, isNew, selected: draft.steps.length - 1, preview: null, loading: false, rowCount: null, conversionErrors: null,
      columns: [], form: null, loadDialog: false, busy: false, message: null, byExample: null, mergeReport: null,
    }
    void this.refreshPreview(true)
  }

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private set(patch: Partial<EditorState>): void {
    this.state = { ...this.state, ...patch }
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  get compiled(): CompiledQuery | null {
    return this.state.preview?.compiled ?? null
  }

  /** Columns at the selected step (what column commands act on). */
  get columns(): Column[] {
    return this.state.preview?.columns ?? []
  }

  /** Columns a step's settings may refer to: before that step, or (a new step) after the selected one. */
  columnsBefore(stepId?: string): Column[] {
    const compiled = this.compiled
    if (!compiled) return []
    const index = stepId ? compiled.query.steps.findIndex((s) => s.id === stepId) : this.state.selected + 1
    for (let i = index - 1; i >= 0; i--) if (compiled.steps[i]?.columns) return compiled.steps[i].columns!
    return compiled.sourceColumns ?? []
  }

  // ------------------------------------------------------------ editing the draft

  private change(next: Query, selected = this.state.selected): void {
    this.past.push(this.state.draft)
    if (this.past.length > 200) this.past.shift()
    this.future.length = 0
    this.set({ draft: next, selected: Math.min(selected, next.steps.length - 1), message: null })
    void this.refreshPreview(false)
  }

  canUndo(): boolean {
    return this.past.length > 0
  }

  canRedo(): boolean {
    return this.future.length > 0
  }

  undo(): void {
    const previous = this.past.pop()
    if (!previous) return
    this.future.push(this.state.draft)
    this.set({ draft: previous, selected: Math.min(this.state.selected, previous.steps.length - 1) })
    void this.refreshPreview(false)
  }

  redo(): void {
    const next = this.future.pop()
    if (!next) return
    this.past.push(this.state.draft)
    this.set({ draft: next, selected: Math.min(this.state.selected, next.steps.length - 1) })
    void this.refreshPreview(false)
  }

  setName(name: string): void {
    this.change({ ...this.state.draft, name })
  }

  setDestination(destination: QueryDestination, refreshWithSource = true): void {
    const draft = { ...this.state.draft, destination }
    if (refreshWithSource) delete draft.loadOptions
    else draft.loadOptions = { refreshWithSource: false }
    this.change(draft)
  }

  /** Adds a step after the selected one and selects it. */
  addStep(body: StepBody, name?: string): Step {
    const step = { ...body, id: newStepId(), ...(name ? { name } : {}) } as Step
    const at = this.state.selected + 1
    const steps = [...this.state.draft.steps]
    steps.splice(at, 0, step)
    this.change({ ...this.state.draft, steps }, at)
    return step
  }

  updateStep(id: string, body: StepBody): void {
    // Steps whose `name` is their new column's name take it from the form, not from the step's label.
    const namedByColumn = (type: string) => type === 'mergeColumns' || type === 'amount' || type === 'categorise'
    const steps = this.state.draft.steps.map((s) => (s.id === id ? ({ ...body, id, ...(s.name && !namedByColumn(body.type) ? { name: s.name } : {}) } as Step) : s))
    this.change({ ...this.state.draft, steps })
  }

  renameStep(id: string, name: string): void {
    const steps = this.state.draft.steps.map((s) => {
      // A Merge Columns step's `name` is its new column's name: renaming the step must not rename the column.
      if (s.id !== id || s.type === 'mergeColumns' || s.type === 'amount' || s.type === 'categorise') return s
      const next = { ...s }
      if (name.trim()) next.name = name.trim()
      else delete next.name
      return next
    })
    this.change({ ...this.state.draft, steps })
  }

  removeStep(id: string): void {
    const index = this.state.draft.steps.findIndex((s) => s.id === id)
    if (index < 0) return
    const steps = this.state.draft.steps.filter((s) => s.id !== id)
    const selected = this.state.selected >= index ? this.state.selected - 1 : this.state.selected
    this.change({ ...this.state.draft, steps }, selected)
  }

  /** Inserts several steps after step `after` as one change, and selects the last. */
  insertSteps(after: number, bodies: StepBody[]): Step[] {
    const added = bodies.map((body) => ({ ...body, id: newStepId() }) as Step)
    const at = Math.max(0, Math.min(this.state.draft.steps.length, after + 1))
    const steps = [...this.state.draft.steps]
    steps.splice(at, 0, ...added)
    this.change({ ...this.state.draft, steps }, at + added.length - 1)
    return added
  }

  // ------------------------------------------------------------ clean by example

  /**
   * Opens by-example mode on the preview at the selected step: `replace` cleans one
   * column in place, `add` makes a new column from `columns`.
   */
  openByExample(mode: 'replace' | 'add', columns: string[]): string | null {
    const preview = this.state.preview
    if (!preview || preview.error) return 'The preview has to show rows first.'
    const known = columns.filter((name) => preview.columns.some((c) => c.name === name))
    if (!known.length) return 'Choose a column first.'
    const sources = mode === 'replace' ? [known[0]] : known
    const taken = new Set(preview.columns.map((c) => c.name.toLowerCase()))
    let target = mode === 'replace' ? sources[0] : 'Custom'
    if (mode === 'add') for (let n = 2; taken.has(target.toLowerCase()); n++) target = `Custom ${n}`
    this.set({ byExample: { mode, sources, target, examples: {}, columns: preview.columns, rows: preview.rows, after: preview.at, result: null, pending: false } })
    return null
  }

  /** Opens by-example mode on the `columnIndex`-th column as soon as the preview has rows. */
  openByExampleWhenReady(mode: 'replace' | 'add', columnIndex: number): void {
    const preview = this.state.preview
    if (preview && !this.state.loading) {
      const column = preview.columns[Math.max(0, Math.min(preview.columns.length - 1, columnIndex))]
      if (column) this.openByExample(mode, [column.name])
    } else this.pendingByExample = { mode, columnIndex }
  }

  closeByExample(): void {
    if (this.synthTimer) clearTimeout(this.synthTimer)
    this.synthTimer = null
    this.synthSeq++
    this.set({ byExample: null })
  }

  /** The wanted output of a row (empty text removes the example). Synthesis runs when typing pauses. */
  setExample(row: number, output: string): void {
    const current = this.state.byExample
    if (!current) return
    const examples = { ...current.examples }
    if (output === '') delete examples[row]
    else examples[row] = output
    this.updateByExample({ examples })
  }

  setByExampleSources(sources: string[]): void {
    this.updateByExample({ sources })
  }

  setByExampleTarget(target: string): void {
    this.updateByExample({ target }, false)
  }

  private updateByExample(patch: Partial<ByExampleState>, rerun = true): void {
    const current = this.state.byExample
    if (!current) return
    this.set({ byExample: { ...current, ...patch, pending: rerun || current.pending } })
    if (!rerun) return
    if (this.synthTimer) clearTimeout(this.synthTimer)
    this.synthTimer = setTimeout(() => this.runSynthesis(), 250)
  }

  /** Runs the synthesis now (the debounce calls this; tests may too). */
  async runSynthesis(): Promise<ByExampleResult | null> {
    if (this.synthTimer) clearTimeout(this.synthTimer)
    this.synthTimer = null
    const state = this.state.byExample
    if (!state) return null
    const seq = ++this.synthSeq
    const { synthesize } = await import('./by-example')
    if (seq !== this.synthSeq || this.closed || this.state.byExample === null) return null
    const index = (name: string) => state.columns.findIndex((c) => c.name === name)
    const sources = state.sources.map(index).filter((i) => i >= 0)
    const examples = Object.entries(state.examples).map(([row, output]) => ({ row: Number(row), output }))
    const result = examples.length
      ? synthesize({ columns: state.columns.map((c) => ({ name: c.name, kind: c.kind })), rows: state.rows, sources, examples, mode: state.mode, target: state.target.trim() || 'Custom', previewRows: BY_EXAMPLE_ROWS })
      : null
    const latest = this.state.byExample
    if (latest) this.set({ byExample: { ...latest, result, pending: false } })
    return result
  }

  /** Why the by-example steps cannot be added yet, or null. */
  byExampleProblem(): string | null {
    const state = this.state.byExample
    if (!state) return 'Nothing to add.'
    if (state.mode === 'add') {
      const name = state.target.trim()
      if (!name) return 'Name the new column.'
      if (state.columns.some((c) => c.name.toLowerCase() === name.toLowerCase())) return `There is already a column named "${name}".`
    }
    if (!state.result?.best) return state.result?.reason ?? 'Type the result you want for a row.'
    return null
  }

  /** Adds the suggested steps to the query (as ordinary steps) and leaves by-example mode. */
  async acceptByExample(): Promise<boolean> {
    if (this.state.byExample?.pending || (this.state.byExample && this.state.byExample.result === null)) await this.runSynthesis()
    const state = this.state.byExample
    if (!state || this.byExampleProblem()) return false
    const steps = state.result!.best!.steps
    this.closeByExample()
    this.insertSteps(state.after, steps)
    return true
  }

  /** Moves a step to another position (drag and drop in Applied Steps). */
  moveStep(id: string, to: number): void {
    const steps = [...this.state.draft.steps]
    const from = steps.findIndex((s) => s.id === id)
    if (from < 0) return
    const [step] = steps.splice(from, 1)
    const target = Math.max(0, Math.min(steps.length, to > from ? to - 1 : to))
    steps.splice(target, 0, step)
    this.change({ ...this.state.draft, steps }, target)
  }

  select(index: number): void {
    if (index === this.state.selected) return
    this.set({ selected: index, columns: [] })
    void this.refreshPreview(false)
  }

  selectColumns(columns: string[]): void {
    this.set({ columns })
  }

  openForm(form: StepFormRequest | null): void {
    this.set({ form })
  }

  openLoadDialog(open: boolean): void {
    this.set({ loadDialog: open })
  }

  // ------------------------------------------------------------ preview

  /** Runs the preview at the selected step; `fresh` reads the sources again. */
  async refreshPreview(fresh: boolean): Promise<void> {
    const seq = ++this.previewSeq
    this.set({ loading: true, rowCount: null, conversionErrors: null, mergeReport: null })
    try {
      const preview = await this.controller.preview(this.state.draft, this.state.selected, { fresh })
      if (seq !== this.previewSeq || this.closed) return
      const names = new Set(preview.columns.map((c) => c.name))
      this.set({ preview, loading: false, columns: this.state.columns.filter((c) => names.has(c)) })
      if (this.pendingByExample && !preview.error) {
        const { mode, columnIndex } = this.pendingByExample
        this.pendingByExample = null
        this.openByExampleWhenReady(mode, columnIndex)
      }
      // The row count and conversion errors come after the rows, so the preview is not held up.
      if (!preview.error) {
        const type = this.state.draft.steps[preview.at]?.type
        const [rowCount, conversionErrors, mergeReport] = await Promise.all([
          this.controller.count(preview.compiled, preview.at),
          type === 'changeType' ? this.controller.conversionErrors(preview.compiled, preview.at) : Promise.resolve(null),
          type === 'merge' ? reportMerge(this.controller, preview.compiled, preview.at) : Promise.resolve(null),
        ])
        if (seq === this.previewSeq && !this.closed) this.set({ rowCount, conversionErrors, mergeReport })
      }
    } catch (error) {
      if (seq === this.previewSeq && !this.closed) this.set({ loading: false, message: error instanceof Error ? error.message : String(error) })
    }
  }

  /** Distinct values of a column at the selected step (pivot values, filter suggestions). */
  async distinct(column: string): Promise<string[]> {
    const compiled = this.compiled
    if (!compiled) return []
    try {
      return await this.controller.distinctValues(compiled, this.state.selected, column, 1000)
    } catch {
      return []
    }
  }

  /**
   * What a merge would match with these settings, before it is added (or while its settings are
   * edited): the draft with the step in place, compiled and counted.
   */
  async previewMerge(body: Extract<StepBody, { type: 'merge' }>, stepId?: string): Promise<MergeReport | string> {
    const steps = [...this.state.draft.steps]
    const editing = stepId ? steps.findIndex((s) => s.id === stepId) : -1
    const at = editing >= 0 ? editing : this.state.selected + 1
    const trial = { ...body, id: stepId ?? '__trial' } as Step
    if (editing >= 0) steps[at] = trial
    else steps.splice(at, 0, trial)
    const query = { ...this.state.draft, steps: steps.slice(0, at + 1) }
    try {
      const compiled = await this.controller.compile(query)
      return await reportMerge(this.controller, compiled, at)
    } catch (error) {
      return error instanceof Error ? error.message : String(error)
    }
  }

  /**
   * Merge as New / Append as New from the editor: saves this query (the new one reads its
   * result), closes the editor and opens a new query on it with the merge or append form.
   */
  combineAsNew(kind: 'merge' | 'append'): boolean {
    const error = this.controller.save(this.state.draft)
    if (error) {
      this.set({ message: error })
      return false
    }
    const id = this.state.draft.id
    this.close()
    return combineAsNew(this.controller, kind, id) !== null
  }

  // ------------------------------------------------------------ finishing

  /** Saves the query and loads it (Close & Load). */
  async closeAndLoad(): Promise<boolean> {
    this.set({ busy: true, message: null })
    const error = await this.controller.closeAndLoad(this.state.draft)
    if (this.closed) return !error
    if (error) {
      // Saved but not loaded: the query exists now, so further edits update it.
      const saved = this.controller.get(this.state.draft.id)
      this.set({ busy: false, message: error, isNew: !saved })
      return false
    }
    this.close()
    return true
  }

  /** Saves without loading (keeps the editor open). */
  save(): boolean {
    const error = this.controller.save(this.state.draft)
    this.set({ message: error ?? 'Saved.', isNew: error ? this.state.isNew : false })
    return !error
  }

  close(): void {
    if (this.synthTimer) clearTimeout(this.synthTimer)
    this.closed = true
    this.listeners.clear()
    this.onClose()
  }
}
