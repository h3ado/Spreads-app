/**
 * Formula linting in the cell editor and the formula bar (lazy chunk; ./index.ts loads
 * it the first time a formula is typed).
 *
 * While a cell is being edited and its text starts with `=`, the text is linted 150 ms
 * after the last change (./engine.ts with the view from ./context.ts). Problems show
 * two ways:
 *  - a wavy underline under the offending part of the text, drawn by Univer's own
 *    document renderer: the editor is a Univer doc, and its text runs are replaced with
 *    `ReplaceTextRunsCommand` (the command Univer's formula highlighter uses for the
 *    reference colours) with `ul: { t: TextDecoration.WAVE }` added on the problem
 *    ranges. Univer rewrites the runs whenever the text changes, so the underline is
 *    put back after each lint. The runs are editor-only: a formula commits as `f`
 *    without rich text (Univer's getCellDataByInput), and cells formatted as text,
 *    whose rich text would be kept, never get an underline;
 *  - a strip under the editor (or under the formula bar when that is where the typing
 *    is) with the message, a Fix button when there is a quick fix, and Ignore (this rule,
 *    this cell, this session). The buttons act on mousedown with the default prevented,
 *    so the editor keeps focus and Enter still commits. Messages go in with textContent.
 *
 * Nothing is kept after the edit ends; committed cells are covered by the error-checking
 * triangles (src/audit/errors).
 */
import type { IDisposable, Injector, ITextRun, Workbook } from '@univerjs/presets'
import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, DOCS_NORMAL_EDITOR_UNIT_ID_KEY, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { IEditorBridgeService, IEditorService, ReplaceTextRunsCommand } from '@univerjs/preset-sheets-core'
import { getUiSettings, onUiSettings } from '../app/ui-settings'
import { type CellAddress, ignoreProblem, lintCell } from './context'
import { isOurs, underlinedRuns } from './decorate'
import type { LintProblem } from './engine'
import './lint.css'

const DEBOUNCE_MS = 150
const RICH_TEXT_MUTATION = 'doc.mutation.rich-text-editing'

type EditorLike = {
  getEditorId(): string
  getDocumentData(): { body?: { dataStream: string; textRuns?: ITextRun[] } }
  getSelectionRanges(): Array<{ startOffset: number; endOffset: number }>
  replaceText(text: string, ranges: false | Array<{ startOffset: number; endOffset: number; collapsed: boolean }>): void
  getBoundingClientRect?(): DOMRect
  focus?(): void
}

interface Shown {
  editorId: string
  at: CellAddress
  text: string
  problems: LintProblem[]
}

export class FormulaLintController {
  private timer: ReturnType<typeof setTimeout> | null = null
  private follow: ReturnType<typeof setInterval> | null = null
  private shown: Shown | null = null
  private readonly strip = document.createElement('div')
  private readonly message = document.createElement('span')
  private readonly more = document.createElement('span')
  private readonly fixButton = document.createElement('button')
  private readonly ignoreButton = document.createElement('button')
  private readonly disposables: IDisposable[] = []
  private readonly stopSettings: () => void
  private readonly onKey = () => this.schedule()
  private readonly onResize = () => this.place()

  constructor(private readonly injector: Injector) {
    this.strip.className = 'sa-lint'
    this.strip.setAttribute('role', 'region')
    this.strip.setAttribute('aria-label', 'Formula check')
    this.strip.dataset.saLint = ''
    const icon = document.createElement('span')
    icon.className = 'sa-lint__icon'
    icon.setAttribute('aria-hidden', 'true')
    this.message.className = 'sa-lint__message'
    this.message.setAttribute('role', 'status')
    this.message.setAttribute('aria-live', 'polite')
    this.more.className = 'sa-lint__more'
    for (const [button, label, action] of [[this.fixButton, 'Fix', () => this.applyFix()], [this.ignoreButton, 'Ignore', () => this.ignore()]] as const) {
      button.type = 'button'
      button.className = `sa-lint__button${button === this.fixButton ? ' sa-lint__button--primary' : ''}`
      button.textContent = label
      // Act before the editor loses focus, and keep it: Enter still commits afterwards.
      button.addEventListener('mousedown', (event) => {
        event.preventDefault()
        event.stopPropagation()
        action()
      })
      button.addEventListener('click', (event) => {
        // Keyboard activation (the mousedown above handles pointers).
        if (event.detail === 0) action()
      })
    }
    this.ignoreButton.title = 'Ignore this check for this cell until the page is reloaded'
    this.strip.append(icon, this.message, this.more, this.fixButton, this.ignoreButton)
    // Keep the grid from taking a pointer press on the strip as a click outside the editor.
    this.strip.addEventListener('pointerdown', (event) => event.stopPropagation())

    document.addEventListener('keyup', this.onKey, true)
    document.addEventListener('input', this.onKey, true)
    window.addEventListener('resize', this.onResize)
    const commands = injector.get(ICommandService)
    this.disposables.push(commands.onCommandExecuted((command) => {
      if (command.id !== RICH_TEXT_MUTATION) return
      const unitId = (command.params as { unitId?: string } | undefined)?.unitId ?? ''
      if (unitId.includes('DOCS_NORMAL') || unitId.includes('FORMULA_BAR')) this.schedule()
    }))
    const bridge = injector.get(IEditorBridgeService)
    const visible = bridge.visible$.subscribe((param) => {
      if (!param.visible) this.clear()
      else this.schedule()
    })
    this.disposables.push({ dispose: () => visible.unsubscribe() })
    this.stopSettings = onUiSettings((next, previous) => {
      if (!next.formulaLint) this.clear()
      else if (next.lintRulesOff !== previous.lintRulesOff || !previous.formulaLint) this.schedule()
    })
  }

  /** Lints again after the typing pauses. */
  schedule(delay = DEBOUNCE_MS): void {
    if (this.timer) clearTimeout(this.timer)
    this.timer = setTimeout(() => {
      this.timer = null
      this.check()
    }, delay)
  }

  private editor(): EditorLike | null {
    const service = this.injector.get(IEditorService)
    const focused = service.getFocusEditor() as unknown as EditorLike | null
    const id = focused?.getEditorId() ?? ''
    if (focused && (id.includes('DOCS_NORMAL') || id.includes('FORMULA_BAR'))) return focused
    return null
  }

  private cell(): CellAddress | null {
    const bridge = this.injector.get(IEditorBridgeService)
    if (!bridge.isVisible().visible) return null
    const state = bridge.getEditCellState()
    return state ? { unitId: state.unitId, sheetId: state.sheetId, row: state.row, column: state.column } : null
  }

  /** Lints the text being edited now and shows the result. */
  check(): LintProblem[] {
    const at = this.cell()
    const editor = this.editor()
    if (!at || !editor || !getUiSettings().formulaLint) {
      this.clear()
      return []
    }
    const text = (editor.getDocumentData().body?.dataStream ?? '').replace(/\r?\n$/, '')
    const caret = editor.getSelectionRanges()[0]?.endOffset
    const problems = text.startsWith('=') ? lintCell(this.injector, at, text, caret) : []
    const previous = this.shown
    this.shown = problems.length ? { editorId: editor.getEditorId(), at, text, problems } : null
    if (previous && previous.editorId !== editor.getEditorId()) this.decorate(previous.editorId, previous.text, [])
    this.decorate(editor.getEditorId(), text, problems, at)
    this.render(editor)
    return problems
  }

  /** What is shown now (tests, dev console). */
  problems(): LintProblem[] {
    return this.shown?.problems ?? []
  }

  private textFormatted(at: CellAddress): boolean {
    try {
      const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(at.unitId, UniverInstanceType.UNIVER_SHEET)
      const raw = workbook?.getSheetBySheetId(at.sheetId)?.getCellRaw(at.row, at.column)
      const style = raw ? workbook?.getStyles().getStyleByCell(raw) : null
      return style?.n?.pattern === '@'
    } catch {
      return true
    }
  }

  /** Puts the wavy underlines into the editor's text runs (or takes ours out). */
  private decorate(editorId: string, text: string, problems: LintProblem[], at?: CellAddress): void {
    if (at && problems.length && this.textFormatted(at)) problems = []
    const editor = this.injector.get(IEditorService).getEditor(editorId) as unknown as EditorLike | null
    const body = editor?.getDocumentData().body
    if (!editor || !body) return
    const current = body.dataStream.replace(/\r?\n$/, '')
    if (current !== text) return
    const runs = body.textRuns ?? []
    const next = underlinedRuns(text.length, runs, problems)
    const key = (list: readonly ITextRun[]) => JSON.stringify(list.filter(isOurs).map((run) => [run.st, run.ed, run.ts?.ul?.cl?.rgb]))
    if (key(runs) === key(next)) return
    try {
      this.injector.get(ICommandService).syncExecuteCommand(ReplaceTextRunsCommand.id, { unitId: editorId, body: { dataStream: text, textRuns: next } })
    } catch {
      // The underline is a nicety; the strip still shows the problem.
    }
  }

  private render(editor: EditorLike): void {
    const shown = this.shown
    if (!shown) {
      this.stopFollowing()
      this.strip.remove()
      return
    }
    const [first] = shown.problems
    this.strip.dataset.severity = first.severity
    this.strip.dataset.rule = first.rule
    this.message.textContent = first.message
    this.more.textContent = shown.problems.length > 1 ? `+${shown.problems.length - 1} more` : ''
    this.more.title = shown.problems.slice(1).map((p) => p.message).join('\n')
    this.fixButton.hidden = !first.fix
    this.fixButton.textContent = first.fix ? first.fix.label : 'Fix'
    this.fixButton.title = first.fix ? `Change the formula to ${first.fix.text}` : ''
    if (!this.strip.isConnected) document.body.appendChild(this.strip)
    this.place(editor)
    // Univer's popups come and go with the caret; keep out of their way while shown.
    this.follow ??= setInterval(() => this.place(), 200)
  }

  /** Under the editor that is being typed in: the cell editor, or the formula bar. */
  private place(editor: EditorLike | null = this.editor()): void {
    if (!this.strip.isConnected) return
    const id = editor?.getEditorId() ?? this.shown?.editorId ?? ''
    let rect: DOMRect | null = null
    if (id.includes('FORMULA_BAR')) rect = document.querySelector('[data-u-comp="formula-bar"]')?.getBoundingClientRect() ?? null
    if (!rect || (!rect.width && !rect.height)) rect = document.querySelector('[data-u-comp="editor"]')?.getBoundingClientRect() ?? null
    if ((!rect || (!rect.width && !rect.height)) && editor?.getBoundingClientRect) rect = editor.getBoundingClientRect()
    const width = Math.min(560, window.innerWidth - 8)
    const left = rect ? Math.max(4, Math.min(window.innerWidth - width - 4, rect.left)) : 4
    const height = this.strip.offsetHeight || 32
    let top = rect ? rect.bottom + 4 : 4
    if (rect) {
      // Univer's own popups under the editor (function list, argument help) keep their place:
      // the strip goes above the editor, or below them when there is no room above.
      const below = { top: rect.bottom, bottom: rect.bottom + height + 8, left, right: left + width }
      const popups = [...document.querySelectorAll<HTMLElement>('[data-u-comp="rect-popup"], .sa-tableref')]
        .map((el) => el.getBoundingClientRect())
        .filter((box) => box.width > 0 && box.height > 0 && box.top < below.bottom && box.bottom > below.top - 2 && box.left < below.right && box.right > below.left)
      if (popups.length) top = rect.top - height - 4 >= 4 ? rect.top - height - 4 : Math.max(...popups.map((box) => box.bottom)) + 4
      if (top + height > window.innerHeight - 4) top = Math.max(4, rect.top - height - 4)
    }
    this.strip.style.left = `${left}px`
    this.strip.style.top = `${top}px`
    this.strip.style.maxWidth = `${width}px`
  }

  /** Replaces the editing text with the first problem's fix; the caret goes to the end. */
  applyFix(): boolean {
    const shown = this.shown
    const fix = shown?.problems[0]?.fix
    const editor = shown && this.injector.get(IEditorService).getEditor(shown.editorId) as unknown as EditorLike | null
    if (!shown || !fix || !editor) return false
    const caret = fix.text.length
    // The cell editor's text is what Enter commits, and replacing a document's text sends no
    // mutation for Univer to mirror, so the counterpart editor is given the same text.
    const service = this.injector.get(IEditorService)
    const counterpart = (shown.editorId.includes('FORMULA_BAR') ? service.getEditor(DOCS_NORMAL_EDITOR_UNIT_ID_KEY) : service.getEditor(DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY)) as unknown as EditorLike | null
    counterpart?.replaceText(fix.text, false)
    editor.replaceText(fix.text, [{ startOffset: caret, endOffset: caret, collapsed: true }])
    editor.focus?.()
    this.schedule(0)
    return true
  }

  /** Quiets the first problem's rule for this cell until reload. */
  ignore(): void {
    const shown = this.shown
    const problem = shown?.problems[0]
    if (!shown || !problem) return
    ignoreProblem(shown.at, problem)
    this.check()
  }

  private stopFollowing(): void {
    if (this.follow) clearInterval(this.follow)
    this.follow = null
  }

  clear(): void {
    if (this.timer) clearTimeout(this.timer)
    this.timer = null
    const shown = this.shown
    this.shown = null
    this.stopFollowing()
    this.strip.remove()
    if (shown) this.decorate(shown.editorId, shown.text, [])
  }

  dispose(): void {
    this.clear()
    this.disposables.forEach((d) => d.dispose())
    this.stopSettings()
    document.removeEventListener('keyup', this.onKey, true)
    document.removeEventListener('input', this.onKey, true)
    window.removeEventListener('resize', this.onResize)
  }
}
