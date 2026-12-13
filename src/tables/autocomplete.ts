/**
 * Formula entry help for structured references: typing `Table1[` (or `[` / `[@` in a
 * table) in the cell editor or the formula bar lists the table's columns and the
 * specials (#All, #Data, #Headers, #Totals, #This Row, @). Univer 1.6.3's formula
 * autocomplete covers functions and defined names only and has no extension point
 * for this, so this is a small list of its own beside the editor, like the
 * @mention list (src/collab/mentions.ts). Arrow keys move, Enter or Tab picks,
 * Escape closes: shortcuts registered above Univer's own while the list is open.
 *
 * Lazy chunk: index.ts loads it the first time `[` is typed in a formula.
 */
import type { FUniver, IDisposable, Injector } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { IEditorService, IShortcutService, KeyCode } from '@univerjs/preset-sheets-core'
import { tableLayout } from './layout'
import { type Completion, completionAt, completionsFor, type CompletionContext, findTable, tableAt, type TableInfo } from './structured-refs'
import './tables.css'

const PICK = 'tables.operation.complete-pick'
const NEXT = 'tables.operation.complete-next'
const PREVIOUS = 'tables.operation.complete-previous'
const CLOSE = 'tables.operation.complete-close'

interface Open {
  editorId: string
  place: CompletionContext
  items: Completion[]
  index: number
}

type EditorLike = {
  getEditorId(): string
  getDocumentData(): { body?: { dataStream: string } }
  getSelectionRanges(): Array<{ startOffset: number; endOffset: number; collapsed?: boolean }>
  replaceText(text: string, ranges: Array<{ startOffset: number; endOffset: number; collapsed: boolean }>): void
  focus?(): void
}

export class TableRefAutocomplete {
  private readonly popup = document.createElement('div')
  private open: Open | null = null
  private readonly disposables: IDisposable[] = []
  private readonly onKeyUp = (event: KeyboardEvent) => {
    if (['ArrowUp', 'ArrowDown', 'Enter', 'Tab', 'Escape'].includes(event.key) && this.open) return
    this.check()
  }
  private readonly onInput = () => setTimeout(() => this.check(), 0)
  private readonly onPointer = (event: PointerEvent) => {
    if (!this.popup.contains(event.target as Node)) this.close()
  }

  constructor(private readonly injector: Injector, private readonly univerAPI: FUniver) {
    this.popup.className = 'sa-tableref'
    this.popup.setAttribute('role', 'listbox')
    this.popup.setAttribute('aria-label', 'Table columns and items')
    document.addEventListener('keyup', this.onKeyUp, true)
    document.addEventListener('input', this.onInput, true)
    document.addEventListener('pointerdown', this.onPointer, true)
    const commands = injector.get(ICommandService)
    const shortcuts = injector.get(IShortcutService)
    const isOpen = () => !!this.open
    const operation = (id: string, run: () => void) => commands.registerCommand({ id, type: CommandType.OPERATION, handler: () => (run(), true) })
    this.disposables.push(
      operation(PICK, () => this.open && this.pick(this.open.items[this.open.index])),
      operation(NEXT, () => this.move(1)),
      operation(PREVIOUS, () => this.move(-1)),
      operation(CLOSE, () => this.close()),
      shortcuts.registerShortcut({ id: PICK, binding: KeyCode.ENTER, priority: 10_000, preconditions: isOpen }),
      shortcuts.registerShortcut({ id: PICK, binding: KeyCode.TAB, priority: 10_000, preconditions: isOpen }),
      shortcuts.registerShortcut({ id: NEXT, binding: KeyCode.ARROW_DOWN, priority: 10_000, preconditions: isOpen }),
      shortcuts.registerShortcut({ id: PREVIOUS, binding: KeyCode.ARROW_UP, priority: 10_000, preconditions: isOpen }),
      shortcuts.registerShortcut({ id: CLOSE, binding: KeyCode.ESC, priority: 10_000, preconditions: isOpen }),
    )
  }

  private editor(): EditorLike | null {
    const editor = this.injector.get(IEditorService).getFocusEditor() as unknown as EditorLike | null
    const id = editor?.getEditorId() ?? ''
    return editor && (id.includes('DOCS_NORMAL') || id.includes('FORMULA_BAR')) ? editor : null
  }

  /** The table a reference without a name means: the one the edited cell is in. */
  private ownTable(): TableInfo | undefined {
    const workbook = this.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const range = workbook?.getActiveRange()
    if (!workbook || !sheet || !range) return undefined
    const tables = tableLayout().tables.filter((table) => table.unitId === workbook.getId())
    return tableAt({ tables }, sheet.getSheetName(), range.getRow(), range.getColumn())
  }

  check(): void {
    const editor = this.editor()
    if (!editor) return this.close()
    const text = (editor.getDocumentData().body?.dataStream ?? '').replace(/\r?\n$/, '')
    const range = editor.getSelectionRanges()[0]
    if (!range || range.startOffset !== range.endOffset) return this.close()
    const place = completionAt(text, range.startOffset)
    if (!place) return this.close()
    const workbook = this.univerAPI.getActiveWorkbook()
    const tables = tableLayout().tables.filter((table) => !workbook || table.unitId === workbook.getId())
    const table = place.table ? findTable({ tables }, place.table) : this.ownTable()
    if (!table) return this.close()
    const items = completionsFor(table, place).slice(0, 12)
    if (!items.length) return this.close()
    const index = this.open && this.open.editorId === editor.getEditorId() ? Math.min(this.open.index, items.length - 1) : 0
    this.open = { editorId: editor.getEditorId(), place, items, index }
    this.render()
  }

  private move(step: number): void {
    if (!this.open) return
    this.open.index = (this.open.index + step + this.open.items.length) % this.open.items.length
    this.render()
  }

  /** Replaces what was typed of the item with the item. */
  pick(item: Completion | undefined): void {
    const open = this.open
    const editor = this.editor()
    this.close()
    if (!open || !item || !editor || editor.getEditorId() !== open.editorId) return
    const text = (editor.getDocumentData().body?.dataStream ?? '').replace(/\r?\n$/, '')
    const end = open.place.from + open.place.query.length
    // A closing bracket already there (typed ahead) is not doubled.
    let insert = item.insert
    if (insert.endsWith(']') && text[end] === ']') insert = insert.slice(0, -1)
    const next = text.slice(0, open.place.from) + insert + text.slice(end)
    const caret = open.place.from + insert.length + (insert !== item.insert ? 1 : 0)
    editor.replaceText(next, [{ startOffset: caret, endOffset: caret, collapsed: true }])
    editor.focus?.()
    // `@` leads on to the columns.
    if (item.insert === '@') setTimeout(() => this.check(), 0)
  }

  private render(): void {
    const open = this.open
    if (!open) return
    this.popup.replaceChildren(...open.items.map((item, i) => {
      const button = document.createElement('button')
      button.type = 'button'
      button.className = `sa-tableref__item${i === open.index ? ' sa-tableref__item--active' : ''}${item.kind === 'special' ? ' sa-tableref__item--special' : ''}`
      button.setAttribute('role', 'option')
      button.setAttribute('aria-selected', String(i === open.index))
      button.textContent = item.label
      button.addEventListener('mousedown', (event) => {
        event.preventDefault()
        this.pick(item)
      })
      return button
    }))
    if (!this.popup.isConnected) document.body.appendChild(this.popup)
    // Under the caret when the browser can say where it is, else under the focused editor.
    const selection = window.getSelection()
    let rect: DOMRect | null = null
    if (selection && selection.rangeCount) {
      const box = selection.getRangeAt(0).getBoundingClientRect()
      if (box.width || box.height || box.left) rect = box
    }
    if (!rect) {
      const host = document.querySelector<HTMLElement>('[data-u-comp="editor"]:focus-within, .univer-editor-container, [class*="cell-editor"]')
      rect = host?.getBoundingClientRect() ?? null
    }
    const x = rect ? Math.min(window.innerWidth - 220, rect.left) : window.innerWidth / 2
    const y = rect ? Math.min(window.innerHeight - 26 * open.items.length - 10, rect.bottom + 4) : window.innerHeight / 3
    this.popup.style.left = `${Math.max(4, x)}px`
    this.popup.style.top = `${Math.max(4, y)}px`
  }

  close(): void {
    this.open = null
    this.popup.remove()
  }

  isOpen(): boolean {
    return !!this.open
  }

  /** What the list offers now (tests). */
  items(): string[] {
    return this.open?.items.map((item) => item.label) ?? []
  }

  dispose(): void {
    this.close()
    this.disposables.forEach((d) => d.dispose())
    document.removeEventListener('keyup', this.onKeyUp, true)
    document.removeEventListener('input', this.onInput, true)
    document.removeEventListener('pointerdown', this.onPointer, true)
  }
}
