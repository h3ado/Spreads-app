/**
 * Text set into the cell editor from outside the page: macOS accessibility setting the value of the
 * grid's hidden editor (AXValue on the element labelled "Sheet grid"), some dictation, text
 * replacement and similar assistive tools.
 *
 * Univer 1.6.3 (`@univerjs/docs-ui` `_initInputEvents`) builds edits only from `input` events and
 * their `data`. Such tools change the editor's DOM text and send either an `input` event with no
 * `data` (inputType `insertReplacementText` and the like) or no event at all, so the text never
 * reached the cell: Univer emptied the DOM (or left it stray) and did nothing.
 *
 * This watches the grid editor and the formula bar editor (an `input` listener in the capture
 * phase, plus a MutationObserver on the editor's text) and, for text Univer did not handle, goes
 * through the same commands typing uses:
 * - not editing: `SetCellEditVisibleOperation` (keyboard, as a typed first key) on the active cell,
 *   then the docs `InsertTextCommand` into the cell editor's document;
 * - already editing (or in the formula bar, which opens the edit on focus): `InsertTextCommand`
 *   replacing the whole edit, since the tool set the field's whole value.
 * Committing (Enter/Tab), undo, protection, validation and collaboration are then Univer's own.
 * Stray DOM text is cleared afterwards, as Univer does after each input.
 *
 * Left alone: typing (input with data), IME composition, paste/cut/drop, undo/redo, deletions,
 * Enter/Tab, and bare DOM changes within a moment of a key or clipboard event (Univer handles those).
 *
 * The decision is the pure `isUnhandledText` (tested in tests/a11y/external-input.test.ts).
 * `window.__externalInput` (dev builds): `editText()`, `handled()`.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, DOCS_NORMAL_EDITOR_UNIT_ID_KEY, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import type { DocumentDataModel } from '@univerjs/presets'
import { DeviceInputEventType, IEditorBridgeService, InsertTextCommand, SetCellEditVisibleOperation } from '@univerjs/preset-sheets-core'

export const GRID_EDITOR_ID = `__editor_${DOCS_NORMAL_EDITOR_UNIT_ID_KEY}`
export const BAR_EDITOR_ID = `__editor_${DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY}`

/** How long after a key, paste, cut or drop event a text change is taken to be Univer's own. */
export const KEY_GRACE_MS = 50

/** Input types Univer (or the browser) already handles, or that are not new text. */
const HANDLED_INPUT = /^(delete|history|format|insertFromPaste|insertFromDrop|insertFromYank|insertParagraph|insertLineBreak|insertCompositionText|insertTranspose)/

/** What was seen on an editor: an `input` event or a DOM text change. */
export interface EditorSignal {
  source: 'input' | 'mutation'
  /** The editor's DOM text at that moment. */
  text: string
  /** The input event's `data` (input only). */
  data?: string | null
  /** The input event's `inputType` (input only). */
  inputType?: string
  /** An IME composition is open on the editor. */
  composing: boolean
  /** Milliseconds since the last keydown, beforeinput with data, paste, cut or drop on the editors. */
  msSinceKey: number
}

/** The text without line ends and zero-width characters (what Univer's empty editor may hold). */
export function meaningfulText(text: string): string {
  return text.replace(/[\r\n\u200b\u200c\u200d\ufeff]/g, '')
}

/** True when the editor holds text that Univer did not take in, so it must be applied here. */
export function isUnhandledText(signal: EditorSignal): boolean {
  if (signal.composing) return false
  if (!meaningfulText(signal.text)) return false
  if (signal.source === 'input') {
    // Typing always carries data; a data-less input of a new-text type is never Univer's, even right after a key.
    if (signal.data) return false
    return !(signal.inputType && HANDLED_INPUT.test(signal.inputType))
  }
  // A bare DOM change right after a key, paste, cut or drop is that event's own text in flight.
  return signal.msSinceKey >= KEY_GRACE_MS
}

type EditorKind = 'grid' | 'bar'

function kindOf(target: EventTarget | null): EditorKind | null {
  if (!(target instanceof HTMLElement)) return null
  if (target.id === GRID_EDITOR_ID) return 'grid'
  if (target.id === BAR_EDITOR_ID) return 'bar'
  return null
}

export function installExternalInput(engine: { univer: Univer; univerAPI: FUniver }, doc: Document = document): () => void {
  const injector = engine.univer.__getInjector()
  // Resolved on use: accessibility is installed before the sheets UI plugin registers its services.
  const commands = { syncExecuteCommand: (id: string, params?: object) => injector.get(ICommandService).syncExecuteCommand(id, params) }
  const instances = { getUnit: <T>(id: string, type: UniverInstanceType) => injector.get(IUniverInstanceService).getUnit(id, type) as T | null }
  const bridge = { isVisible: () => injector.get(IEditorBridgeService).isVisible() }

  let lastKey = -Infinity
  let composing = false
  let handled = 0
  const timers = new Set<ReturnType<typeof setTimeout>>()
  const observed = new WeakSet<HTMLElement>()
  const observer = new MutationObserver((records) => {
    const targets = new Set<HTMLElement>()
    for (const r of records) {
      const el = (r.target instanceof HTMLElement ? r.target : r.target.parentElement)?.closest<HTMLElement>(`#${GRID_EDITOR_ID}, #${BAR_EDITOR_ID}`)
      if (el) targets.add(el)
    }
    // After the events of this change have run (Univer empties the editor when it takes text in).
    for (const el of targets) later(() => check(el, { source: 'mutation' }), KEY_GRACE_MS)
  })

  const later = (fn: () => void, ms = 0) => {
    const t = setTimeout(() => {
      timers.delete(t)
      fn()
    }, ms)
    timers.add(t)
  }
  const now = () => performance.now()

  const watch = (el: HTMLElement | null) => {
    if (!el || observed.has(el)) return
    observed.add(el)
    observer.observe(el, { characterData: true, childList: true, subtree: true })
  }
  const watchAll = () => {
    watch(doc.getElementById(GRID_EDITOR_ID))
    watch(doc.getElementById(BAR_EDITOR_ID))
  }

  const editorDoc = (unitId: string) => instances.getUnit<DocumentDataModel>(unitId, UniverInstanceType.UNIVER_DOC)
  const editText = (unitId = DOCS_NORMAL_EDITOR_UNIT_ID_KEY) => (editorDoc(unitId)?.getBody()?.dataStream ?? '').replace(/\r\n$/, '')

  /** Replaces the whole text of an editor document through the docs insert command (one edit, like typing). */
  const replaceEdit = (unitId: string, text: string): boolean => {
    const length = editText(unitId).length
    return commands.syncExecuteCommand(InsertTextCommand.id, {
      unitId,
      body: { dataStream: text },
      range: length > 0 ? { startOffset: 0, endOffset: length, collapsed: false } : { startOffset: 0, endOffset: 0, collapsed: true },
      segmentId: '',
      textRanges: [{ startOffset: text.length, endOffset: text.length, collapsed: true }],
    })
  }

  const apply = (kind: EditorKind, text: string): boolean => {
    const workbook = engine.univerAPI.getActiveWorkbook()
    if (!workbook) return false
    if (kind === 'bar') {
      if (!bridge.isVisible().visible) {
        commands.syncExecuteCommand(SetCellEditVisibleOperation.id, { visible: true, eventType: DeviceInputEventType.PointerDown, unitId: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY })
        if (!bridge.isVisible().visible) return false
      }
      return replaceEdit(DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, text)
    }
    if (!bridge.isVisible().visible) {
      // As a typed first key: opens the editor on the active cell, emptied (type-to-replace).
      const opened = commands.syncExecuteCommand(SetCellEditVisibleOperation.id, { visible: true, eventType: DeviceInputEventType.Keyboard, unitId: workbook.getId(), initialValue: text })
      if (!opened || !bridge.isVisible().visible) return false
    }
    return replaceEdit(DOCS_NORMAL_EDITOR_UNIT_ID_KEY, text)
  }

  const check = (el: HTMLElement, seen: Pick<EditorSignal, 'source' | 'data' | 'inputType'>, text = el.textContent ?? '') => {
    const kind = kindOf(el)
    if (!kind || !el.isConnected) return
    if (!isUnhandledText({ ...seen, text, composing, msSinceKey: now() - lastKey })) return
    const value = meaningfulText(text)
    // The DOM and Univer's model agree again: Univer keeps its editors' DOM empty between inputs.
    if (el.textContent) el.textContent = ''
    try {
      if (apply(kind, value)) handled++
    } catch (error) {
      console.warn('[a11y] text set from outside the page was not applied', error)
    }
  }

  const onKey = (e: Event) => {
    if (kindOf(e.target)) lastKey = now()
  }
  const onBeforeInput = (e: Event) => {
    if (kindOf(e.target) && (e as InputEvent).data) lastKey = now()
  }
  const onInput = (e: Event) => {
    const el = e.target as HTMLElement
    if (!kindOf(el)) return
    const { data, inputType } = e as InputEvent
    // Read now, before Univer's own listener empties the editor; act once Univer has finished.
    const text = el.textContent ?? ''
    later(() => check(el, { source: 'input', data, inputType }, text))
  }
  const onCompositionStart = (e: Event) => {
    if (kindOf(e.target)) composing = true
  }
  const onCompositionEnd = (e: Event) => {
    if (!kindOf(e.target)) return
    composing = false
    lastKey = now()
  }
  const onFocus = (e: Event) => {
    if (kindOf(e.target)) watch(e.target as HTMLElement)
  }

  const listeners: Array<[string, (e: Event) => void]> = [
    ['keydown', onKey],
    ['paste', onKey],
    ['cut', onKey],
    ['drop', onKey],
    ['beforeinput', onBeforeInput],
    ['input', onInput],
    ['compositionstart', onCompositionStart],
    ['compositionend', onCompositionEnd],
    ['focusin', onFocus],
  ]
  for (const [type, fn] of listeners) doc.addEventListener(type, fn, true)
  watchAll()
  // The editors are created after the grid mounts; catch them without waiting for focus.
  const startup = setInterval(() => {
    watchAll()
    if (doc.getElementById(GRID_EDITOR_ID) && doc.getElementById(BAR_EDITOR_ID)) clearInterval(startup)
  }, 500)

  if (import.meta.env.DEV) {
    ;(window as unknown as { __externalInput?: unknown }).__externalInput = {
      editText: (unitId?: string) => editText(unitId),
      handled: () => handled,
    }
  }

  return () => {
    clearInterval(startup)
    for (const [type, fn] of listeners) doc.removeEventListener(type, fn, true)
    observer.disconnect()
    for (const t of timers) clearTimeout(t)
    timers.clear()
  }
}
