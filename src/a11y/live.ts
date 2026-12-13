/**
 * The grid's screen-reader voice: a visually hidden polite live region that says
 * the active cell's address, shown value and formula after the selection moves
 * (debounced, so holding an arrow key does not queue a sentence per cell).
 * Turned off with the "Announce the active cell" setting (settings.ts).
 *
 * Also used by the accessibility panel to announce results ("3 issues found").
 */
import type { FUniver, IDisposable } from '@univerjs/presets'
import { describeCell } from './announce'
import { onSettings, readSettings } from './settings'

const DELAY_MS = 250
const SELECTION_OPERATION = 'sheet.operation.set-selections'

export interface LiveRegion {
  /** Says a message now (politely, after what the reader is saying). */
  say(text: string): void
  /** What was last said, for tests. */
  last(): string
  dispose(): void
}

function region(id: string): HTMLElement {
  const existing = document.getElementById(id)
  if (existing) return existing
  const el = document.createElement('div')
  el.id = id
  el.className = 'sa-visually-hidden'
  el.setAttribute('aria-live', 'polite')
  el.setAttribute('aria-atomic', 'true')
  el.setAttribute('role', 'status')
  document.body.appendChild(el)
  return el
}

export function installLiveRegion(api: FUniver): LiveRegion {
  const el = region('sa-grid-live')
  let enabled = readSettings().announceCells
  let timer: ReturnType<typeof setTimeout> | null = null
  let lastSheet = ''
  let lastText = ''
  const disposables: IDisposable[] = []

  const say = (text: string) => {
    lastText = text
    // Changing the text node (not just re-setting the same text) makes readers speak a repeat too.
    el.textContent = ''
    requestAnimationFrame(() => {
      el.textContent = text
    })
  }

  const announce = () => {
    timer = null
    if (!enabled) return
    const fWorkbook = api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const selection = fSheet?.getSelection()
    const current = selection?.getCurrentCell()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fSheet || !range) return
    const row = current?.actualRow ?? range.startRow
    const column = current?.actualColumn ?? range.startColumn
    const cell = fSheet.getRange(row, column)
    const sheetName = fSheet.getSheetName()
    const merged = fSheet.getSheet().getMergedCell(row, column)
    const text = describeCell({
      row,
      column,
      display: cell.getDisplayValue() ?? '',
      formula: cell.getFormula() || '',
      selection: range,
      sheetName: sheetName !== lastSheet && lastSheet ? sheetName : undefined,
      merged: merged && (merged.endRow > merged.startRow || merged.endColumn > merged.startColumn) ? merged : null,
    })
    lastSheet = sheetName
    if (text !== lastText) say(text)
  }

  const schedule = () => {
    if (!enabled) return
    if (timer) clearTimeout(timer)
    timer = setTimeout(announce, DELAY_MS)
  }

  // Every selection change (keys, mouse, Name Box, code) goes through this operation.
  disposables.push(api.addEvent(api.Event.CommandExecuted, ({ id }) => {
    if (id === SELECTION_OPERATION) schedule()
  }))
  disposables.push(api.addEvent(api.Event.ActiveSheetChanged, schedule))
  const off = onSettings((settings) => {
    enabled = settings.announceCells
    if (!enabled) el.textContent = ''
  })

  return {
    say,
    last: () => lastText,
    dispose: () => {
      if (timer) clearTimeout(timer)
      off()
      disposables.forEach((d) => d.dispose())
      el.remove()
    },
  }
}
