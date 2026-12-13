/**
 * Smart suggestions: when a block of data is selected (a header row over at least
 * three rows), a small lightning button appears beside it with one-click actions,
 * each an existing command: Format as table (Univer's table), Insert recommended
 * chart, Create pivot, Add totals row, Analyse with AI. The button can be dismissed
 * for the workbook, and turned off altogether with View › Suggestions (which also
 * stops Flash Fill's automatic preview).
 *
 * @returns a function that removes everything this installed.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { Observable } from 'rxjs'
import { appActions } from '../app/documents'
import { columnName } from '../tools/shared/cells'
import { readGrid, runCommand, setCells, transaction, formulaCell, valueCell, type Target } from '../tools/shared/sheet'
import { analyseBlock, type BlockAnalysis, MAX_BLOCK_CELLS, totalsRow } from './logic'
import { dismissFor, isDismissed, onSuggestionsSetting, setSuggestionsEnabled, suggestionsEnabled } from './settings'
import './suggest.css'

const BUTTON_COMPONENT = 'sheet-suggestions-button'
const TOGGLE_COMMAND = 'suggestions.toggle'
const TOTALS_COMMAND = 'suggestions.add-totals-row'

interface Block {
  unitId: string
  sheetId: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  analysis: BlockAnalysis
}

type Engine = { univer: Univer; univerAPI: FUniver }

/** The workbook's key for "don't suggest here again": its document name. */
function workbookKey(univerAPI: FUniver): string {
  return appActions()?.info().name ?? univerAPI.getActiveWorkbook()?.getWorkbook().name ?? ''
}

function a1(range: Block['range']): string {
  return `${columnName(range.startColumn)}${range.startRow + 1}:${columnName(range.endColumn)}${range.endRow + 1}`
}

class Suggestions {
  block: Block | null = null
  private popup: IDisposable | null = null
  private timer: ReturnType<typeof setTimeout> | null = null
  private readonly listeners = new Set<() => void>()

  constructor(private readonly engine: Engine) {}

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  snapshot = () => this.block

  private emit() {
    this.listeners.forEach((listener) => listener())
  }

  schedule(): void {
    if (this.timer) clearTimeout(this.timer)
    this.hide()
    this.timer = setTimeout(() => {
      this.timer = null
      this.check()
    }, 350)
  }

  /** The selection as a data block (header row over three or more rows), or null. */
  selectionBlock(): Block | null {
    const api = this.engine.univerAPI
    const workbook = api.getActiveWorkbook()
    const fSheet = workbook?.getActiveSheet()
    const selection = workbook?.getActiveRange()?.getRange()
    if (!workbook || !fSheet || !selection) return null
    // Only a selection of several rows; a single cell is just navigation.
    if (selection.endRow - selection.startRow < 3) return null
    const sheet = fSheet.getSheet()
    const used = sheet.getCellMatrix().getDataRange()
    const range = { startRow: selection.startRow, endRow: Math.min(selection.endRow, used.endRow), startColumn: selection.startColumn, endColumn: Math.min(selection.endColumn, used.endColumn) }
    if (range.endRow - range.startRow < 3 || range.endColumn < range.startColumn) return null
    if ((range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1) > MAX_BLOCK_CELLS) return null
    const analysis = analyseBlock(readGrid(sheet, range))
    return analysis ? { unitId: workbook.getId(), sheetId: fSheet.getSheetId(), range, analysis } : null
  }

  /** Looks at the selection and shows the button when it is a data block. */
  check(): Block | null {
    const api = this.engine.univerAPI
    if (!suggestionsEnabled() || isDismissed(workbookKey(api))) return null
    const block = this.selectionBlock()
    if (!block) return null
    this.block = block
    const { endRow, endColumn } = block.range
    try {
      this.popup = api.getWorkbook(block.unitId)?.getSheetBySheetId(block.sheetId)?.getRange(endRow, endColumn).attachPopup({ componentKey: BUTTON_COMPONENT, direction: 'horizontal' }) ?? null
    } catch {
      this.popup = null
    }
    this.emit()
    return block
  }

  hide(): void {
    const popup = this.popup
    this.popup = null
    // Later, not inside whatever React render or command dispatch led here.
    if (popup) setTimeout(() => popup.dispose(), 0)
    if (this.block) {
      this.block = null
      this.emit()
    }
  }

  dismissForWorkbook(): void {
    dismissFor(workbookKey(this.engine.univerAPI))
    this.hide()
  }

  /** Selects the block, then runs a command that works on the selection. */
  private async onSelection(commandId: string, params?: object): Promise<boolean> {
    const block = this.block
    if (!block) return false
    const sheet = this.engine.univerAPI.getWorkbook(block.unitId)?.getSheetBySheetId(block.sheetId)
    if (!sheet) return false
    const { startRow, endRow, startColumn, endColumn } = block.range
    sheet.getRange(startRow, startColumn, endRow - startRow + 1, endColumn - startColumn + 1).activate()
    this.hide()
    return this.engine.univerAPI.executeCommand(commandId, params)
  }

  async run(action: 'table' | 'chart' | 'pivot' | 'totals' | 'ai'): Promise<void> {
    const block = this.block
    if (!block) return
    const api = this.engine.univerAPI
    try {
      if (action === 'table') {
        const ok = await this.onSelection('sheet.command.add-table', { unitId: block.unitId, subUnitId: block.sheetId, range: block.range })
        if (ok === false) api.showMessage({ content: 'These cells could not be made a table (they may overlap another table).', type: 'warning' as never })
      } else if (action === 'chart') await this.onSelection('sheet-chart.ribbon.recommended')
      else if (action === 'pivot') await this.onSelection('sheet-data.pivot')
      else if (action === 'ai') await this.onSelection('ai-assistant.analyse-range')
      else if (action === 'totals') await this.onSelection(TOTALS_COMMAND, { block })
    } catch (error) {
      api.showMessage({ content: `Could not do that: ${error instanceof Error ? error.message : String(error)}`, type: 'error' as never })
    }
  }

  dispose(): void {
    if (this.timer) clearTimeout(this.timer)
    this.hide()
  }
}

/** Adds a totals row under a block: one undo step (a row is inserted first if the row below is not empty). */
async function addTotalsRow(engine: Engine, block: Block): Promise<boolean> {
  const workbook = engine.univerAPI.getWorkbook(block.unitId)?.getWorkbook()
  const sheet = workbook?.getSheetBySheetId(block.sheetId)
  if (!workbook || !sheet) return false
  if (!block.analysis.numericColumns.length) {
    engine.univerAPI.showMessage({ content: 'There are no columns of numbers to total.', type: 'warning' as never })
    return false
  }
  const target: Target = { workbook, sheet, unitId: block.unitId, subUnitId: block.sheetId }
  const { startColumn, endColumn, endRow } = block.range
  const below = endRow + 1
  let occupied = false
  for (let c = startColumn; c <= endColumn; c++) {
    const value = sheet.getCellRaw(below, c)
    if (value && (value.v !== undefined && value.v !== null && value.v !== '' || value.f)) occupied = true
  }
  await transaction(engine, block.unitId, async () => {
    if (occupied || below >= sheet.getRowCount()) {
      await runCommand(engine, 'sheet.command.insert-row', {
        unitId: block.unitId,
        subUnitId: block.sheetId,
        // Direction 2 is "down": the new row takes its formats from the row above.
        direction: 2,
        range: { startRow: below, endRow: below, startColumn: 0, endColumn: sheet.getColumnCount() - 1 },
      })
    }
    const row: Record<number, ReturnType<typeof valueCell>> = {}
    for (const cell of totalsRow(block.analysis, block.range, columnName)) {
      const data = cell.formula ? formulaCell(cell.formula) : valueCell(cell.value ?? '')
      if (data) row[cell.column] = { ...data, s: { ...(typeof data.s === 'object' ? data.s : {}), bl: 1, bd: { t: { s: 1, cl: { rgb: '#000000' } } } } }
    }
    setCells(engine, target, { [below]: row })
  })
  engine.univerAPI.getWorkbook(block.unitId)?.getSheetBySheetId(block.sheetId)?.getRange(below, startColumn, 1, endColumn - startColumn + 1).activate()
  return true
}

const ACTIONS: Array<{ id: 'table' | 'chart' | 'pivot' | 'totals' | 'ai'; label: string; hint: string }> = [
  { id: 'table', label: 'Format as table', hint: 'Banded rows, filter buttons and a name for the range' },
  { id: 'chart', label: 'Insert recommended chart', hint: 'The chart type that suits this data' },
  { id: 'pivot', label: 'Create pivot', hint: 'Summarise the rows in a pivot table' },
  { id: 'totals', label: 'Add totals row', hint: 'SUBTOTAL of each column of numbers' },
  { id: 'ai', label: 'Analyse with AI', hint: 'Ask the assistant about this data' },
]

function SuggestionButton({ suggestions }: { suggestions: Suggestions }) {
  const block = useSyncExternalStore(suggestions.subscribe, suggestions.snapshot)
  const [open, setOpen] = useState(false)
  const box = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!open) return
    const close = (event: MouseEvent) => {
      if (box.current && !box.current.contains(event.target as Node)) setOpen(false)
    }
    const escape = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false)
    }
    window.addEventListener('mousedown', close, true)
    window.addEventListener('keydown', escape, true)
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('keydown', escape, true)
    }
  }, [open])
  if (!block) return null
  const noNumbers = !block.analysis.numericColumns.length
  return (
    <div className="sg-wrap" ref={box} onMouseDown={(event) => event.stopPropagation()}>
      <button type="button" className="sg-button" aria-haspopup="menu" aria-expanded={open} title={`Suggestions for ${a1(block.range)}`} onClick={() => setOpen((value) => !value)}>
        <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path d="M9 1.5L4 9h3.5L6.5 14.5 12 6.5H8.5z" fill="currentColor" /></svg>
      </button>
      {open && (
        <div className="sg-menu" role="menu" aria-label="Suggestions">
          <div className="sg-menu__title">{a1(block.range)}: {block.analysis.rows - 1} rows</div>
          {ACTIONS.map((action) => {
            const disabled = noNumbers && (action.id === 'totals' || action.id === 'chart')
            return (
              <button key={action.id} type="button" role="menuitem" className="sg-menu__item" disabled={disabled} title={action.hint} onClick={() => { setOpen(false); void suggestions.run(action.id) }}>
                {action.label}
              </button>
            )
          })}
          <div className="sg-menu__sep" role="separator" />
          <button type="button" role="menuitem" className="sg-menu__item sg-menu__item--quiet" onClick={() => { setOpen(false); suggestions.dismissForWorkbook() }}>Don’t suggest in this workbook</button>
          <button type="button" role="menuitem" className="sg-menu__item sg-menu__item--quiet" onClick={() => { setOpen(false); setSuggestionsEnabled(false) }}>Turn suggestions off</button>
        </div>
      )}
    </div>
  )
}

export function installSuggestions(engine: Engine): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const suggestions = new Suggestions(engine)
  disposables.push(univerAPI.registerComponent(BUTTON_COMPONENT, () => <SuggestionButton suggestions={suggestions} />))
  disposables.push(univerAPI.addEvent(univerAPI.Event.SelectionChanged, () => suggestions.schedule()))
  disposables.push(univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, () => suggestions.hide()))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, () => suggestions.hide()))
  disposables.push(univerAPI.addEvent(univerAPI.Event.SheetEditStarted, () => suggestions.hide()))
  disposables.push({ dispose: onSuggestionsSetting(() => { if (!suggestionsEnabled()) suggestions.hide() }) })

  const commands = injector.get(ICommandService)
  disposables.push(commands.registerCommand({
    id: TOGGLE_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      const on = !suggestionsEnabled()
      setSuggestionsEnabled(on)
      univerAPI.showMessage({ content: on ? 'Suggestions are on: select a block of data to see them.' : 'Suggestions are off.', type: 'info' as never, duration: 3000 })
      return true
    },
  }))
  disposables.push(commands.registerCommand({
    id: TOTALS_COMMAND,
    type: CommandType.COMMAND,
    handler: async (_accessor, params?: { block?: Block }) => {
      const block = params?.block ?? suggestions.selectionBlock()
      if (!block) {
        univerAPI.showMessage({ content: 'Select a block of data with a header row first.', type: 'warning' as never })
        return false
      }
      return addTotalsRow(engine, block)
    },
  }))
  const active$ = new Observable<boolean>((subscriber) => {
    subscriber.next(suggestionsEnabled())
    return onSuggestionsSetting(() => subscriber.next(suggestionsEnabled()))
  })
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.view': {
      'ribbon.view.suggestions': {
        order: 61,
        [TOGGLE_COMMAND]: {
          order: 0,
          menuItemFactory: () => ({ id: TOGGLE_COMMAND, type: MenuItemType.BUTTON, title: 'Suggestions', icon: 'suggest-icon', tooltip: 'Show a suggestions button beside a selected block of data, and preview Flash Fill while typing examples', activated$: active$ }),
        },
      },
    },
  })
  menusForTotals(injector)

  if (import.meta.env.DEV) (window as unknown as { __suggest?: unknown }).__suggest = suggestions

  return () => {
    suggestions.dispose()
    disposables.forEach((d) => d.dispose())
    if (import.meta.env.DEV) delete (window as unknown as { __suggest?: unknown }).__suggest
  }
}

/** "Add totals row" is also on the Data tab (and so in the command palette). */
function menusForTotals(injector: ReturnType<Univer['__getInjector']>): void {
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.tools': {
        [TOTALS_COMMAND]: { order: 5, menuItemFactory: () => ({ id: TOTALS_COMMAND, type: MenuItemType.BUTTON, title: 'Add Totals Row', tooltip: 'Add a row of SUBTOTALs under the selected block of data' }) },
      },
    },
  })
}
