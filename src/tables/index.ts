/**
 * Excel structured references to tables (`=SUM(Table1[Sales])`, `=[@Qty]*[@Price]`,
 * `=Table1[[#Totals],[Sales]]`) on top of Univer's open-source tables
 * (@univerjs/preset-sheets-table).
 *
 *  - structured-refs.ts: the pure parser, the rewrite to A1 references, and the text
 *    edits for renames and for files (xlsx stores `[#This Row]`, cells show `@`).
 *  - rewrite.ts + engine.ts: the first step of the engine-only rewrite
 *    (src/functions/rewrite.ts), on both threads; the cell keeps what was typed.
 *  - layout.ts: where the tables are, on both threads (the worker gets a copy).
 *  - controller.ts: keeps the layout current and recalculates, rewrites formulas
 *    when a table or column is renamed, calculated columns (calculated.ts).
 *  - autocomplete.ts (lazy): column names and specials after `Table1[` in the editor.
 *  - auto-expand.ts + auto-expand-ui.tsx: typing below or beside a table grows it (AutoExpand),
 *    with an AutoCorrect button to undo that or turn it off.
 *
 * `window.__tables` (dev builds): `layout()`, `controller`, `autocomplete()`.
 *
 * @returns a function that removes everything this installed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { IEditorService } from '@univerjs/preset-sheets-core'
import { installAutoExpandButton } from './auto-expand-ui'
import { TablesController } from './controller'
import { setTableLayout, tableLayout } from './layout'

type Autocomplete = import('./autocomplete').TableRefAutocomplete

export function installTables(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  // Univer's table plugin registers its services when the units start, after the install functions run.
  let controller: TablesController | null = null
  const start = () => {
    if (controller) return
    try {
      controller = new TablesController(injector, engine.univerAPI)
    } catch {
      // Not registered yet: the next lifecycle stage tries again.
    }
  }
  start()
  const lifecycle = engine.univerAPI.addEvent(engine.univerAPI.Event.LifeCycleChanged, start)
  // AutoExpand's AutoCorrect button (auto-expand.ts, auto-expand-ui.tsx).
  const autoExpand = installAutoExpandButton(engine.univerAPI, injector.get(ICommandService), () => controller)

  // Formula entry help: loaded the first time `[` is typed into a formula.
  let autocomplete: Autocomplete | null = null
  let loading: Promise<Autocomplete> | null = null
  let disposed = false
  const load = (): Promise<Autocomplete> => {
    loading ??= import('./autocomplete').then(({ TableRefAutocomplete }) => {
      if (disposed) throw new Error('The spreadsheet was closed.')
      autocomplete = new TableRefAutocomplete(injector, engine.univerAPI)
      return autocomplete
    })
    return loading
  }
  const onKey = (event: KeyboardEvent) => {
    if (autocomplete || (event.key !== '[' && event.key !== '@')) return
    if (!tableLayout().tables.length) return
    try {
      const id = injector.get(IEditorService).getFocusEditor()?.getEditorId() ?? ''
      if (!id.includes('DOCS_NORMAL') && !id.includes('FORMULA_BAR')) return
    } catch {
      return
    }
    void load().then((list) => setTimeout(() => list.check(), 0)).catch(() => {})
  }
  document.addEventListener('keyup', onKey, true)

  if (import.meta.env.DEV) {
    ;(window as unknown as { __tables?: unknown }).__tables = {
      layout: () => tableLayout(),
      controller: () => controller,
      autocomplete: load,
    }
  }

  return () => {
    disposed = true
    document.removeEventListener('keyup', onKey, true)
    autocomplete?.dispose()
    lifecycle.dispose()
    autoExpand.dispose()
    controller?.dispose()
    setTableLayout({ tables: [], sheets: {} })
  }
}
