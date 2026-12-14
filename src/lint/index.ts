/**
 * Formula linting as you type (Customise › Formulas › "Check formulas as I type").
 *
 *  - rules.ts: rule ids, names and severities (also read by the settings).
 *  - engine.ts: the pure linter: formula text + a view of the neighbouring cells ->
 *    problems with positions, messages and quick fixes.
 *  - context.ts: that view, built from Univer; the session's Ignore list.
 *  - runtime.ts (lazy): the cell editor / formula bar glue: wavy underline in the
 *    editor's text runs, the hint strip with Fix and Ignore.
 *
 * Only a key listener is installed at start-up; the runtime loads the first time `=`
 * is typed into the cell editor or formula bar while the setting is on.
 * `window.__lint` (dev builds): `load()`, `check()`, `problems()`.
 *
 * @returns a function that removes everything this installed.
 */
import type { FUniver, Univer } from '@univerjs/presets'
import { IEditorService } from '@univerjs/preset-sheets-core'
import { getUiSettings } from '../app/ui-settings'

type Controller = import('./runtime').FormulaLintController

export function installFormulaLint(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = engine.univer.__getInjector()
  let controller: Controller | null = null
  let loading: Promise<Controller> | null = null
  let disposed = false
  const load = (): Promise<Controller> => {
    loading ??= import('./runtime').then(({ FormulaLintController }) => {
      if (disposed) throw new Error('The spreadsheet was closed.')
      controller = new FormulaLintController(injector)
      return controller
    })
    return loading
  }
  const editingFormula = (): boolean => {
    try {
      const editor = injector.get(IEditorService).getFocusEditor()
      const id = editor?.getEditorId() ?? ''
      if (!id.includes('DOCS_NORMAL') && !id.includes('FORMULA_BAR')) return false
      return (editor?.getDocumentData().body?.dataStream ?? '').startsWith('=')
    } catch {
      return false
    }
  }
  const onKey = () => {
    if (controller || !getUiSettings().formulaLint || !editingFormula()) return
    void load().then((c) => c.schedule()).catch(() => {})
  }
  document.addEventListener('keyup', onKey, true)

  if (import.meta.env.DEV) {
    ;(window as unknown as { __lint?: unknown }).__lint = {
      load,
      check: async () => (await load()).check(),
      problems: () => controller?.problems() ?? [],
    }
  }

  return () => {
    disposed = true
    document.removeEventListener('keyup', onKey, true)
    controller?.dispose()
  }
}
