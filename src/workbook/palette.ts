/**
 * What the command palette lists: every ribbon command (read from Univer's
 * menu registry, so every feature's tab is included), the app's own actions,
 * sheets, defined names, functions, and recent documents. Collected each time
 * the palette opens.
 */
import { IDescriptionService } from '@univerjs/engine-formula'
import { IMenuManagerService, IShortcutService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { Injector } from '@univerjs/presets'
import { ICommandService, IConfigService, LocaleService } from '@univerjs/presets'
import type { Engine } from './controller'

export type PaletteKind = 'Command' | 'App' | 'Sheet' | 'Name' | 'Function' | 'Recent'

export interface PaletteItem {
  id: string
  kind: PaletteKind
  title: string
  /** Where it lives (ribbon tab > group), or a description. */
  detail?: string
  shortcut?: string | null
  run(): void
}

interface MenuNode {
  key: string
  title?: string
  item?: { id: string; commandId?: string; title?: string; tooltip?: string; type: MenuItemType; params?: unknown; hidden$?: unknown }
  children?: MenuNode[]
}

/** Every button reachable from the ribbon (dropdown entries included), with its tab and group. */
export function ribbonCommands(injector: Injector): Array<{ commandId: string; title: string; path: string; params?: unknown }> {
  const menus = injector.get(IMenuManagerService)
  const locale = injector.get(LocaleService)
  const commands = injector.get(ICommandService)
  const t = (key: string | undefined) => {
    if (!key) return ''
    const text = locale.t(key)
    return typeof text === 'string' ? text : key
  }
  const out: Array<{ commandId: string; title: string; path: string; params?: unknown }> = []
  const seen = new Map<string, number>()
  const walk = (nodes: MenuNode[], path: string[]) => {
    for (const node of nodes) {
      const item = node.item
      const label = t(item?.title) || t(node.title) || ''
      if (item && (item.type === MenuItemType.BUTTON || item.type === MenuItemType.SELECTOR || item.type === MenuItemType.BUTTON_SELECTOR)) {
        const commandId = item.commandId ?? item.id
        const title = label || t(item.tooltip)
        const params = typeof item.params === 'function' ? undefined : item.params
        // One entry per visible button (the grid and the cell editor each have a Bold, for example).
        const key = `${title}|${path.join('>')}`
        // doc.* items belong to Univer's document editor and are hidden in a spreadsheet.
        if (title.trim() && commands.hasCommand(commandId) && !commandId.startsWith('doc.')) {
          const entry = { commandId, title, path: path.filter(Boolean).join(' › '), params }
          const at = seen.get(key)
          // Prefer the grid's command over the cell editor's (doc.*) for the same button.
          if (at === undefined) {
            seen.set(key, out.length)
            out.push(entry)
          } else if (out[at].commandId.startsWith('doc.') && !commandId.startsWith('doc.')) out[at] = entry
        }
      }
      if (node.children?.length) walk(node.children, item && item.type === MenuItemType.SUBITEMS ? [...path, label] : node.title ? [...path, t(node.title)] : path)
    }
  }
  // The Excel ribbon gives many buttons short names through Univer's menu config
  // (src/univer/ribbon-layout.ts); the palette lists their full names, so it reads the menu with
  // the names left out of that config. Nothing listens to the menu config itself; the ribbon
  // redraws only on menu changes, so the swap is not seen.
  const config = injector.get(IConfigService)
  const menuConfig = config.getConfig<Record<string, Record<string, unknown>>>('menu')
  if (menuConfig) config.setConfig('menu', withoutTitles(menuConfig))
  try {
    walk(menus.getMenuByPositionKey('ribbon') as unknown as MenuNode[], [])
  } finally {
    if (menuConfig) config.setConfig('menu', menuConfig)
  }
  return out
}

function withoutTitles(config: Record<string, Record<string, unknown>>): Record<string, Record<string, unknown>> {
  return Object.fromEntries(Object.entries(config).map(([key, value]) => {
    if (!value || typeof value !== 'object' || !('title' in value)) return [key, value]
    const { title: _title, ...rest } = value
    return [key, rest]
  }))
}

export function functionNames(injector: Injector): Array<{ name: string; abstract: string }> {
  try {
    const locale = injector.get(LocaleService)
    const descriptions = injector.get(IDescriptionService).getDescriptions()
    return [...descriptions.values()].map((info) => {
      const abstract = info.abstract ? locale.t(info.abstract) : ''
      return { name: String(info.functionName), abstract: typeof abstract === 'string' && abstract !== info.abstract ? abstract : '' }
    }).sort((a, b) => a.name.localeCompare(b.name))
  } catch {
    return []
  }
}

export function shortcutOf(injector: Injector, commandId: string): string | null {
  try {
    return injector.get(IShortcutService).getShortcutDisplayOfCommand(commandId)
  } catch {
    return null
  }
}

/** Sheets, defined names and functions of the active workbook as palette items. */
export function workbookItems(engine: Engine, injector: Injector): PaletteItem[] {
  const fWorkbook = engine.univerAPI.getActiveWorkbook()
  if (!fWorkbook) return []
  const items: PaletteItem[] = []
  for (const fSheet of fWorkbook.getSheets()) {
    const name = fSheet.getSheetName()
    items.push({ id: `sheet:${fSheet.getSheetId()}`, kind: 'Sheet', title: `Go to sheet: ${name}`, detail: fSheet.isSheetHidden() ? 'hidden' : undefined, run: () => {
      if (fSheet.isSheetHidden()) fSheet.showSheet()
      fWorkbook.setActiveSheet(fSheet)
    } })
  }
  for (const defined of fWorkbook.getDefinedNames()) {
    const name = defined.getName()
    const ref = defined.getFormulaOrRefString()
    items.push({ id: `name:${name}`, kind: 'Name', title: name, detail: ref, run: () => goToReference(engine, ref.replace(/^=/, '')) })
  }
  for (const fn of functionNames(injector)) {
    items.push({ id: `fn:${fn.name}`, kind: 'Function', title: `${fn.name}()`, detail: fn.abstract, run: () => void engine.univerAPI.executeCommand('formula-ui.operation.insert-function', { value: fn.name }) })
  }
  return items
}

/** Selects `Sheet!A1:B2`, `A1`, or a defined name's single-area reference. */
export function goToReference(engine: Engine, text: string): boolean {
  const fWorkbook = engine.univerAPI.getActiveWorkbook()
  if (!fWorkbook) return false
  let ref = text.trim()
  const named = fWorkbook.getDefinedNames().find((d) => d.getName().toLowerCase() === ref.toLowerCase())
  if (named) ref = named.getFormulaOrRefString().replace(/^=/, '')
  const m = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$/.exec(ref)
  if (!m) return false
  const sheetName = (m[1] ?? m[2])?.replace(/''/g, "'")
  const fSheet = sheetName ? fWorkbook.getSheetByName(sheetName) : fWorkbook.getActiveSheet()
  if (!fSheet) return false
  fWorkbook.setActiveSheet(fSheet)
  const range = fSheet.getRange(m[3].replace(/\$/g, ''))
  range.activate()
  return true
}
