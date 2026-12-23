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
  /** Name of the ribbon's icon for it (src/icons draws most). */
  icon?: string
  run(): void
}

interface Stream { subscribe(next: (value: unknown) => void): { unsubscribe(): void } }

/** An entry of a menu that lists choices: its own command, or the menu's with a value. */
interface MenuOption {
  id?: string
  commandId?: string
  label?: string | { name?: string; props?: { type?: string } }
  value?: unknown
  params?: unknown
  icon?: unknown
}

interface MenuNode {
  key: string
  title?: string
  item?: {
    id: string; commandId?: string; selectionsCommandId?: string; title?: string; tooltip?: string; type: MenuItemType; params?: unknown
    icon?: unknown; hidden$?: Stream; value$?: Stream; selections?: MenuOption[] | Stream
  }
  children?: MenuNode[]
}

export interface RibbonEntry { commandId: string; title: string; path: string; params?: unknown; icon?: string }

/** What a menu's stream holds now (undefined when it has not said). */
function current(stream: Stream | undefined): unknown {
  let value: unknown
  stream?.subscribe((next) => { value = next }).unsubscribe()
  return value
}

/**
 * Freeze Panes' entries, by the type or the last word of the key of their label: three have a component
 * for one ("Freeze to row 4"), and the first row and column have ribbon buttons of their own.
 */
const FREEZE: Record<string, string> = {
  all: 'Freeze Panes', row: 'Freeze Rows Above Active Cell', col: 'Freeze Columns Left of Active Cell', cancelFreeze: 'Unfreeze Panes', freezeFirstRow: '', freezeFirstCol: '',
}
/** Menus of functions: every function is listed by itself. */
const FUNCTION_MENU = /insert-function|^xl\.fx\.recent$/

/** Every button reachable from the ribbon (the entries of its menus included), with its tab and group. */
export function ribbonCommands(injector: Injector): RibbonEntry[] {
  const menus = injector.get(IMenuManagerService)
  const locale = injector.get(LocaleService)
  const commands = injector.get(ICommandService)
  const t = (key: string | undefined) => {
    if (!key) return ''
    const text = locale.t(key)
    return typeof text === 'string' ? text : key
  }
  const out: RibbonEntry[] = []
  const seen = new Set<string>()
  const add = (path: string[], entry: Omit<RibbonEntry, 'path'>) => {
    // One entry per visible button (the grid and the cell editor each have a Bold, for example).
    const key = `${entry.title}|${path.join('>')}`
    // doc.* items belong to Univer's document editor and are hidden in a spreadsheet.
    if (!entry.title.trim() || seen.has(key) || entry.commandId.startsWith('doc.') || !commands.hasCommand(entry.commandId)) return
    seen.add(key)
    out.push({ ...entry, path: path.filter(Boolean).join(' › ') })
  }
  const optionTitle = (label: MenuOption['label'], menu: string) => {
    const key = typeof label === 'object' ? label.name : label
    const freeze = typeof label === 'object' && key?.includes('FROZEN') ? label.props?.type : key?.split('.').pop()
    if (freeze && freeze in FREEZE) return FREEZE[freeze]
    const text = t(key)
    // A component's name, not a text.
    if (!text || (typeof label === 'object' && text === key)) return ''
    // "Clip" or "150%" says too little without its menu; Wrap in Wrap Text is the menu's own name.
    const [low, name] = [text.toLowerCase(), menu.toLowerCase()]
    return name.startsWith(low) ? menu : low.includes(name) ? text : `${menu}: ${text}`
  }
  const walk = (nodes: MenuNode[], path: string[], parentIcon?: string) => {
    for (const node of nodes) {
      const item = node.item
      if (item && (item.id.startsWith('doc.') || current(item.hidden$) === true)) continue
      const label = t(item?.title) || t(node.title) || ''
      const icon = typeof item?.icon === 'string' ? item.icon : (current(item?.icon as Stream | undefined) as string | undefined) ?? parentIcon
      if (item) {
        const commandId = item.commandId ?? item.id
        const title = label || t(item.tooltip)
        const button = () => add(path, { commandId, title, params: typeof item.params === 'function' ? undefined : item.params ?? (item.value$ && { value: current(item.value$) }), icon })
        if (item.type === MenuItemType.BUTTON || item.type === MenuItemType.BUTTON_SELECTOR) button()
        const listed = out.length
        if (!FUNCTION_MENU.test(commandId)) {
          const options = Array.isArray(item.selections) ? item.selections : (current(item.selections) as MenuOption[] | undefined) ?? []
          const menu = shortNames[item.id] ? t(shortNames[item.id]) : title
          for (const option of options) {
            const params = typeof option.params === 'function' ? (option.params as (value: unknown) => unknown)(option.value) : option.params
            add([...path, menu], {
              commandId: option.commandId ?? option.id ?? item.selectionsCommandId ?? commandId,
              title: optionTitle(option.label, menu),
              params: params ?? { value: option.value },
              icon: typeof option.icon === 'string' ? option.icon : icon,
            })
          }
          // A list of choices (wrap, rotation, a function category) does nothing on its own, unless none could
          // be named: then it opens a panel (Number format).
          if (item.type === MenuItemType.SELECTOR && listed === out.length && !item.id.startsWith('sheet.command.')) button()
        }
      }
      if (node.children?.length) walk(node.children, item && item.type === MenuItemType.SUBITEMS ? [...path, label] : node.title ? [...path, t(node.title)] : path, icon)
    }
  }
  // The Excel ribbon gives many buttons short names through Univer's menu config
  // (src/univer/ribbon-layout.ts); the palette lists their full names, so it reads the menu with
  // the names left out of that config. Nothing listens to the menu config itself; the ribbon
  // redraws only on menu changes, so the swap is not seen.
  const config = injector.get(IConfigService)
  const menuConfig = config.getConfig<Record<string, Record<string, unknown>>>('menu')
  const shortNames = Object.fromEntries(Object.entries(menuConfig ?? {}).map(([id, value]) => [id, typeof value?.title === 'string' ? value.title : ''])) as Record<string, string>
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
