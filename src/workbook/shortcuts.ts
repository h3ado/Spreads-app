/**
 * Excel's common keyboard shortcuts (Windows; the Mac column uses Command
 * where Excel for Mac does) and how this app provides each one. Pure data.
 *
 * `binding` is Univer's encoding (KeyCode | MetaKeys; CTRL = Ctrl on
 * Windows/Linux and Command on macOS), so the runtime can ask Univer's
 * shortcut service whether something already handles the key
 * (src/workbook/shortcuts-install.ts). `add` names an implementation in that
 * file for keys nothing handled before. `app` marks keys handled by a window
 * listener of this app rather than by Univer's shortcut service, `browser`
 * keys a browser reserves for itself.
 */

/** Univer MetaKeys (from @univerjs/ui; repeated so this file stays pure). */
export const SHIFT = 1024
export const ALT = 2048
export const CTRL = 4096
export const MAC_CTRL = 8192

/** Univer KeyCodes for keys its enum has no name for. */
export const KEY = {
  BACKSPACE: 8, TAB: 9, ENTER: 13, ESC: 27, SPACE: 32, PAGE_UP: 33, PAGE_DOWN: 34, END: 35, HOME: 36,
  LEFT: 37, UP: 38, RIGHT: 39, DOWN: 40, DELETE: 46,
  SEMICOLON: 186, EQUAL: 187, COMMA: 188, MINUS: 189, PERIOD: 190, BACK_QUOTE: 192, BRACKET_LEFT: 219, BRACKET_RIGHT: 221, QUOTE: 222,
  F1: 112, F2: 113, F3: 114, F4: 115, F5: 116, F6: 117, F7: 118, F8: 119, F9: 120, F10: 121, F11: 122, F12: 123,
} as const

const letter = (c: string) => c.toUpperCase().charCodeAt(0)
const digit = (n: number) => 48 + n

export type ShortcutCategory = 'Workbook' | 'Navigate and select' | 'Edit' | 'Format' | 'Rows, columns and cells' | 'Formulas' | 'Data and objects' | 'Help and panels'

export interface ShortcutEntry {
  /** Windows keys, as Excel's documentation writes them. */
  keys: string
  /** Excel for Mac keys. */
  mac: string
  action: string
  category: ShortcutCategory
  /** Univer binding (null: not a single key chord, e.g. typing, or handled elsewhere). */
  binding: number | null
  /** Different binding on macOS (Control-based keys). */
  macBinding?: number
  /** Implementation added by this app when nothing handles the key. */
  add?: string
  /** Handled by an app-level key listener (not Univer's shortcut service). */
  app?: boolean
  /** The browser or OS keeps this key; the page never sees it. */
  browser?: boolean
  /** This app uses the key for something else on purpose. */
  taken?: boolean
  note?: string
}

const e = (category: ShortcutCategory, keys: string, mac: string, action: string, binding: number | null, extra: Partial<ShortcutEntry> = {}): ShortcutEntry => ({ category, keys, mac, action, binding, ...extra })

export const SHORTCUTS: ShortcutEntry[] = [
  // Workbook
  e('Workbook', 'Ctrl+N', '⌘N', 'New workbook', CTRL | letter('N'), { browser: true, note: 'The browser opens a new window; use New in the app bar' }),
  e('Workbook', 'Ctrl+O', '⌘O', 'Open', CTRL | letter('O'), { app: true }),
  e('Workbook', 'Ctrl+S', '⌘S', 'Save', CTRL | letter('S'), { app: true }),
  e('Workbook', 'F12', '⌘⇧S', 'Save As', KEY.F12, { add: 'saveAs' }),
  e('Workbook', 'Ctrl+P', '⌘P', 'Print', CTRL | letter('P'), { app: true }),
  e('Workbook', 'Ctrl+F2', '⌘F2', 'Print Preview', CTRL | KEY.F2, { add: 'print' }),
  e('Workbook', 'Ctrl+W', '⌘W', 'Close workbook', CTRL | letter('W'), { browser: true }),
  e('Workbook', 'Shift+F11', '⇧F11', 'Insert new sheet', SHIFT | KEY.F11, { add: 'newSheet' }),
  e('Workbook', 'Ctrl+PageDown', '⌥→', 'Next sheet', CTRL | KEY.PAGE_DOWN, { add: 'nextSheet', macBinding: ALT | KEY.RIGHT }),
  e('Workbook', 'Ctrl+PageUp', '⌥←', 'Previous sheet', CTRL | KEY.PAGE_UP, { add: 'previousSheet', macBinding: ALT | KEY.LEFT }),
  e('Workbook', 'Ctrl+Z', '⌘Z', 'Undo', CTRL | letter('Z')),
  e('Workbook', 'Ctrl+Y', '⌘Y', 'Redo', CTRL | letter('Y')),
  e('Workbook', 'F4 (not editing)', '⌘Y', 'Repeat last action', KEY.F4, { add: 'repeat' }),

  // Navigate and select
  e('Navigate and select', 'Arrow keys', 'Arrow keys', 'Move one cell', KEY.DOWN),
  e('Navigate and select', 'Ctrl+Arrow', '⌘Arrow', 'Move to the edge of the data region', CTRL | KEY.DOWN),
  e('Navigate and select', 'Shift+Arrow', '⇧Arrow', 'Extend the selection by one cell', SHIFT | KEY.DOWN),
  e('Navigate and select', 'Ctrl+Shift+Arrow', '⌘⇧Arrow', 'Extend the selection to the last non-empty cell', CTRL | SHIFT | KEY.DOWN),
  e('Navigate and select', 'Ctrl+Home', '⌘Home', 'Go to A1', CTRL | KEY.HOME, { add: 'home' }),
  e('Navigate and select', 'Ctrl+End', '⌘End', 'Go to the last used cell', CTRL | KEY.END, { add: 'end' }),
  e('Navigate and select', 'Home', 'Home', 'Go to the start of the row', KEY.HOME, { add: 'rowStart' }),
  e('Navigate and select', 'PageDown / PageUp', 'Fn↓ / Fn↑', 'Move one screen down / up', KEY.PAGE_DOWN, { add: 'pageDown' }),
  e('Navigate and select', 'Ctrl+A', '⌘A', 'Select all', CTRL | letter('A')),
  e('Navigate and select', 'Ctrl+Space', '⌃Space', 'Select the entire column', CTRL | KEY.SPACE, { add: 'selectColumn', macBinding: MAC_CTRL | KEY.SPACE }),
  e('Navigate and select', 'Shift+Space', '⇧Space', 'Select the entire row', SHIFT | KEY.SPACE, { add: 'selectRow' }),
  e('Navigate and select', 'Ctrl+Shift+Space', '⌘⇧Space', 'Select the whole sheet', CTRL | SHIFT | KEY.SPACE, { add: 'selectAll' }),
  e('Navigate and select', 'Ctrl+Shift+*', '⌘⇧*', 'Select the current region', CTRL | SHIFT | digit(8), { add: 'currentRegion' }),
  e('Navigate and select', 'Ctrl+G / F5', '⌃G / F5', 'Go To', CTRL | letter('G'), { add: 'goTo' }),
  e('Navigate and select', 'Ctrl+Backspace', '⌘Delete', 'Scroll to the active cell', CTRL | KEY.BACKSPACE, { add: 'scrollToActive' }),
  e('Navigate and select', 'Enter / Tab', 'Return / Tab', 'Move down / right after entering', KEY.ENTER),

  // Edit
  e('Edit', 'F2', '⌃U', 'Edit the active cell', KEY.F2),
  e('Edit', 'Escape', 'Esc', 'Cancel editing', KEY.ESC),
  e('Edit', 'Delete', 'Delete', 'Clear contents', KEY.DELETE),
  e('Edit', 'Alt+Enter', '⌥Return', 'New line in the cell', null, { note: 'Typing inside the cell editor' }),
  e('Edit', 'Ctrl+Enter', '⌃Return', 'Fill the selection with the entry', null, { note: 'Typing inside the cell editor' }),
  e('Edit', 'Ctrl+C', '⌘C', 'Copy', CTRL | letter('C')),
  e('Edit', 'Ctrl+X', '⌘X', 'Cut', CTRL | letter('X')),
  e('Edit', 'Ctrl+V', '⌘V', 'Paste', CTRL | letter('V')),
  e('Edit', 'Ctrl+Alt+V', '⌘⌃V', 'Paste Special (values)', CTRL | ALT | letter('V'), { add: 'pasteValues' }),
  e('Edit', 'Ctrl+D', '⌘D', 'Fill down', CTRL | letter('D'), { add: 'fillDown' }),
  e('Edit', 'Ctrl+R', '⌘R', 'Fill right', CTRL | letter('R'), { add: 'fillRight' }),
  e('Edit', "Ctrl+'", "⌃'", 'Copy the formula from the cell above', CTRL | KEY.QUOTE, { add: 'copyFormulaAbove' }),
  e('Edit', 'Ctrl+Shift+"', '⌃⇧"', 'Copy the value from the cell above', CTRL | SHIFT | KEY.QUOTE, { add: 'copyValueAbove' }),
  e('Edit', 'Ctrl+;', '⌃;', "Insert today's date", CTRL | KEY.SEMICOLON, { add: 'date', macBinding: MAC_CTRL | KEY.SEMICOLON }),
  e('Edit', 'Ctrl+Shift+;', '⌘;', 'Insert the current time', CTRL | SHIFT | KEY.SEMICOLON, { add: 'time', macBinding: CTRL | KEY.SEMICOLON }),
  e('Edit', 'Ctrl+F', '⌘F', 'Find', CTRL | letter('F')),
  e('Edit', 'Ctrl+H', '⌃H', 'Replace', CTRL | letter('H'), { add: 'replace', macBinding: MAC_CTRL | letter('H') }),
  e('Edit', 'Ctrl+E', '⌘E', 'Flash Fill', CTRL | letter('E')),
  e('Edit', 'Shift+F2', '⇧F2', 'Add or edit a note', SHIFT | KEY.F2, { add: 'note' }),
  e('Edit', 'Ctrl+Alt+M', '⌘⌥M', 'New comment', CTRL | ALT | letter('M')),
  e('Edit', 'Ctrl+K', '⌘K', 'Insert hyperlink', CTRL | letter('K'), { taken: true, note: 'Opens the AI assistant in this app (a deliberate choice); Insert Link is on the ribbon and the cell menu' }),

  // Format
  e('Format', 'Ctrl+1', '⌘1', 'Format cells (number format)', CTRL | digit(1), { add: 'formatCells' }),
  e('Format', 'Alt+\'', '⌘⇧L', 'Cell styles', ALT | KEY.QUOTE, { add: 'cellStyles' }),
  e('Format', 'Ctrl+B', '⌘B', 'Bold', CTRL | letter('B')),
  e('Format', 'Ctrl+I', '⌘I', 'Italic', CTRL | letter('I')),
  e('Format', 'Ctrl+U', '⌘U', 'Underline', CTRL | letter('U')),
  e('Format', 'Ctrl+5', '⌘⇧X', 'Strikethrough', CTRL | digit(5), { add: 'strike' }),
  e('Format', 'Ctrl+Shift+~', '⌃⇧~', 'General number format', CTRL | SHIFT | KEY.BACK_QUOTE, { add: 'fmtGeneral', macBinding: MAC_CTRL | SHIFT | KEY.BACK_QUOTE }),
  e('Format', 'Ctrl+Shift+$', '⌃⇧$', 'Currency format', CTRL | SHIFT | digit(4), { add: 'fmtCurrency', macBinding: MAC_CTRL | SHIFT | digit(4) }),
  e('Format', 'Ctrl+Shift+%', '⌃⇧%', 'Percent format', CTRL | SHIFT | digit(5), { add: 'fmtPercent', macBinding: MAC_CTRL | SHIFT | digit(5) }),
  e('Format', 'Ctrl+Shift+^', '⌃⇧^', 'Scientific format', CTRL | SHIFT | digit(6), { add: 'fmtScientific', macBinding: MAC_CTRL | SHIFT | digit(6) }),
  e('Format', 'Ctrl+Shift+#', '⌃⇧#', 'Date format', CTRL | SHIFT | digit(3), { add: 'fmtDate', macBinding: MAC_CTRL | SHIFT | digit(3) }),
  e('Format', 'Ctrl+Shift+@', '⌃⇧@', 'Time format', CTRL | SHIFT | digit(2), { add: 'fmtTime', macBinding: MAC_CTRL | SHIFT | digit(2) }),
  e('Format', 'Ctrl+Shift+!', '⌃⇧!', 'Number format with thousands separator', CTRL | SHIFT | digit(1), { add: 'fmtNumber', macBinding: MAC_CTRL | SHIFT | digit(1) }),
  e('Format', 'Ctrl+Shift+&', '⌘⌥0', 'Outline border', CTRL | SHIFT | digit(7), { add: 'borderOutline' }),
  e('Format', 'Ctrl+Shift+_', '⌘⌥-', 'Remove borders', CTRL | SHIFT | KEY.MINUS, { add: 'borderNone' }),

  // Rows, columns and cells
  e('Rows, columns and cells', 'Ctrl+Shift++', '⌘⇧+', 'Insert cells, rows or columns', CTRL | SHIFT | KEY.EQUAL, { add: 'insert' }),
  e('Rows, columns and cells', 'Ctrl+-', '⌘-', 'Delete cells, rows or columns', CTRL | KEY.MINUS, { add: 'delete' }),
  e('Rows, columns and cells', 'Ctrl+9', '⌃9', 'Hide rows', CTRL | digit(9), { add: 'hideRows', macBinding: MAC_CTRL | digit(9) }),
  e('Rows, columns and cells', 'Ctrl+Shift+9', '⌃⇧9', 'Unhide rows', CTRL | SHIFT | digit(9), { add: 'unhideRows', macBinding: MAC_CTRL | SHIFT | digit(9) }),
  e('Rows, columns and cells', 'Ctrl+0', '⌃0', 'Hide columns', CTRL | digit(0), { add: 'hideColumns', macBinding: MAC_CTRL | digit(0) }),
  e('Rows, columns and cells', 'Ctrl+Shift+0', '⌃⇧0', 'Unhide columns', CTRL | SHIFT | digit(0), { add: 'unhideColumns', macBinding: MAC_CTRL | SHIFT | digit(0) }),
  e('Rows, columns and cells', 'Alt+Shift+→', '⌘⇧K', 'Group rows or columns', ALT | SHIFT | KEY.RIGHT),
  e('Rows, columns and cells', 'Alt+Shift+←', '⌘⇧J', 'Ungroup rows or columns', ALT | SHIFT | KEY.LEFT),

  // Formulas
  e('Formulas', 'Alt+=', '⌘⇧T', 'AutoSum', ALT | KEY.EQUAL, { add: 'autoSum' }),
  e('Formulas', 'Shift+F3', '⇧F3', 'Insert function', SHIFT | KEY.F3, { add: 'insertFunction' }),
  e('Formulas', 'F4 (editing)', '⌘T', 'Cycle absolute/relative references', KEY.F4),
  e('Formulas', 'F9', 'F9', 'Calculate now', KEY.F9),
  e('Formulas', 'Shift+F9', '⇧F9', 'Calculate the active sheet', SHIFT | KEY.F9),
  e('Formulas', 'Ctrl+`', '⌃`', 'Show formulas', CTRL | KEY.BACK_QUOTE, { macBinding: MAC_CTRL | KEY.BACK_QUOTE }),
  e('Formulas', 'Ctrl+[', '⌃[', 'Select direct precedents', CTRL | KEY.BRACKET_LEFT, { macBinding: MAC_CTRL | KEY.BRACKET_LEFT }),
  e('Formulas', 'Ctrl+]', '⌃]', 'Select direct dependents', CTRL | KEY.BRACKET_RIGHT, { macBinding: MAC_CTRL | KEY.BRACKET_RIGHT }),
  e('Formulas', 'Ctrl+F3', '⌃F3', 'Name Manager', CTRL | KEY.F3, { macBinding: MAC_CTRL | KEY.F3 }),
  e('Formulas', 'Ctrl+Shift+U', '⌃⇧U', 'Expand or collapse the formula bar', CTRL | SHIFT | letter('U'), { add: 'formulaBar' }),

  // Data and objects
  e('Data and objects', 'Ctrl+Shift+L', '⌘⇧F', 'Turn filters on or off', CTRL | SHIFT | letter('L'), { add: 'filter' }),
  e('Data and objects', 'Ctrl+T', '⌘T', 'Create a table', CTRL | letter('T'), { add: 'table' }),
  e('Data and objects', 'Alt+F1', '⌥F1', 'Insert a chart of the data', ALT | KEY.F1, { add: 'chart' }),
  e('Data and objects', 'Alt+↓', '⌥↓', 'Open a filter or list drop-down', ALT | KEY.DOWN, { add: 'dropdown' }),

  // Help and panels
  e('Help and panels', 'Ctrl+Shift+P / F1', '⌘⇧P / F1', 'Command palette', CTRL | SHIFT | letter('P'), { add: 'palette' }),
  e('Help and panels', 'F1', 'F1', 'Command palette (help)', KEY.F1, { add: 'palette' }),
  e('Help and panels', 'Shift+F10', '⇧F10', 'Open the cell menu', SHIFT | KEY.F10, { add: 'contextMenu' }),
  e('Help and panels', 'Ctrl+F1', '⌘⌥R', 'Show or hide the ribbon', CTRL | KEY.F1, { add: 'ribbon' }),
]

const KEY_NAMES: Record<number, string> = {
  [KEY.BACKSPACE]: 'Delete', [KEY.TAB]: 'Tab', [KEY.ENTER]: 'Return', [KEY.ESC]: 'Esc', [KEY.SPACE]: 'Space', [KEY.PAGE_UP]: 'Fn↑', [KEY.PAGE_DOWN]: 'Fn↓',
  [KEY.END]: 'End', [KEY.HOME]: 'Home', [KEY.LEFT]: '←', [KEY.UP]: '↑', [KEY.RIGHT]: '→', [KEY.DOWN]: '↓', [KEY.DELETE]: '⌦',
  [KEY.SEMICOLON]: ';', [KEY.EQUAL]: '=', [KEY.COMMA]: ',', [KEY.MINUS]: '-', [KEY.PERIOD]: '.', [KEY.BACK_QUOTE]: '`', [KEY.BRACKET_LEFT]: '[', [KEY.BRACKET_RIGHT]: ']', [KEY.QUOTE]: "'",
}

/** Shifted keys are written as the symbol they type, as Excel's lists do (⌃⇧$, ⇧⌘*). */
const SHIFTED: Record<number, string> = {
  [digit(1)]: '!', [digit(2)]: '@', [digit(3)]: '#', [digit(4)]: '$', [digit(5)]: '%', [digit(6)]: '^', [digit(7)]: '&', [digit(8)]: '*', [digit(9)]: '(', [digit(0)]: ')',
  [KEY.EQUAL]: '+', [KEY.MINUS]: '_', [KEY.QUOTE]: '"', [KEY.BACK_QUOTE]: '~', [KEY.SEMICOLON]: ':',
}

/**
 * The keys that work on a Mac in this app, read from the binding the app registers (CTRL is
 * Command there, MAC_CTRL is Control), in Apple's modifier order ⌃⌥⇧⌘. Excel for Mac's own
 * keys (`mac`) can differ (AutoSum is ⌘⇧T in Excel, ⌥= here). Entries that are not a single
 * chord (arrow-key families, typing in the cell editor) keep their written form.
 */
export function macKeys(entry: ShortcutEntry): string {
  const binding = bindingFor(entry, true)
  if (binding === null || /Arrow| \/ /.test(entry.keys)) return entry.mac
  const code = binding & 1023
  const shifted = binding & SHIFT ? SHIFTED[code] : undefined
  const name = shifted ?? KEY_NAMES[code] ?? (code >= KEY.F1 && code <= KEY.F12 ? `F${code - KEY.F1 + 1}` : String.fromCharCode(code))
  return `${binding & MAC_CTRL ? '⌃' : ''}${binding & ALT ? '⌥' : ''}${binding & SHIFT ? '⇧' : ''}${binding & CTRL ? '⌘' : ''}${name}`
}

/** The binding a platform uses for an entry. */
export function bindingFor(entry: ShortcutEntry, mac: boolean): number | null {
  return mac && entry.macBinding !== undefined ? entry.macBinding : entry.binding
}

export type ShortcutStatus = 'univer' | 'app' | 'added' | 'browser' | 'editor' | 'taken' | 'missing'

export const STATUS_LABELS: Record<ShortcutStatus, string> = {
  univer: 'Works (grid)',
  app: 'Works (app)',
  added: 'Works (added)',
  browser: 'Reserved by the browser',
  editor: 'Works (cell editor)',
  taken: 'Used for something else',
  missing: 'Not available',
}

export function isWorking(status: ShortcutStatus): boolean {
  return status === 'univer' || status === 'app' || status === 'added' || status === 'editor'
}
