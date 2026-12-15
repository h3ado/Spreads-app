/**
 * Undo history: readable labels for undo entries, the rows the panel lists, and how many
 * undo/redo steps a click means. Pure (no Univer), checked in tests/history/undo-panel.test.ts.
 *
 * Labels never include cell contents: only what kind of change it was and where (sheet,
 * A1 address), worked out from the command that made the entry, its undo group, or its
 * mutations' parameters.
 */
import { columnName } from '../../io/a1'

export interface MutationLike {
  id: string
  params?: unknown
}

export interface EntryInput {
  /** COMMAND ids running when the entry was pushed, outermost first. */
  commands?: readonly string[]
  group?: string
  name?: string
  redoMutations: readonly MutationLike[]
  undoMutations?: readonly MutationLike[]
}

export interface Described {
  /** e.g. "Edit B3", "Insert rows 4:5", "Plugin: Text tools". */
  label: string
  /** Name of the sheet it changed, when known. */
  sheet?: string
}

type SheetName = (sheetId: string) => string | undefined

interface Box { startRow: number; endRow: number; startColumn: number; endColumn: number }

// ------------------------------------------------------------------------- addresses

const cell = (row: number, column: number) => `${columnName(column)}${row + 1}`

export function boxName(box: Box): string {
  const a = cell(box.startRow, box.startColumn)
  const b = cell(box.endRow, box.endColumn)
  return a === b ? a : `${a}:${b}`
}

function rowsName(start: number, end: number): string {
  return start === end ? `row ${start + 1}` : `rows ${start + 1}:${end + 1}`
}

function columnsName(start: number, end: number): string {
  return start === end ? `column ${columnName(start)}` : `columns ${columnName(start)}:${columnName(end)}`
}

const isRecord = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

function isBox(value: unknown): value is Box {
  return isRecord(value) && ['startRow', 'endRow', 'startColumn', 'endColumn'].every((k) => typeof value[k] === 'number' && Number.isFinite(value[k] as number))
}

/** Bounds of an `{ row: { column: … } }` matrix (Univer's IObjectMatrixPrimitiveType). */
export function matrixBounds(matrix: unknown): Box | null {
  if (!isRecord(matrix)) return null
  let startRow = Infinity
  let endRow = -Infinity
  let startColumn = Infinity
  let endColumn = -Infinity
  for (const [r, columns] of Object.entries(matrix)) {
    const row = Number(r)
    if (!Number.isInteger(row) || !isRecord(columns)) continue
    for (const c of Object.keys(columns)) {
      const column = Number(c)
      if (!Number.isInteger(column)) continue
      startRow = Math.min(startRow, row)
      endRow = Math.max(endRow, row)
      startColumn = Math.min(startColumn, column)
      endColumn = Math.max(endColumn, column)
    }
  }
  return Number.isFinite(startRow) ? { startRow, endRow, startColumn, endColumn } : null
}

function union(boxes: Box[]): Box | null {
  if (!boxes.length) return null
  return {
    startRow: Math.min(...boxes.map((b) => b.startRow)),
    endRow: Math.max(...boxes.map((b) => b.endRow)),
    startColumn: Math.min(...boxes.map((b) => b.startColumn)),
    endColumn: Math.max(...boxes.map((b) => b.endColumn)),
  }
}

/** What a set-range-values mutation does to its cells: new contents, only clearing, or only styles. */
function valuesKind(matrix: unknown): 'Edit' | 'Clear' | 'Format' {
  let contents = false
  let cleared = false
  if (isRecord(matrix)) {
    for (const columns of Object.values(matrix)) {
      if (!isRecord(columns)) continue
      for (const data of Object.values(columns)) {
        if (data === null || data === undefined) { cleared = true; continue }
        if (!isRecord(data)) continue
        for (const key of ['v', 'f', 'p', 'si']) {
          if (!(key in data)) continue
          if (data[key] === null || data[key] === undefined || data[key] === '') cleared = true
          else contents = true
        }
      }
    }
  }
  return contents ? 'Edit' : cleared ? 'Clear' : 'Format'
}

/** The sheet and address a mutation touched (rows/columns for structure changes). */
function whereOf(mutation: MutationLike): { sheetId?: string; where?: string } {
  const p = isRecord(mutation.params) ? mutation.params : {}
  const sheetId = typeof p.subUnitId === 'string' ? p.subUnitId : undefined
  const id = mutation.id
  const range = isBox(p.range) ? p.range : null
  if (/\.(insert|remove)-rows?$/.test(id) || /\.(set-row-(hidden|visible)|set-worksheet-row-(height|auto-height|is-auto-height))$/.test(id)) {
    const ranges = Array.isArray(p.ranges) ? p.ranges.filter(isBox) : range ? [range] : []
    const box = union(ranges)
    return { sheetId, where: box ? rowsName(box.startRow, box.endRow) : undefined }
  }
  if (/\.(insert|remove)-col$/.test(id) || /\.(set-col-(hidden|visible)|set-worksheet-col-width)$/.test(id)) {
    const ranges = Array.isArray(p.ranges) ? p.ranges.filter(isBox) : range ? [range] : []
    const box = union(ranges)
    return { sheetId, where: box ? columnsName(box.startColumn, box.endColumn) : undefined }
  }
  if (/\.move-rows$/.test(id) && isBox(p.sourceRange)) return { sheetId, where: rowsName(p.sourceRange.startRow, p.sourceRange.endRow) }
  if (/\.move-columns$/.test(id) && isBox(p.sourceRange)) return { sheetId, where: columnsName(p.sourceRange.startColumn, p.sourceRange.endColumn) }
  if (/\.move-range$/.test(id)) {
    const to = isRecord(p.to) ? p.to : {}
    const box = matrixBounds(to.value)
    return { sheetId: typeof to.subUnitId === 'string' ? to.subUnitId : sheetId, where: box ? boxName(box) : undefined }
  }
  if (isRecord(p.cellValue)) {
    const box = matrixBounds(p.cellValue)
    return { sheetId, where: box ? boxName(box) : undefined }
  }
  if (Array.isArray(p.ranges)) {
    const box = union(p.ranges.filter(isBox))
    return { sheetId, where: box ? boxName(box) : undefined }
  }
  if (range) return { sheetId, where: boxName(range) }
  return { sheetId }
}

// ------------------------------------------------------------------------- labels

/** Exact command ids → verb. */
const COMMANDS: Record<string, string> = {
  'sheet.command.clear-selection-content': 'Clear contents',
  'sheet.command.auto-clear-content': 'Clear contents',
  'sheet.command.clear-selection-format': 'Clear formats',
  'sheet.command.clear-selection-all': 'Clear all',
  'sheet.command.insert-range-move-down-confirm': 'Insert cells',
  'sheet.command.insert-range-move-right-confirm': 'Insert cells',
  'sheet.command.delete-range-move-up-confirm': 'Delete cells',
  'sheet.command.delete-range-move-left-confirm': 'Delete cells',
  'sheet.command.insert-sheet': 'Add sheet',
  'sheet.command.remove-sheet': 'Delete sheet',
  'sheet.command.remove-sheet-confirm': 'Delete sheet',
  'sheet.command.copy-sheet': 'Copy sheet',
  'sheet.command.set-worksheet-name': 'Rename sheet',
  'sheet.command.set-worksheet-order': 'Move sheet',
  'sheet.command.set-tab-color': 'Tab colour',
  'sheet.command.set-worksheet-hidden': 'Hide sheet',
  'sheet.command.set-worksheet-show': 'Unhide sheet',
  'sheet.command.paste-value': 'Paste values',
  'sheet.command.paste-format': 'Paste formats',
  'sheet.command.paste-formula': 'Paste formulas',
  'sheet.command.paste-col-width': 'Paste column widths',
  'sheet.command.paste-besides-border': 'Paste',
  'sheet.command.remove-worksheet-merge': 'Unmerge',
  'sheet.command.replace': 'Replace',
  'sheet.command.split-text-to-columns': 'Text to columns',
  'sheet.command.text-to-number': 'Convert to number',
  'sheet.command.toggle-cell-checkbox': 'Check box',
  'sheet.command.set-workbook-name': 'Rename workbook',
  'workbook.command.apply-cell-style': 'Cell style',
  'tables.command.fill-calculated-column': 'Fill calculated column',
}

/** Patterns on command ids (first match wins) → verb. */
const COMMAND_PATTERNS: Array<[RegExp, string]> = [
  [/^notebook\./, 'Notebook edit'],
  [/^query\./, 'Query steps'],
  [/\.insert-(multi-)?rows?-|\.insert-row-by-range/, 'Insert'],
  [/\.insert-(multi-)?cols?-|\.insert-col-by-range/, 'Insert'],
  [/\.remove-rows?-|\.remove-row-by-range|\.remove-row-confirm/, 'Delete'],
  [/\.remove-cols?-|\.remove-col-by-range|\.remove-col-confirm/, 'Delete'],
  [/\.move-range/, 'Move'],
  [/\.move-rows|\.move-cols/, 'Move'],
  [/sort/, 'Sort'],
  [/\.add-worksheet-merge/, 'Merge'],
  [/(^|\.)(optional-)?paste\b/, 'Paste'],
  [/\.cut$/, 'Cut'],
  [/\.(auto-fill|refill|copy-down|copy-right)$/, 'Fill'],
  [/flash-fill/, 'Flash Fill'],
  [/\.(set|delta)-(worksheet-)?row-height|\.set-row-is-auto-height/, 'Row height'],
  [/\.(set|delta)-(worksheet-)?col(umn)?-width|\.set-col-(is-)?auto-width/, 'Column width'],
  [/\.(set-rows-hidden|hide-row)/, 'Hide'],
  [/\.(set-col-hidden|hide-col)/, 'Hide'],
  [/\.set-(selected|specific)-(rows|cols)-visible|\.set-col-visible/, 'Unhide'],
  [/frozen/, 'Freeze panes'],
  [/conditional/, 'Conditional formatting'],
  [/data-validation/, 'Data validation'],
  [/filter/, 'Filter'],
  [/pivot/, 'Pivot table'],
  [/sparkline/, 'Sparklines'],
  [/slicer|timeline/, 'Slicer'],
  [/chart/, 'Chart'],
  [/table/, 'Table'],
  [/note/, 'Note'],
  [/comment/, 'Comment'],
  [/hyper-?link/, 'Link'],
  [/defined-name/, 'Name'],
  [/numfmt|number-format/, 'Number format'],
  [/drawing|image|picture/, 'Picture'],
  [/protection/, 'Protection'],
  [/gridlines/, 'Gridlines'],
  [/\.set-range-values$/, ''], // decided from the cells (Edit / Clear / Format)
  [/\.(set-(style|bold|italic|underline|stroke|overline|font-family|font-size|text-color|background-color|border[a-z-]*|horizontal-text-align|vertical-text-align|text-wrap|text-rotation|shrink-to-fit)|reset-(background|text)-color|set-range-[a-z-]+|reset-range-text-color|apply-format-painter)$/, 'Format'],
]

/** Mutation ids (when no command explains the entry) → verb. */
const MUTATIONS: Array<[RegExp, string]> = [
  [/^sheet\.mutation\.set-range-values$/, ''],
  [/^sheet\.mutation\.insert-row$/, 'Insert'],
  [/^sheet\.mutation\.insert-col$/, 'Insert'],
  [/^sheet\.mutation\.remove-rows$/, 'Delete'],
  [/^sheet\.mutation\.remove-col$/, 'Delete'],
  [/^sheet\.mutation\.move-(range|rows|columns)$/, 'Move'],
  [/^sheet\.mutation\.reorder-range$/, 'Sort'],
  [/^sheet\.mutation\.add-worksheet-merge$/, 'Merge'],
  [/^sheet\.mutation\.remove-worksheet-merge$/, 'Unmerge'],
  [/^sheet\.mutation\.insert-sheet$/, 'Add sheet'],
  [/^sheet\.mutation\.remove-sheet$/, 'Delete sheet'],
  [/^sheet\.mutation\.set-worksheet-name$/, 'Rename sheet'],
  [/^sheet\.mutation\.set-worksheet-order$/, 'Move sheet'],
  [/^sheet\.mutation\.set-tab-color$/, 'Tab colour'],
  [/^sheet\.mutation\.set-worksheet-hidden$/, 'Hide sheet'],
  [/^sheet\.mutation\.set-worksheet-row-(height|auto-height|is-auto-height)$/, 'Row height'],
  [/^sheet\.mutation\.set-worksheet-col-width$/, 'Column width'],
  [/^sheet\.mutation\.set-(row|col)-hidden$/, 'Hide'],
  [/^sheet\.mutation\.set-(row|col)-visible$/, 'Unhide'],
  [/^sheet\.mutation\.set-frozen$/, 'Freeze panes'],
  [/^sheet\.mutation\.(add|delete)-table$|^sheet-table\.|^tables\.mutation\./, 'Table'],
  [/^notebook\./, 'Notebook edit'],
  [/^query\./, 'Query steps'],
  [/^data\.mutation\.set-pivot$/, 'Pivot table'],
  [/^data\.mutation\.set-(table|data-sheet)$/, 'Data table'],
  [/^data\.mutation\.set-(relationship|measure|calculated-column|diagram-position)$/, 'Data model'],
  [/^sparkline\./, 'Sparklines'],
  [/^whatif\./, 'What-if analysis'],
  [/^risk\./, 'Monte Carlo set-up'],
  [/^analysis\./, 'Solver model'],
  [/^checks\./, 'Spreadsheet tests'],
  [/^print\./, 'Page setup'],
  [/^connections\./, 'Data connection'],
  [/^links\./, 'Workbook links'],
  [/^linked\./, 'Data types'],
  [/^dashboard\./, 'Dashboard settings'],
  [/^scripts\./, 'Scripts'],
  [/^plugins\./, 'Workbook plugins'],
  [/^sheet-tools\./, 'Data tool'],
  [/^workbook\.mutation\.set-theme$/, 'Workbook theme'],
  [/^workbook\.mutation\.set-cell-styles$/, 'Cell styles'],
  [/^workbook\.mutation\.set-protection$|protection/, 'Protection'],
  [/^workbook\.mutation\.set-custom-views$/, 'Custom views'],
  [/^audit\./, 'Formula auditing'],
  [/^finance\./, 'Model check'],
  [/numfmt/, 'Number format'],
  [/conditional|^sheet\.mutation\.(add|set|delete|move)-conditional/, 'Conditional formatting'],
  [/data-validation/, 'Data validation'],
  [/filter/, 'Filter'],
  [/comment/, 'Comment'],
  [/note/, 'Note'],
  [/hyper-?link/, 'Link'],
  [/defined-name/, 'Name'],
  [/drawing|image/, 'Picture'],
]

/** "sheet.command.set-range-values" → "Set range values". */
export function humanise(id: string): string {
  const parts = id.split(/[.:/]/).filter(Boolean)
  const generic = new Set(['command', 'mutation', 'operation', 'sheet', 'sheets', 'univer'])
  const last = parts.length ? parts[parts.length - 1] : id
  const feature = parts.find((p) => !generic.has(p) && p !== last)
  const words = last.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[-_]+/g, ' ').trim().toLowerCase()
  const text = words || id
  const sentence = text.charAt(0).toUpperCase() + text.slice(1)
  return feature && !text.includes(feature.toLowerCase()) && parts.length >= 2 ? `${sentence} (${feature.replace(/[-_]+/g, ' ')})` : sentence
}

/** Undo groups opened by features (src/plugins/host.ts, src/ai/tools/write.ts, src/scripts/runner.ts, …). */
export function groupLabel(group: string): string | null {
  const plugin = /^plugin:(.+)#\d+$/.exec(group)
  if (plugin) return `Plugin: ${plugin[1]}`
  if (/^ai-proposal-\d+$/.test(group)) return 'AI change'
  if (/^script-run-\d+$/.test(group)) return 'Script run'
  if (/^links-\d+$/.test(group)) return 'Update links'
  const scenarios = /^scenarios:(.+)#\d+$/.exec(group)
  if (scenarios) return scenarios[1]
  return null
}

/** What a drawing mutation inserted or changed (charts and objects are drawings too). */
function drawingVerb(mutations: readonly MutationLike[]): string | null {
  for (const m of mutations) {
    if (!/drawing/.test(m.id) || !isRecord(m.params)) continue
    const objects = m.params.objects
    const list = Array.isArray(objects) ? objects : isRecord(objects) ? [objects] : []
    for (const o of list) {
      const key = isRecord(o) ? o.componentKey : undefined
      if (key === 'sheet-chart') return 'Chart'
      if (key === 'sheet-object') return 'Shape or control'
      if (typeof key === 'string' && /slicer|timeline/.test(key)) return 'Slicer'
    }
  }
  return null
}

function verbFor(id: string, table: Array<[RegExp, string]>): string | null {
  for (const [pattern, verb] of table) if (pattern.test(id)) return verb
  return null
}

const PLACE_VERBS = new Set(['Edit', 'Clear', 'Format', 'Clear contents', 'Clear formats', 'Clear all', 'Insert', 'Delete', 'Insert cells', 'Delete cells', 'Move', 'Sort', 'Merge', 'Unmerge', 'Paste', 'Paste values', 'Paste formats', 'Paste formulas', 'Fill', 'Flash Fill', 'Row height', 'Column width', 'Hide', 'Unhide', 'Number format', 'Replace', 'Text to columns', 'Convert to number', 'Cell style', 'Check box', 'Fill calculated column', 'Data types'])

/**
 * A readable label for one undo entry: the feature's own name for it, its undo group, the
 * command that made it, or its mutations; then a humanised id. Addresses come from the
 * mutations (the undo side for deletes, which the redo side no longer has).
 */
export function describeEntry(entry: EntryInput, sheetName: SheetName = () => undefined): Described {
  const redo = entry.redoMutations ?? []
  const undo = entry.undoMutations ?? []
  // Where: the first mutation that says (cells first, then rows/columns).
  let sheetId: string | undefined
  let where: string | undefined
  for (const m of [...redo, ...undo]) {
    const found = whereOf(m)
    sheetId ??= found.sheetId
    if (found.where) {
      where = found.where
      sheetId = found.sheetId ?? sheetId
      break
    }
  }
  // A deleted sheet is gone from the workbook: its name is in the mutation that would re-insert it.
  const inserted = [...undo, ...redo].map((m) => (/\.insert-sheet$/.test(m.id) && isRecord(m.params) && isRecord(m.params.sheet) ? m.params.sheet : null)).find((s) => s && s.id === sheetId)
  const sheet = (sheetId ? sheetName(sheetId) : undefined) ?? (typeof inserted?.name === 'string' ? inserted.name : undefined)
  const done = (label: string): Described => (sheet ? { label, sheet } : { label })

  if (entry.name) return done(entry.name)
  const group = entry.group ? groupLabel(entry.group) : null
  if (group) return done(group)

  const firstValues = redo.find((m) => /\.set-range-values$/.test(m.id))
  const cellsVerb = firstValues ? valuesKind(isRecord(firstValues.params) ? firstValues.params.cellValue : undefined) : null
  let verb: string | null = null
  for (const id of entry.commands ?? []) {
    const found = COMMANDS[id] ?? verbFor(id, COMMAND_PATTERNS)
    if (found === null || found === undefined) continue
    verb = found || cellsVerb
    if (verb) break
  }
  if (!verb) verb = drawingVerb(redo)
  if (!verb) {
    for (const m of redo) {
      const found = verbFor(m.id, MUTATIONS)
      if (found === null) continue
      verb = found || cellsVerb
      if (verb) break
    }
  }
  if (!verb && entry.group?.startsWith('sheet-tools-')) verb = 'Data tool'
  if (!verb) verb = humanise(entry.commands?.[0] ?? redo[0]?.id ?? 'change')
  // Insert/Delete without "rows"/"columns" in the address read oddly with a cell range.
  const label = where && PLACE_VERBS.has(verb) ? `${verb} ${where}` : verb
  return done(label)
}

// ------------------------------------------------------------------------- rows and jumps

export interface HistoryRow<T = unknown> {
  /** 'redo' rows are above the current point (newest redo first), then 'current', then 'undo' (newest first), then 'start' (only when there is something to undo). */
  kind: 'redo' | 'current' | 'undo' | 'start'
  /** Steps a click on this row takes: positive = undo that many, negative = redo that many, 0 = none. */
  steps: number
  item?: T
}

/**
 * The panel's rows, top to bottom: redo entries (furthest first), the current point, undo
 * entries (most recent first) and the start of the history. `undo` and `redo` are Univer's
 * stacks as they are stored (oldest first; top = last).
 */
export function historyRows<T>(undo: readonly T[], redo: readonly T[]): Array<HistoryRow<T>> {
  const rows: Array<HistoryRow<T>> = []
  // The redo stack's top (last) is the next redo; the bottom (first) is the furthest.
  for (let i = 0; i < redo.length; i++) rows.push({ kind: 'redo', steps: -(redo.length - i), item: redo[i] })
  rows.push({ kind: 'current', steps: 0 })
  // Clicking an undo entry goes back to just after it: undo everything newer.
  for (let i = undo.length - 1; i >= 0; i--) rows.push({ kind: 'undo', steps: undo.length - 1 - i, item: undo[i] })
  if (undo.length) rows.push({ kind: 'start', steps: undo.length })
  return rows
}

/** The command and count a jump to `row` needs. */
export function jumpPlan(row: Pick<HistoryRow, 'steps'>): { command: 'undo' | 'redo'; count: number } | null {
  if (!row.steps) return null
  return row.steps > 0 ? { command: 'undo', count: row.steps } : { command: 'redo', count: -row.steps }
}

/** "just now", "2 min ago", "3 h ago", or a date for anything older than a day. */
export function relativeTime(time: number | undefined, now: number): string {
  if (time === undefined || !Number.isFinite(time)) return ''
  const seconds = Math.max(0, Math.round((now - time) / 1000))
  if (seconds < 45) return 'just now'
  const minutes = Math.round(seconds / 60)
  if (minutes < 60) return `${minutes} min ago`
  const hours = Math.round(minutes / 60)
  if (hours < 24) return `${hours} h ago`
  return new Date(time).toLocaleDateString()
}
