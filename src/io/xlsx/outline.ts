import { type AxisOutline, groupsOf, normalize, type Run, type SheetOutline } from '../../tools/outline/logic'
import type { ExportContext, ExportSheet, ImportContext } from './context'
import { boolAttr, child, children, fragment, insertOrdered, numAttr, WORKSHEET_ORDER } from './xml'

/**
 * Row and column outlines (Data > Group).
 *
 * The data tools keep them in the SHEET_DATA_TOOLS_PLUGIN resource as
 * `{ sheets: { [sheetId]: { outline: { rows, columns } } }, customLists }`, each axis
 * holding run-length encoded levels, the collapsed groups as [level, start] and the
 * rows a collapse hid, plus whether summaries sit after their details (src/tools/
 * outline/logic.ts). Excel stores a level per row/column, hidden flags, a
 * `collapsed` flag on the summary row/column of a collapsed group, and
 * <outlinePr summaryBelow summaryRight>.
 */

export const TOOLS_RESOURCE = 'SHEET_DATA_TOOLS_PLUGIN'
const PART = 'Outline'

interface AxisIn { level: Map<number, number>; hidden: Set<number>; collapsed: Set<number> }

function runsOf(levels: Map<number, number>): Run[] {
  return normalize([...levels.entries()].filter(([, level]) => level > 0).map(([i, level]) => [i, i, level] as Run))
}

function axisIn(input: AxisIn, summaryAfter: boolean): AxisOutline {
  const levels = runsOf(input.level)
  const collapsed: Array<[number, number]> = []
  const hidden: Run[] = []
  for (const group of groupsOf(levels)) {
    const summary = summaryAfter ? group.end + 1 : group.start - 1
    let allHidden = true
    for (let i = group.start; i <= group.end && allHidden; i++) if (!input.hidden.has(i)) allHidden = false
    if (allHidden && (input.collapsed.has(summary) || !input.collapsed.size)) {
      collapsed.push([group.level, group.start])
      hidden.push([group.start, group.end, 1])
    }
  }
  return { levels, collapsed, hidden: normalize(hidden), summaryAfter }
}

export function importOutline(ctx: ImportContext): void {
  const sheets: Record<string, { outline: SheetOutline }> = {}
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    const rows: AxisIn = { level: new Map(), hidden: new Set(), collapsed: new Set() }
    for (const row of children(child(root, 'sheetData'), 'row')) {
      const r = (numAttr(row, 'r') ?? 0) - 1
      if (r < 0) continue
      const level = numAttr(row, 'outlineLevel') ?? 0
      if (level) rows.level.set(r, level)
      if (boolAttr(row, 'hidden')) rows.hidden.add(r)
      if (boolAttr(row, 'collapsed')) rows.collapsed.add(r)
    }
    const columns: AxisIn = { level: new Map(), hidden: new Set(), collapsed: new Set() }
    for (const col of children(child(root, 'cols'), 'col')) {
      const min = (numAttr(col, 'min') ?? 1) - 1
      const max = Math.min((numAttr(col, 'max') ?? 1) - 1, 16383)
      const level = numAttr(col, 'outlineLevel') ?? 0
      // Settings on a run up to the last column (whole-sheet defaults) do not need each column listed.
      for (let c = min; c <= Math.min(max, min + 1000); c++) {
        if (level) columns.level.set(c, level)
        if (boolAttr(col, 'hidden')) columns.hidden.add(c)
        if (boolAttr(col, 'collapsed')) columns.collapsed.add(c)
      }
    }
    if (!rows.level.size && !columns.level.size) continue
    const outlinePr = child(child(root, 'sheetPr'), 'outlinePr')
    const outline: SheetOutline = {
      rows: axisIn(rows, boolAttr(outlinePr, 'summaryBelow', true)),
      columns: axisIn(columns, boolAttr(outlinePr, 'summaryRight', true)),
    }
    sheets[sheet.id] = { outline }
  }
  if (Object.keys(sheets).length) {
    ctx.resources[TOOLS_RESOURCE] = { sheets, customLists: [] }
    ctx.report.info(PART, 'Row and column groups were imported with their collapsed state')
  }
}

// ------------------------------------------------------------------ export

function levelMap(runs: Run[]): Map<number, number> {
  const out = new Map<number, number>()
  for (const [s, e, level] of runs) for (let i = s; i <= e; i++) out.set(i, level)
  return out
}

/** Summary rows/columns of collapsed groups, where Excel puts its collapsed flag. */
function collapsedFlags(axis: AxisOutline): Set<number> {
  const out = new Set<number>()
  for (const [, start] of axis.collapsed) {
    const group = groupsOf(axis.levels).find((g) => g.start === start)
    if (group) out.add(axis.summaryAfter ? group.end + 1 : group.start - 1)
  }
  return out
}

function ensureRow(sheet: ExportSheet, r: number): Element {
  const sheetData = child(sheet.doc.documentElement, 'sheetData')!
  const rows = children(sheetData, 'row')
  const existing = rows.find((row) => numAttr(row, 'r') === r + 1)
  if (existing) return existing
  const [el] = fragment(sheet.doc, `<row r="${r + 1}"/>`)
  const next = rows.find((row) => (numAttr(row, 'r') ?? 0) > r + 1)
  if (next) sheetData.insertBefore(el, next)
  else sheetData.appendChild(el)
  return el
}

function exportRows(sheet: ExportSheet, axis: AxisOutline): number {
  const levels = levelMap(axis.levels)
  const flags = collapsedFlags(axis)
  const hidden = levelMap(axis.hidden)
  const touched = new Set([...levels.keys(), ...flags, ...hidden.keys()])
  for (const r of [...touched].sort((a, b) => a - b)) {
    const row = ensureRow(sheet, r)
    const level = levels.get(r)
    if (level) row.setAttribute('outlineLevel', String(Math.min(7, level)))
    if (hidden.has(r)) row.setAttribute('hidden', '1')
    if (flags.has(r)) row.setAttribute('collapsed', '1')
  }
  return Math.max(0, ...levels.values())
}

function exportColumns(sheet: ExportSheet, axis: AxisOutline): number {
  const levels = levelMap(axis.levels)
  const flags = collapsedFlags(axis)
  const hidden = levelMap(axis.hidden)
  const touched = new Set([...levels.keys(), ...flags, ...hidden.keys()])
  if (!touched.size) return 0
  const root = sheet.doc.documentElement
  let cols = child(root, 'cols')
  // One attribute set per column, then merged back into runs.
  const settings = new Map<number, Record<string, string>>()
  for (const col of children(cols, 'col')) {
    const min = numAttr(col, 'min') ?? 1
    const max = numAttr(col, 'max') ?? min
    const attributes: Record<string, string> = {}
    for (let i = 0; i < col.attributes.length; i++) {
      const a = col.attributes[i]
      if (a.name !== 'min' && a.name !== 'max') attributes[a.name] = a.value
    }
    for (let c = min; c <= Math.min(max, 16384); c++) settings.set(c - 1, { ...attributes })
  }
  for (const c of touched) {
    const entry = settings.get(c) ?? {}
    const level = levels.get(c)
    if (level) entry.outlineLevel = String(Math.min(7, level))
    if (hidden.has(c)) entry.hidden = '1'
    if (flags.has(c)) entry.collapsed = '1'
    if (!entry.width) entry.width = String(((sheet.data.columnData?.[c]?.w ?? sheet.data.defaultColumnWidth ?? 88) - 5) / 7)
    settings.set(c, entry)
  }
  const sorted = [...settings.entries()].sort((a, b) => a[0] - b[0])
  const runs: Array<{ min: number; max: number; attrs: Record<string, string> }> = []
  for (const [c, attrs] of sorted) {
    const last = runs[runs.length - 1]
    if (last && last.max === c && JSON.stringify(last.attrs) === JSON.stringify(attrs)) last.max = c + 1
    else runs.push({ min: c + 1, max: c + 1, attrs })
  }
  const markup = `<cols>${runs.map((run) => `<col min="${run.min}" max="${run.max}"${Object.entries(run.attrs).map(([k, v]) => ` ${k}="${v}"`).join('')}/>`).join('')}</cols>`
  const [el] = fragment(sheet.doc, markup)
  if (cols) root.removeChild(cols)
  cols = el
  insertOrdered(root, cols, WORKSHEET_ORDER)
  return Math.max(0, ...levels.values())
}

export function exportOutline(ctx: ExportContext): void {
  const stored = ctx.resources[TOOLS_RESOURCE] as { sheets?: Record<string, { outline?: SheetOutline; pageBreaks?: boolean }> } | undefined
  for (const sheet of ctx.sheets) {
    const outline = stored?.sheets?.[sheet.id]?.outline
    if (!outline) continue
    const rowLevel = outline.rows ? exportRows(sheet, outline.rows) : 0
    const columnLevel = outline.columns ? exportColumns(sheet, outline.columns) : 0
    if (!rowLevel && !columnLevel) continue
    if (rowLevel > 7 || columnLevel > 7) ctx.report.approximated(PART, 'Groups nested deeper than Excel\'s 7 levels were flattened to level 7')
    const root = sheet.doc.documentElement
    let sheetPr = child(root, 'sheetPr')
    if (!sheetPr) {
      ;[sheetPr] = fragment(sheet.doc, '<sheetPr/>')
      insertOrdered(root, sheetPr, WORKSHEET_ORDER)
    }
    let outlinePr = child(sheetPr, 'outlinePr')
    if (!outlinePr) {
      ;[outlinePr] = fragment(sheet.doc, '<outlinePr/>')
      // outlinePr follows tabColor in CT_SheetPr.
      const pageSetUpPr = child(sheetPr, 'pageSetUpPr')
      if (pageSetUpPr) sheetPr.insertBefore(outlinePr, pageSetUpPr)
      else sheetPr.appendChild(outlinePr)
    }
    outlinePr.setAttribute('summaryBelow', outline.rows?.summaryAfter === false ? '0' : '1')
    outlinePr.setAttribute('summaryRight', outline.columns?.summaryAfter === false ? '0' : '1')
    const format = child(root, 'sheetFormatPr')
    if (format) {
      if (rowLevel) format.setAttribute('outlineLevelRow', String(Math.min(7, rowLevel)))
      if (columnLevel) format.setAttribute('outlineLevelCol', String(Math.min(7, columnLevel)))
    }
  }
}
