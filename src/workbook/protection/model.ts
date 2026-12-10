/**
 * Sheet and workbook protection as Excel defines it. Pure.
 *
 * State is kept in Excel's own terms so it goes to .xlsx unchanged: the
 * <sheetProtection> attributes (flags plus the password hash, never the
 * password), which cells are unlocked, and the allow-edit ranges. On a
 * protected sheet a cell can be edited when it is unlocked, or inside an
 * allow-edit range (one with a password only after that password has been
 * given in this session).
 */
import type { CellRange } from '../../io/a1'
import { parseArea, parseSqref, sqrefOut } from '../../io/xlsx/ranges'

export interface AllowEditRange {
  name: string
  /** Space-separated A1 areas. */
  sqref: string
  /** Hash attributes (algorithmName/hashValue/saltValue/spinCount, or legacy `password`); absent = no password. */
  hash?: Record<string, string>
}

export interface SheetProtection {
  /** <sheetProtection> attributes when the sheet is protected (sheet="1"), else null. */
  attrs: Record<string, string> | null
  /** A1 areas whose cells are not locked (Format Cells > Protection). */
  unlocked: string[]
  /** A1 areas whose formulas are hidden while protected. */
  hiddenFormulas: string[]
  ranges: AllowEditRange[]
}

export interface ProtectionState {
  version: 1
  sheets: Record<string, SheetProtection>
  /** <workbookProtection> attributes when the workbook structure is protected, else null. */
  workbook: Record<string, string> | null
}

export const emptyProtection = (): ProtectionState => ({ version: 1, sheets: {}, workbook: null })
export const emptySheet = (): SheetProtection => ({ attrs: null, unlocked: [], hiddenFormulas: [], ranges: [] })

const isOn = (value: string | undefined) => value === '1' || value === 'true'

const strings = (value: unknown): string[] => (Array.isArray(value) ? value.filter((v): v is string => typeof v === 'string') : [])
const record = (value: unknown): Record<string, string> | null => {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return null
  return Object.fromEntries(Object.entries(value).filter(([, v]) => typeof v === 'string')) as Record<string, string>
}

export function readProtection(raw: unknown): ProtectionState {
  const state = emptyProtection()
  if (!raw || typeof raw !== 'object') return state
  const source = raw as { sheets?: unknown; workbook?: unknown }
  for (const [id, value] of Object.entries((source.sheets as Record<string, unknown>) ?? {})) {
    if (!value || typeof value !== 'object') continue
    const entry = value as Partial<Record<keyof SheetProtection, unknown>>
    const ranges = Array.isArray(entry.ranges)
      ? entry.ranges.flatMap((r): AllowEditRange[] => {
          const item = r as Partial<AllowEditRange> | null
          if (!item || typeof item.name !== 'string' || typeof item.sqref !== 'string') return []
          const hash = record(item.hash)
          return [{ name: item.name, sqref: item.sqref, ...(hash ? { hash } : {}) }]
        })
      : []
    state.sheets[id] = { attrs: record(entry.attrs), unlocked: strings(entry.unlocked), hiddenFormulas: strings(entry.hiddenFormulas), ranges }
  }
  state.workbook = record(source.workbook)
  return state
}

export const isProtectionEmpty = (state: ProtectionState) =>
  !state.workbook && Object.values(state.sheets).every((sheet) => !sheet.attrs && !sheet.unlocked.length && !sheet.hiddenFormulas.length && !sheet.ranges.length)

/** What the xlsx importer kept in SHEET_XLSX_EXTRAS_PLUGIN (src/io/xlsx/extras.ts). */
interface ImportedExtras {
  sheets?: Record<string, { protection?: Record<string, string>; unlocked?: string[]; hiddenFormulas?: string[]; protectedRanges?: string }>
  workbook?: { protection?: Record<string, string> }
}

/** Builds the state from protection an Excel file had, so it can be enforced and lifted. */
export function fromImported(extras: ImportedExtras | null | undefined): ProtectionState {
  const state = emptyProtection()
  for (const [id, sheet] of Object.entries(extras?.sheets ?? {})) {
    if (!sheet.protection && !sheet.unlocked && !sheet.protectedRanges) continue
    state.sheets[id] = {
      attrs: sheet.protection && isOn(sheet.protection.sheet) ? { ...sheet.protection } : null,
      unlocked: [...(sheet.unlocked ?? [])],
      hiddenFormulas: [...(sheet.hiddenFormulas ?? [])],
      ranges: parseProtectedRanges(sheet.protectedRanges),
    }
  }
  const book = extras?.workbook?.protection
  if (book && isOn(book.lockStructure)) state.workbook = { ...book }
  return state
}

/** <protectedRanges> XML -> allow-edit ranges (regex: the XML came from our own importer). */
export function parseProtectedRanges(xmlText: string | undefined): AllowEditRange[] {
  if (!xmlText) return []
  const out: AllowEditRange[] = []
  for (const match of xmlText.matchAll(/<(?:\w+:)?protectedRange\b([^>]*?)\/?>/g)) {
    const attrs: Record<string, string> = {}
    for (const a of match[1].matchAll(/([\w:]+)="([^"]*)"/g)) attrs[a[1]] = a[2].replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&')
    if (!attrs.sqref) continue
    const { sqref, name, ...rest } = attrs
    const hashKeys = ['algorithmName', 'hashValue', 'saltValue', 'spinCount', 'password']
    const hash = Object.fromEntries(Object.entries(rest).filter(([k]) => hashKeys.includes(k)))
    out.push({ name: name ?? 'Range', sqref, ...(Object.keys(hash).length ? { hash } : {}) })
  }
  return out
}

const escapeAttr = (value: string) => value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')

/** Allow-edit ranges -> <protectedRanges> XML. */
export function protectedRangesXml(ranges: AllowEditRange[]): string {
  if (!ranges.length) return ''
  const items = ranges.map((range) => {
    const attrs = { ...(range.hash ?? {}), sqref: range.sqref, name: range.name }
    return `<protectedRange${Object.entries(attrs).map(([k, v]) => ` ${k}="${escapeAttr(v)}"`).join('')}/>`
  })
  return `<protectedRanges>${items.join('')}</protectedRanges>`
}

/**
 * Excel's "Allow all users of this worksheet to" list. `attr` is the
 * <sheetProtection> attribute; "1" there means the action is NOT allowed.
 * `byDefault` is what Excel's dialog starts with.
 */
export const SHEET_ACTIONS = [
  { attr: 'selectLockedCells', label: 'Select locked cells', byDefault: true },
  { attr: 'selectUnlockedCells', label: 'Select unlocked cells', byDefault: true },
  { attr: 'formatCells', label: 'Format cells', byDefault: false },
  { attr: 'formatColumns', label: 'Format columns', byDefault: false },
  { attr: 'formatRows', label: 'Format rows', byDefault: false },
  { attr: 'insertColumns', label: 'Insert columns', byDefault: false },
  { attr: 'insertRows', label: 'Insert rows', byDefault: false },
  { attr: 'insertHyperlinks', label: 'Insert hyperlinks', byDefault: false },
  { attr: 'deleteColumns', label: 'Delete columns', byDefault: false },
  { attr: 'deleteRows', label: 'Delete rows', byDefault: false },
  { attr: 'sort', label: 'Sort', byDefault: false },
  { attr: 'autoFilter', label: 'Use AutoFilter', byDefault: false },
  { attr: 'pivotTables', label: 'Use PivotTable & PivotChart', byDefault: false },
  { attr: 'objects', label: 'Edit objects', byDefault: false },
  { attr: 'scenarios', label: 'Edit scenarios', byDefault: false },
] as const

export type SheetAction = (typeof SHEET_ACTIONS)[number]['attr']

/** Excel's defaults when an attribute is absent: these are locked unless set to 0. */
const LOCKED_BY_DEFAULT = new Set<string>(['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables'])

/** True when the protection lets users do `action`. */
export function allows(attrs: Record<string, string> | null, action: SheetAction): boolean {
  if (!attrs) return true
  const value = attrs[action]
  if (value === undefined) return !LOCKED_BY_DEFAULT.has(action)
  return !isOn(value)
}

/** <sheetProtection> attributes for a set of allowed actions (hash added separately). */
export function protectionAttrs(allowed: Partial<Record<SheetAction, boolean>>): Record<string, string> {
  const attrs: Record<string, string> = { sheet: '1' }
  for (const action of SHEET_ACTIONS) {
    const allow = allowed[action.attr] ?? action.byDefault
    const lockedByDefault = LOCKED_BY_DEFAULT.has(action.attr)
    if (lockedByDefault && allow) attrs[action.attr] = '0'
    if (!lockedByDefault && !allow) attrs[action.attr] = '1'
  }
  return attrs
}

export function allowedActions(attrs: Record<string, string> | null): Record<SheetAction, boolean> {
  return Object.fromEntries(SHEET_ACTIONS.map((action) => [action.attr, attrs ? allows(attrs, action.attr) : action.byDefault])) as Record<SheetAction, boolean>
}

const inside = (range: CellRange, row: number, column: number) => row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn

export function inAreas(areas: string[], row: number, column: number): boolean {
  return areas.some((text) => {
    const range = parseArea(text)
    return !!range && inside(range, row, column)
  })
}

/** The allow-edit range a cell is in, if any. */
export function allowEditRangeAt(sheet: SheetProtection, row: number, column: number): AllowEditRange | null {
  return sheet.ranges.find((range) => parseSqref(range.sqref).some((r) => inside(r, row, column))) ?? null
}

export type CellAccess = { editable: true } | { editable: false; range?: AllowEditRange }

/**
 * Whether a cell may be edited. `unlockedRanges` are the names of password
 * ranges unlocked in this session.
 */
export function cellAccess(sheet: SheetProtection | undefined, row: number, column: number, unlockedRanges: ReadonlySet<string> = new Set()): CellAccess {
  if (!sheet?.attrs) return { editable: true }
  if (inAreas(sheet.unlocked, row, column)) return { editable: true }
  const range = allowEditRangeAt(sheet, row, column)
  if (range && (!range.hash || unlockedRanges.has(range.name))) return { editable: true }
  return range ? { editable: false, range } : { editable: false }
}

/** True when every cell of the cell is unlocked (for "Lock Cell" showing as on/off). */
export function isLocked(sheet: SheetProtection | undefined, row: number, column: number): boolean {
  return !inAreas(sheet?.unlocked ?? [], row, column)
}

/** Rectangle `a` minus rectangle `b`, as up to four rectangles. */
export function subtract(a: CellRange, b: CellRange): CellRange[] {
  if (b.startRow > a.endRow || b.endRow < a.startRow || b.startColumn > a.endColumn || b.endColumn < a.startColumn) return [a]
  const out: CellRange[] = []
  if (a.startRow < b.startRow) out.push({ ...a, endRow: b.startRow - 1 })
  if (a.endRow > b.endRow) out.push({ ...a, startRow: b.endRow + 1 })
  const top = Math.max(a.startRow, b.startRow)
  const bottom = Math.min(a.endRow, b.endRow)
  if (a.startColumn < b.startColumn) out.push({ startRow: top, endRow: bottom, startColumn: a.startColumn, endColumn: b.startColumn - 1 })
  if (a.endColumn > b.endColumn) out.push({ startRow: top, endRow: bottom, startColumn: b.endColumn + 1, endColumn: a.endColumn })
  return out
}

/** Unlocked areas after locking (lock=true) or unlocking the ranges. */
export function setLocked(unlocked: string[], ranges: CellRange[], lock: boolean): string[] {
  let areas = unlocked.flatMap((text) => {
    const range = parseArea(text)
    return range ? [range as CellRange] : []
  })
  for (const range of ranges) areas = areas.flatMap((area) => subtract(area, range))
  if (!lock) areas.push(...ranges)
  return areas.map((area) => sqrefOut([area]))
}
