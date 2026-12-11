/**
 * `__XLINK(file, sheet, ref)`: the value of a reference to another workbook,
 * read from the link cache. Users never type it: rewrite.ts turns
 * `[Book2.xlsx]Sheet1!A1:B3` into `__XLINK("Book2.xlsx","Sheet1","A1:B3")`
 * for the engine only, while the cell keeps the text as typed.
 *
 * Loaded on both threads like every custom function (no DOM imports). The UI
 * thread owns the cache (src/links/store.ts) and posts a copy to the formula
 * worker whenever it changes, then recalculates.
 *
 * Results follow Excel with a closed workbook: an empty cell reads as 0 (as a
 * single value) or blank (inside a range); an unknown file or sheet is #REF!.
 * Functions that need a real range (SUMIF, OFFSET...) get an array, which is
 * also what Excel gives them from a closed workbook (#VALUE!).
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { blank, describe, error, ErrorType, FunctionType, fromPrimitive, grid, isError, number, type Primitive, scalar, toText } from '../functions/helpers'
import { parseCell } from '../io/a1'
import { type CachedValue, type LinkBook, rangeOf, resolveName } from './model'
import { fileKey } from './refs'

export const LINKS_CACHE_MESSAGE = 'spreadsheet-app.links.cache'

interface CachedSheet {
  cells: Map<string, CachedValue>
  endRow: number
  endColumn: number
}

interface CachedBook {
  book: LinkBook
  sheets: Map<string, CachedSheet>
}

const cache = new Map<string, CachedBook>()

/** Replaces the cache (every workbook's links, merged by file name). */
export function setLinkBooks(books: LinkBook[]): void {
  cache.clear()
  for (const book of books) {
    const sheets = new Map<string, CachedSheet>()
    for (const sheet of book.sheets) {
      let endRow = -1
      let endColumn = -1
      const cells = new Map<string, CachedValue>()
      for (const [address, value] of Object.entries(sheet.cells)) {
        const at = parseCell(address)
        if (!at) continue
        cells.set(address.replace(/\$/g, '').toUpperCase(), value)
        if (at.row > endRow) endRow = at.row
        if (at.column > endColumn) endColumn = at.column
      }
      sheets.set(sheet.name.toLowerCase(), { cells, endRow, endColumn })
    }
    cache.set(fileKey(book.file), { book, sheets })
  }
}

/** Worker side: take the cache the UI thread posts. */
export function installLinksWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void; document?: unknown }
  if (scope.document) return
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown; books?: LinkBook[] } | null
    if (data?.type === LINKS_CACHE_MESSAGE && Array.isArray(data.books)) setLinkBooks(data.books)
  })
}

function toValue(value: CachedValue | undefined, inRange: boolean): BaseValueObject {
  if (value === undefined || value === null) return inRange ? blank() : number(0)
  if (typeof value === 'object') return error((Object.values(ErrorType) as string[]).includes(value.e) ? value.e as ErrorType : ErrorType.NA)
  return fromPrimitive(value as Primitive)
}

const COLUMN_LETTERS = (index: number) => {
  let n = index + 1
  let name = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

/** Most cells one reference returns (a whole column of a big cached sheet is cut to the cached extent anyway). */
const MAX_CELLS = 2_000_000

export function lookupExternal(file: string, sheetName: string, ref: string): BaseValueObject {
  const entry = cache.get(fileKey(file))
  if (!entry) return error(ErrorType.REF)
  let sheetKey = sheetName
  let target = ref
  if (!rangeOf(ref)) {
    // A defined name in the other workbook.
    const resolved = resolveName(entry.book, ref, sheetName)
    if (!resolved) return error(ErrorType.REF)
    sheetKey = resolved.sheet
    target = resolved.ref
  }
  const sheet = entry.sheets.get(sheetKey.toLowerCase())
  if (!sheet) return error(ErrorType.REF)
  const range = rangeOf(target, Math.max(0, sheet.endRow), Math.max(0, sheet.endColumn))
  if (!range) return error(ErrorType.REF)
  if (range.startRow === range.endRow && range.startColumn === range.endColumn) {
    return toValue(sheet.cells.get(`${COLUMN_LETTERS(range.startColumn)}${range.startRow + 1}`), false)
  }
  if ((range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1) > MAX_CELLS) return error(ErrorType.NUM)
  const rows: BaseValueObject[][] = []
  for (let r = range.startRow; r <= range.endRow; r++) {
    const row: BaseValueObject[] = []
    for (let c = range.startColumn; c <= range.endColumn; c++) row.push(toValue(sheet.cells.get(`${COLUMN_LETTERS(c)}${r + 1}`), true))
    rows.push(row)
  }
  return grid(rows)
}

export class XLink extends BaseFunction {
  override minParams = 3
  override maxParams = 3

  override calculate(file: FunctionVariantType, sheet: FunctionVariantType, ref: FunctionVariantType): BaseValueObject {
    const parts = [file, sheet, ref].map((arg) => toText(scalar(arg)))
    for (const part of parts) if (isError(part)) return part
    const [f, s, r] = parts as string[]
    return lookupExternal(f, s, r)
  }
}

/** Help text (the function is what `[Book.xlsx]Sheet!A1` becomes; typing the reference is the normal way). */
export const xlinkDescription = describe('__XLINK', FunctionType.Lookup, 'Value saved for a reference to another workbook (what [Book.xlsx]Sheet1!A1 calculates through)', [
  ['file', 'The linked workbook\'s file name', '"Book2.xlsx"'],
  ['sheet', 'Sheet name in that workbook', '"Sheet1"'],
  ['reference', 'Cell, range or defined name', '"A1:B3"'],
])
