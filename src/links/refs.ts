/**
 * References to other workbooks in formula text, the way Excel writes them:
 *
 *   [Book2.xlsx]Sheet1!A1          unquoted (file and sheet names without spaces)
 *   '[Book 2.xlsx]Sheet 1'!A1:B3   quoted
 *   'C:\Data\[Book2.xlsx]Sheet1'!A1  with the folder (a closed workbook in Excel)
 *   [Book2.xlsx]!Total             a workbook-level name in the other book
 *   [1]Sheet1!A1                   inside a file: the number of the external link part
 *
 * This module finds them (outside string literals), rewrites them for the
 * engine (`__XLINK("Book2.xlsx","Sheet1","A1:B3")`, see function.ts), and
 * converts between the file-name form the app keeps in cells and the index
 * form Excel stores in .xlsx files. Pure: no engine, no DOM.
 */

export interface ExternalReference {
  /** Position of the whole reference in the formula text. */
  start: number
  end: number
  /** The file name as written, without folder (`Book2.xlsx`, or `1` in the index form). */
  file: string
  /** The folder before the file name, as written ('' when none). */
  folder: string
  /** Sheet name, '' for a workbook-level name. */
  sheet: string
  /** Cell, range, column/row range or defined name after the `!`, as written. */
  ref: string
  /** Whether the sheet part was in quotes. */
  quoted: boolean
}

const CELL = String.raw`\$?[A-Za-z]{1,3}\$?\d+`
const COLUMN = String.raw`\$?[A-Za-z]{1,3}`
const ROW = String.raw`\$?\d+`
const AFTER_BANG = new RegExp(String.raw`^(?:${CELL}(?::${CELL})?|${COLUMN}:${COLUMN}|${ROW}:${ROW}|[A-Za-z_\\][A-Za-z0-9_.\\?]*)(?![A-Za-z0-9_(])`)
const UNQUOTED = /\[([^\][']+)\]([A-Za-z0-9_.]*)!/y

/** Quick test before the full scan. */
const MAYBE = /\[[^\]]+\][^!]*!/

/** Every reference to another workbook in `formula`, in order. */
export function findExternalReferences(formula: string): ExternalReference[] {
  if (typeof formula !== 'string' || !MAYBE.test(formula)) return []
  const out: ExternalReference[] = []
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]
    if (ch === '"') {
      // String literal: skip, "" is an escaped quote.
      i++
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') i += 2
          else break
        } else i++
      }
      i++
      continue
    }
    if (ch === "'") {
      let j = i + 1
      let inner = ''
      while (j < formula.length) {
        if (formula[j] === "'") {
          if (formula[j + 1] === "'") {
            inner += "'"
            j += 2
            continue
          }
          break
        }
        inner += formula[j++]
      }
      const close = j
      if (formula[close + 1] === '!') {
        const m = /^(.*)\[([^\]]+)\](.*)$/.exec(inner)
        const ref = AFTER_BANG.exec(formula.slice(close + 2))
        if (m && ref) {
          out.push({ start: i, end: close + 2 + ref[0].length, folder: m[1], file: m[2], sheet: m[3], ref: ref[0], quoted: true })
          i = close + 2 + ref[0].length
          continue
        }
      }
      i = close + 1
      continue
    }
    if (ch === '[') {
      const before = i > 0 ? formula[i - 1] : ''
      // Not a structured reference (Table1[Column], [@Column]) or the inside of one.
      if (!/[A-Za-z0-9_.\]\[@]/.test(before)) {
        UNQUOTED.lastIndex = i
        const m = UNQUOTED.exec(formula)
        if (m) {
          const after = UNQUOTED.lastIndex
          const ref = AFTER_BANG.exec(formula.slice(after))
          if (ref) {
            out.push({ start: i, end: after + ref[0].length, folder: '', file: m[1], sheet: m[2], ref: ref[0], quoted: false })
            i = after + ref[0].length
            continue
          }
        }
      }
    }
    i++
  }
  return out
}

export function hasExternalReferences(formula: string): boolean {
  return findExternalReferences(formula).length > 0
}

/** How link files are matched: by file name, ignoring case and any folder. */
export function fileKey(file: string): string {
  return file.replace(/^.*[\\/]/, '').trim().toLowerCase()
}

const needsQuotes = (text: string) => !/^[A-Za-z0-9_.]*$/.test(text)
const quote = (text: string) => text.replace(/'/g, "''")

/** Writes one reference back as text. */
export function formatReference(ref: Pick<ExternalReference, 'file' | 'folder' | 'sheet' | 'ref'>, forceQuotes = false): string {
  const inner = `${ref.folder}[${ref.file}]${ref.sheet}`
  const quoted = forceQuotes || ref.folder !== '' || needsQuotes(ref.file) || needsQuotes(ref.sheet)
  return quoted ? `'${quote(inner)}'!${ref.ref}` : `${inner}!${ref.ref}`
}

function replaceAll(formula: string, refs: ExternalReference[], replace: (ref: ExternalReference) => string): string {
  let out = ''
  let at = 0
  for (const ref of refs) {
    out += formula.slice(at, ref.start) + replace(ref)
    at = ref.end
  }
  return out + formula.slice(at)
}

/** Name of the engine function that reads the link cache (registered in src/functions). */
export const XLINK_FUNCTION = '__XLINK'

const stringLiteral = (text: string) => `"${text.replace(/"/g, '""')}"`

/** What the engine sees: each external reference as a call that reads the link cache. */
export function rewriteExternalReferences(formula: string): string {
  const refs = findExternalReferences(formula)
  if (!refs.length) return formula
  return replaceAll(formula, refs, (ref) => `${XLINK_FUNCTION}(${stringLiteral(ref.file)},${stringLiteral(ref.sheet)},${stringLiteral(ref.ref.replace(/\$/g, ''))})`)
}

/** `[1]Sheet1!A1` -> `[Book2.xlsx]Sheet1!A1` (import). Indices with no file are left as they are. */
export function indexToFileForm(formula: string, fileOf: (index: number) => string | null): string {
  const refs = findExternalReferences(formula).filter((ref) => /^\d+$/.test(ref.file) && !ref.folder)
  if (!refs.length) return formula
  return replaceAll(formula, refs, (ref) => {
    const file = fileOf(Number(ref.file))
    return file ? formatReference({ ...ref, file }) : formula.slice(ref.start, ref.end)
  })
}

/** `[Book2.xlsx]Sheet1!A1` -> `[1]Sheet1!A1` (export). `indexOf` assigns numbers (from 1). */
export function fileToIndexForm(formula: string, indexOf: (ref: ExternalReference) => number): string {
  const refs = findExternalReferences(formula)
  if (!refs.length) return formula
  return replaceAll(formula, refs, (ref) => {
    if (/^\d+$/.test(ref.file) && !ref.folder) return formula.slice(ref.start, ref.end)
    const inner = `[${indexOf(ref)}]${ref.sheet}`
    return ref.sheet && needsQuotes(ref.sheet) ? `'${quote(inner)}'!${ref.ref}` : `${inner}!${ref.ref}`
  })
}

/** Replaces the file of every reference to `from` with `to` (Change Source). */
export function changeSource(formula: string, from: string, to: string): string {
  const key = fileKey(from)
  const refs = findExternalReferences(formula).filter((ref) => fileKey(ref.file) === key)
  if (!refs.length) return formula
  return replaceAll(formula, refs, (ref) => formatReference({ ...ref, file: to, folder: '' }))
}
