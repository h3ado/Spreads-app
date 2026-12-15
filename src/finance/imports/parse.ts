/**
 * A bank or accounting file's text → rows of text and what it is (CSV with its delimiter, or
 * an OFX/QFX statement), with caps so a hostile file cannot exhaust memory. Read locally:
 * the file never leaves the browser. Pure.
 */
import { parseCsv } from '../../io/csv'
import { isOfx, type OfxStatement, ofxRows, parseOfx } from './ofx'
import { detectLayout, type LayoutDetection, type PresetId } from './presets'

export const MAX_FILE_BYTES = 50 * 1024 * 1024
export const MAX_ROWS = 1_000_000
export const MAX_COLUMNS = 200

export interface ReadFile {
  kind: 'csv' | 'ofx'
  delimiter: string
  detection: LayoutDetection
  ofx: OfxStatement | null
  warnings: string[]
}

/** The delimiter used most consistently over the first lines (outside quotes). */
export function sniffDelimiter(text: string): string {
  const lines = text.slice(0, 20_000).split(/\r?\n/).filter((l) => l.trim()).slice(0, 30)
  let best = ','
  let bestScore = -1
  for (const d of [',', ';', '\t', '|']) {
    const counts = lines.map((l) => {
      let n = 0
      let quoted = false
      for (const ch of l) {
        if (ch === '"') quoted = !quoted
        else if (ch === d && !quoted) n++
      }
      return n
    })
    const nonZero = counts.filter((c) => c > 0)
    if (!nonZero.length) continue
    // Most lines with the same count wins (title lines above the header may have none).
    const mode = [...new Set(nonZero)].map((c) => ({ c, n: nonZero.filter((x) => x === c).length })).sort((a, b) => b.n - a.n || b.c - a.c)[0]
    const score = mode.n * 10 + mode.c
    if (score > bestScore) {
      best = d
      bestScore = score
    }
  }
  return best
}

/** Reads a file's text into rows and recognises its layout (or the forced preset's). */
export function readBankFile(text: string, forced?: PresetId): ReadFile | string {
  if (text.length > MAX_FILE_BYTES) return `The file is larger than ${MAX_FILE_BYTES / 1024 / 1024} MB. Import it with Data › Import File instead.`
  const warnings: string[] = []
  if (isOfx(text)) {
    const ofx = parseOfx(text)
    if (typeof ofx === 'string') return ofx
    const rows = ofxRows(ofx)
    const detection = detectLayout(rows, 'ofx')
    return { kind: 'ofx', delimiter: '', detection: { ...detection, preset: 'ofx' }, ofx, warnings: [...ofx.warnings] }
  }
  if (/\0/.test(text.slice(0, 4096))) return 'This looks like a binary file, not a CSV, OFX or QFX file.'
  const delimiter = sniffDelimiter(text)
  let rows = parseCsv(text, delimiter)
  if (rows.length > MAX_ROWS) {
    warnings.push(`Only the first ${MAX_ROWS.toLocaleString('en-US')} rows were read.`)
    rows = rows.slice(0, MAX_ROWS)
  }
  if (rows.some((r) => r.length > MAX_COLUMNS)) {
    warnings.push(`Rows were cut to ${MAX_COLUMNS} columns.`)
    rows = rows.map((r) => r.slice(0, MAX_COLUMNS))
  }
  rows = rows.map((r) => r.map((cell) => (cell.length > 2000 ? cell.slice(0, 2000) : cell)))
  if (!rows.some((r) => r.some((c) => c.trim()))) return 'The file is empty.'
  const detection = detectLayout(rows, forced === 'ofx' ? undefined : forced)
  return { kind: 'csv', delimiter, detection, ofx: null, warnings }
}
