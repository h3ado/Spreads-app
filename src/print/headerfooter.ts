/**
 * Excel header and footer codes.
 *
 * A header is one string with up to three sections (&L left, &C centre, &R
 * right; text before any of them is centred) holding fields and formatting:
 *
 *   &P page number (&P+n, &P-n)   &N number of pages   &D date   &T time
 *   &F file name   &Z file path   &A sheet name   && an ampersand
 *   &B bold   &I italic   &U underline   &E double underline   &S strikethrough
 *   &X superscript   &Y subscript   &"Font,Style" font   &nn size in points
 *   &Krrggbb colour   &G picture (not printed here)
 *
 * The formatting codes toggle, as in Excel. Pure: no DOM.
 */
import type { HeaderFooter } from './model'

export interface HFRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: 'single' | 'double'
  strike?: boolean
  superscript?: boolean
  subscript?: boolean
  /** Points. */
  size?: number
  font?: string
  /** #rrggbb */
  color?: string
}

export interface HFSections {
  left: HFRun[]
  center: HFRun[]
  right: HFRun[]
}

export interface HFContext {
  page: number
  pages: number
  date: Date
  /** Workbook name without folder. */
  file: string
  sheet: string
  /** Folder of the workbook, when known. */
  path?: string
}

export const DEFAULT_HF_SIZE = 11
export const DEFAULT_HF_FONT = 'Calibri'

export function formatHFDate(date: Date): string {
  return `${date.getMonth() + 1}/${date.getDate()}/${date.getFullYear()}`
}

export function formatHFTime(date: Date): string {
  const hours = date.getHours()
  const minutes = String(date.getMinutes()).padStart(2, '0')
  return `${hours % 12 || 12}:${minutes} ${hours < 12 ? 'AM' : 'PM'}`
}

interface State {
  bold: boolean
  italic: boolean
  underline: 'single' | 'double' | null
  strike: boolean
  superscript: boolean
  subscript: boolean
  size: number | null
  font: string | null
  color: string | null
}

const fresh = (): State => ({ bold: false, italic: false, underline: null, strike: false, superscript: false, subscript: false, size: null, font: null, color: null })

/**
 * Splits a code string into its three sections with fields filled in. Without
 * a context the fields stay as placeholders (&P shows as "[Page]"), which is
 * what the header editor shows.
 */
export function parseHeaderFooter(code: string | undefined, ctx?: HFContext): HFSections {
  const sections: HFSections = { left: [], center: [], right: [] }
  if (!code) return sections
  let section: keyof HFSections = 'center'
  let state = fresh()
  let buffer = ''
  const flush = () => {
    if (!buffer) return
    const run: HFRun = { text: buffer }
    if (state.bold) run.bold = true
    if (state.italic) run.italic = true
    if (state.underline) run.underline = state.underline
    if (state.strike) run.strike = true
    if (state.superscript) run.superscript = true
    if (state.subscript) run.subscript = true
    if (state.size) run.size = state.size
    if (state.font) run.font = state.font
    if (state.color) run.color = state.color
    const runs = sections[section]
    const last = runs[runs.length - 1]
    // Neighbouring text with the same formatting is one run.
    if (last && JSON.stringify({ ...last, text: '' }) === JSON.stringify({ ...run, text: '' })) last.text += run.text
    else runs.push(run)
    buffer = ''
  }
  const field = (value: string) => {
    buffer += value
  }
  let i = 0
  while (i < code.length) {
    const ch = code[i]
    if (ch !== '&') {
      buffer += ch
      i++
      continue
    }
    const next = code[i + 1]
    if (next === undefined) {
      i++
      continue
    }
    const upper = next.toUpperCase()
    i += 2
    if (next === '&') {
      buffer += '&'
    } else if (upper === 'L' || upper === 'C' || upper === 'R') {
      flush()
      section = upper === 'L' ? 'left' : upper === 'C' ? 'center' : 'right'
      // Each section starts with plain formatting.
      state = fresh()
    } else if (upper === 'P' || upper === 'N') {
      let value = upper === 'P' ? ctx?.page : ctx?.pages
      const offset = upper === 'P' ? /^([+-])(\d+)/.exec(code.slice(i)) : null
      if (offset) {
        i += offset[0].length
        if (value !== undefined) value += (offset[1] === '-' ? -1 : 1) * Number(offset[2])
      }
      field(value !== undefined ? String(value) : upper === 'P' ? '[Page]' : '[Pages]')
    } else if (upper === 'D') {
      field(ctx ? formatHFDate(ctx.date) : '[Date]')
    } else if (upper === 'T') {
      field(ctx ? formatHFTime(ctx.date) : '[Time]')
    } else if (upper === 'F') {
      field(ctx ? ctx.file : '[File]')
    } else if (upper === 'Z') {
      field(ctx ? ctx.path ?? '' : '[Path]')
    } else if (upper === 'A') {
      field(ctx ? ctx.sheet : '[Tab]')
    } else if (upper === 'G') {
      // Pictures in headers are not kept by the importer; nothing to print.
    } else if ('BIUESXY'.includes(upper)) {
      flush()
      if (upper === 'B') state.bold = !state.bold
      else if (upper === 'I') state.italic = !state.italic
      else if (upper === 'U') state.underline = state.underline === 'single' ? null : 'single'
      else if (upper === 'E') state.underline = state.underline === 'double' ? null : 'double'
      else if (upper === 'S') state.strike = !state.strike
      else if (upper === 'X') {
        state.superscript = !state.superscript
        state.subscript = false
      } else {
        state.subscript = !state.subscript
        state.superscript = false
      }
    } else if (next === '"') {
      const close = code.indexOf('"', i)
      const spec = close >= 0 ? code.slice(i, close) : code.slice(i)
      i = close >= 0 ? close + 1 : code.length
      flush()
      const [family, style = ''] = spec.split(',')
      if (family && family !== '-') state.font = family.trim()
      const lower = style.toLowerCase()
      if (lower) {
        state.bold = /bold/.test(lower)
        state.italic = /italic|oblique/.test(lower)
      }
    } else if (/\d/.test(next)) {
      const digits = /^\d+/.exec(code.slice(i - 1))![0]
      i = i - 1 + digits.length
      flush()
      state.size = Math.max(1, Math.min(409, Number(digits)))
    } else if (upper === 'K') {
      const hex = /^[0-9A-Fa-f]{6}/.exec(code.slice(i))
      const theme = /^\d\d[+-]\d{3}/.exec(code.slice(i))
      flush()
      if (hex) {
        state.color = `#${hex[0].toLowerCase()}`
        i += 6
      } else if (theme) {
        i += theme[0].length
      }
    } else {
      // Unknown code: Excel shows nothing for it.
    }
  }
  flush()
  return sections
}

export function plainText(runs: HFRun[]): string {
  return runs.map((run) => run.text).join('')
}

export function isEmptySections(sections: HFSections): boolean {
  return !plainText(sections.left).trim() && !plainText(sections.center).trim() && !plainText(sections.right).trim()
}

/** Joins three sections back into one code string (for the editor's three boxes). */
export function joinSections(left: string, center: string, right: string): string {
  return `${left ? `&L${left}` : ''}${center ? `&C${center}` : ''}${right ? `&R${right}` : ''}`
}

/** The raw code text of each section (formatting codes kept), for the editor's three boxes. */
export function splitSections(code: string | undefined): { left: string; center: string; right: string } {
  const out = { left: '', center: '', right: '' }
  if (!code) return out
  let section: keyof typeof out = 'center'
  let i = 0
  let start = 0
  const take = (end: number) => {
    out[section] += code.slice(start, end)
  }
  while (i < code.length) {
    if (code[i] === '&') {
      const next = code[i + 1]?.toUpperCase()
      if (next === 'L' || next === 'C' || next === 'R') {
        take(i)
        section = next === 'L' ? 'left' : next === 'C' ? 'center' : 'right'
        i += 2
        start = i
        continue
      }
      if (next === '"') {
        const close = code.indexOf('"', i + 2)
        i = close >= 0 ? close + 1 : code.length
        continue
      }
      i += 2
      continue
    }
    i++
  }
  take(code.length)
  return out
}

/** Which header and footer apply to a page: first page and odd/even pages can differ. */
export function headerFooterFor(hf: HeaderFooter | undefined, pageOfSheet: number, pageNumber: number): { header?: string; footer?: string } {
  if (!hf) return {}
  if (hf.differentFirst && pageOfSheet === 0) return { header: hf.firstHeader, footer: hf.firstFooter }
  if (hf.differentOddEven && pageNumber % 2 === 0) return { header: hf.evenHeader, footer: hf.evenFooter }
  return { header: hf.oddHeader, footer: hf.oddFooter }
}

/** Tallest line of a header or footer, in points (before scaling with the document). */
export function sectionsHeight(sections: HFSections): number {
  let tallest = 0
  for (const runs of [sections.left, sections.center, sections.right]) {
    const lines = plainText(runs).split('\n').length
    const size = Math.max(DEFAULT_HF_SIZE, ...runs.map((run) => run.size ?? DEFAULT_HF_SIZE))
    tallest = Math.max(tallest, lines * size * 1.2)
  }
  return tallest
}

/** Excel's built-in header and footer choices. */
export const HF_PRESETS: Array<{ label: string; code: string }> = [
  { label: '(none)', code: '' },
  { label: 'Page 1', code: '&CPage &P' },
  { label: 'Page 1 of ?', code: '&CPage &P of &N' },
  { label: 'Sheet name', code: '&C&A' },
  { label: 'Confidential, date, page', code: '&LConfidential&C&D&RPage &P' },
  { label: 'File name', code: '&C&F' },
  { label: 'Sheet name, page', code: '&C&A&RPage &P' },
  { label: 'File name, page', code: '&C&F&RPage &P' },
  { label: 'Prepared by, date, page', code: '&LPrepared by&C&D&RPage &P' },
]

/** Buttons of the custom header editor: label and the code each inserts. */
export const HF_CODES: Array<{ label: string; code: string; title: string }> = [
  { label: 'Page', code: '&P', title: 'Page number' },
  { label: 'Pages', code: '&N', title: 'Number of pages' },
  { label: 'Date', code: '&D', title: 'Current date' },
  { label: 'Time', code: '&T', title: 'Current time' },
  { label: 'File', code: '&F', title: 'File name' },
  { label: 'Sheet', code: '&A', title: 'Sheet name' },
  { label: 'B', code: '&B', title: 'Bold on/off' },
  { label: 'I', code: '&I', title: 'Italic on/off' },
  { label: 'U', code: '&U', title: 'Underline on/off' },
]
