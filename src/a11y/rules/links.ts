/**
 * Unclear hyperlink text (Excel: Warning, "Unclear link text"). Screen reader
 * users often jump from link to link, hearing only the link text: "Click here"
 * or a raw web address says nothing about where the link goes.
 *
 * Links are the HYPERLINK custom ranges in a cell's rich text (Univer's form,
 * see src/io/xlsx/hyperlinks.ts) and HYPERLINK() formulas (their shown value).
 */
import type { ICellData } from '@univerjs/presets'
import { columnName } from '../../io/a1'
import type { A11yIssue } from '../model'
import { type A11ySnapshot, contextOf } from './context'

const HYPERLINK_RANGE = 0
const VAGUE = /^(click( here)?|here|click this|this|this link|link|links|more|read more|learn more|more info(rmation)?|details|go|go here|see here|open|url|website|page)[.!:]*$/i
const URL_LIKE = /^(https?:\/\/|ftp:\/\/|www\.|mailto:)\S+$/i

/** Why a link's text is unclear, or null when it reads fine. */
export function unclearLinkText(text: string, url?: string): string | null {
  const shown = text.trim()
  if (!shown) return 'has no text'
  if (VAGUE.test(shown)) return `says only "${shown}"`
  if (URL_LIKE.test(shown) || (url && shown.replace(/\/$/, '') === url.replace(/\/$/, ''))) return 'shows the raw address'
  return null
}

/** The links in a cell: each link's shown text and target. */
export function cellLinks(cell: ICellData): Array<{ text: string; url: string }> {
  const body = cell.p?.body
  const out: Array<{ text: string; url: string }> = []
  for (const range of body?.customRanges ?? []) {
    if (range.rangeType !== HYPERLINK_RANGE) continue
    const url = (range.properties as { url?: string } | undefined)?.url ?? ''
    out.push({ text: (body?.dataStream ?? '').slice(range.startIndex, range.endIndex + 1), url })
  }
  const formula = cell.f ?? ''
  const m = /^=\s*HYPERLINK\s*\(\s*"([^"]*)"/i.exec(formula)
  if (m) out.push({ text: cell.v === undefined || cell.v === null ? m[1] : String(cell.v), url: m[1] })
  return out
}

export function linkTextRule(snapshot: A11ySnapshot): A11yIssue[] {
  const ctx = contextOf(snapshot)
  const issues: A11yIssue[] = []
  for (const sheet of ctx.sheets) {
    ctx.eachCell(sheet, (row, column, cell) => {
      if (!cell.p?.body?.customRanges?.length && !/HYPERLINK/i.test(cell.f ?? '')) return
      for (const link of cellLinks(cell)) {
        const why = unclearLinkText(link.text, link.url)
        if (!why) continue
        const address = `${columnName(column)}${row + 1}`
        issues.push({
          id: `link-text:${sheet.id}:${address}`,
          rule: 'link-text',
          severity: 'warning',
          sheetId: sheet.id,
          range: { startRow: row, endRow: row, startColumn: column, endColumn: column },
          target: address,
          message: `The link in ${address} ${why}.`,
          howToFix: 'Edit the link so its text says where it goes ("2024 sales report", not "Click here" or the address).',
        })
        break
      }
    })
  }
  return issues
}
