import type { IDocumentData, IStyleData, ITextRun } from '@univerjs/presets'
import type ExcelJS from 'exceljs'
import { fontIn, fontOut } from './styles'

/**
 * Rich text in cells: text in runs with different fonts or colours.
 *
 * Univer keeps such a cell as a small document (`p`): the text as a data stream
 * ending in "\r\n" plus text runs that give each stretch its style. Excel keeps
 * runs (<r><rPr/><t/></r>) in the shared string or inline string.
 */

/** A minimal one-paragraph cell document around `text`. */
export function cellDocument(text: string, extra: Partial<NonNullable<IDocumentData['body']>> = {}): IDocumentData {
  // Univer documents use \r for paragraph breaks inside a cell.
  const stream = text.replace(/\r\n|\n/g, '\r')
  return {
    id: 'd',
    documentStyle: {},
    body: {
      dataStream: `${stream}\r\n`,
      textRuns: [],
      paragraphs: [{ startIndex: stream.length }],
      customRanges: [],
      ...extra,
    },
  } as unknown as IDocumentData
}

/** Runs from the file as a cell document, or null when every run looks the same (plain text then). */
export function richTextIn(runs: ExcelJS.RichText[], theme: readonly string[]): IDocumentData | null {
  if (!runs.length) return null
  const styled = runs.map((run) => ({ text: run.text ?? '', style: run.font ? fontIn(run.font, theme) : {} }))
  const keys = new Set(styled.map((run) => JSON.stringify(run.style)))
  if (keys.size < 2) return null
  const doc = cellDocument(styled.map((run) => run.text).join(''))
  const textRuns: ITextRun[] = []
  let at = 0
  for (const run of styled) {
    const length = run.text.replace(/\r\n/g, '\n').length
    if (length && Object.keys(run.style).length) textRuns.push({ st: at, ed: at + length, ts: run.style as ITextRun['ts'] })
    at += length
  }
  doc.body!.textRuns = textRuns
  return doc
}

/** A cell document as Excel rich-text runs, or null when it has no styled runs. */
export function richTextOut(p: IDocumentData): ExcelJS.RichText[] | null {
  const body = p.body
  const runs = body?.textRuns ?? []
  if (!body?.dataStream || !runs.length) return null
  const text = body.dataStream.replace(/\r\n$/, '')
  const out: ExcelJS.RichText[] = []
  const plain = (from: number, to: number) => {
    if (to > from) out.push({ text: text.slice(from, to).replace(/\r/g, '\n') })
  }
  let at = 0
  for (const run of [...runs].sort((a, b) => a.st - b.st)) {
    const st = Math.max(at, run.st)
    const ed = Math.min(text.length, run.ed)
    if (ed <= st) continue
    plain(at, st)
    const font = fontOut((run.ts ?? {}) as IStyleData)
    out.push(Object.keys(font).length ? { text: text.slice(st, ed).replace(/\r/g, '\n'), font } : { text: text.slice(st, ed).replace(/\r/g, '\n') })
    at = ed
  }
  plain(at, text.length)
  return out.some((run) => run.font) ? out : null
}
