import type { IWorkbookData } from '@univerjs/presets'
import { PDFDocument } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { FileReport } from '../../src/io/index'
import { embeddableImage, escapeMarkdown, notebookHtml, notebookMarkdown, notebookPages, type NotebookSnapshot } from '../../src/notebook/export'
import type { BlockResult } from '../../src/notebook/live'
import { type Block, newBlock, NOTEBOOK_RESOURCE, type NotebooksState } from '../../src/notebook/model'
import { writePdf } from '../../src/print/pdf'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const HOSTILE = '<script>alert(1)</script><img src=x onerror=alert(2)>"\'&amp;'
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

function b<T extends Block['type']>(type: T, patch: Partial<Block> = {}): Extract<Block, { type: T }> {
  return newBlock(type, patch) as Extract<Block, { type: T }>
}

function hostileSnapshot(): NotebookSnapshot {
  const text = b('text', { text: `# ${HOSTILE}\n\nValue {{=A1}} and [click](javascript:alert(3)) and [ok](https://example.com/a?b=1&c="2") ![pic](https://tracker.example/p.png) ![inline](${PNG})\n\n| a | b |\n| --- | --- |\n| {{=B1}} | <b>x</b> |` } as Partial<Block>)
  const callout = b('callout', { tone: 'warning', text: 'Careful: {{=C1}}' } as Partial<Block>)
  const formula = b('formula', { formula: '=A1', label: HOSTILE } as Partial<Block>)
  const range = b('range', { ref: 'A1:B2', title: `Table ${HOSTILE}` } as Partial<Block>)
  const chart = b('chart', { ref: 'A1:B2', title: 'Chart "1"' } as Partial<Block>)
  const badChart = b('chart', { ref: 'A1:B2' } as Partial<Block>)
  const results: Record<string, BlockResult> = {
    [text.id]: { kind: 'text', values: [{ text: HOSTILE, kind: 'text' }, { text: '42', kind: 'number' }] },
    [callout.id]: { kind: 'text', values: [{ text: '#DIV/0!', kind: 'error' }] },
    [formula.id]: { kind: 'value', value: { text: '$1,234.00', kind: 'number' } },
    [range.id]: { kind: 'table', table: { source: 'Sheet1!A1:B3', header: true, totalRows: 10, columns: 2, rows: [
      [{ text: 'Name', kind: 'text' }, { text: 'Amount', kind: 'text' }],
      [{ text: HOSTILE, kind: 'text', color: 'red;background:url(https://evil.example/x)', fill: '#ffeeaa' }, { text: '12.5', kind: 'number', color: 'expression(alert(1))' }],
      [{ text: 'a|b', kind: 'text' }, { text: '3', kind: 'number', fill: '"><script>' }],
    ] } },
  }
  return {
    title: `Report ${HOSTILE}`,
    workbook: 'Book <1>',
    date: new Date('2026-12-14T10:00:00Z'),
    blocks: [
      { block: text, result: results[text.id] },
      { block: callout, result: results[callout.id] },
      { block: formula, result: results[formula.id] },
      { block: range, result: results[range.id] },
      { block: b('divider'), result: { kind: 'none' } },
      { block: chart, result: undefined, image: PNG },
      { block: badChart, result: undefined, image: 'data:text/html;base64,PHNjcmlwdD4=' },
    ],
  }
}

describe('notebook HTML export', () => {
  const html = notebookHtml(hostileSnapshot())

  it('escapes every piece of text and has no scripts, handlers or script URLs', () => {
    expect(html).not.toMatch(/<script/i)
    expect(html).not.toMatch(/<img[^>]*onerror/i)
    // The markup only ever appears escaped, as text: no tag carries a handler.
    expect(html).not.toMatch(/<[^>]*\son[a-z]+=/i)
    expect(html).not.toMatch(/javascript:/i)
    expect(html).not.toContain('<b>x</b>')
    expect(html).toContain('&lt;script&gt;alert(1)&lt;/script&gt;&lt;img src=x onerror=alert(2)&gt;&quot;&#39;&amp;amp;')
    expect(html).toContain('<title>Report &lt;script&gt;')
    expect(html).toContain('Book &lt;1&gt;')
  })

  it('writes only safe colours, inline styles and embedded pictures', () => {
    expect(html).not.toContain('evil.example')
    expect(html).not.toContain('expression(')
    expect(html).not.toContain('tracker.example')
    expect(html).toContain('background:#ffeeaa')
    expect(html).not.toMatch(/<style|<link|<iframe|<object|<embed/i)
    expect(html).toContain(`<img src="${PNG}" alt="Chart: Chart &quot;1&quot;"`)
    expect(html).not.toContain('data:text/html')
    // Links keep only http(s)/mailto, with the target escaped and no access to the opener.
    expect(html).toContain('<a href="https://example.com/a?b=1&amp;c=%222%22" rel="noopener noreferrer">ok</a>')
    expect(html).toContain("default-src 'none'")
  })

  it('shows the values as of the export', () => {
    expect(html).toContain('$1,234.00')
    expect(html).toContain('>42<')
    expect(html).toContain('Showing 3 of 10 rows.')
    expect(html).toContain('#DIV/0!')
  })

  it('accepts only base64 raster pictures for embedding', () => {
    expect(embeddableImage(PNG)).toBe(PNG)
    expect(embeddableImage('data:image/svg+xml;base64,PHN2Zz4=')).toBeNull()
    expect(embeddableImage('https://example.com/a.png')).toBeNull()
    expect(embeddableImage('data:image/png;base64,abc" onerror="x')).toBeNull()
  })
})

describe('notebook Markdown export', () => {
  it('writes tables and escapes cell text', () => {
    const md = notebookMarkdown(hostileSnapshot())
    expect(md.startsWith('# Report \\<script\\>')).toBe(true)
    expect(md).toContain('| Name | Amount |')
    expect(md).toContain('| a\\|b | 3 |')
    expect(md).toContain('**\\<script\\>alert(1)\\</script\\>')
    expect(md).toContain('> Careful: #DIV/0!')
    expect(md).toContain('*Showing 3 of 10 rows.*')
    expect(md).not.toContain('javascript:')
    expect(escapeMarkdown('a*b_c|d')).toBe('a\\*b\\_c\\|d')
    expect(escapeMarkdown('# not a heading, ![not](a picture) #2!')).toBe('\\# not a heading, \\!\\[not\\](a picture) #2!')
  })
})

describe('notebook PDF export', () => {
  it('lays the notebook out on pages the PDF writer draws', async () => {
    const snapshot = hostileSnapshot()
    const pages = notebookPages(snapshot)
    expect(pages.length).toBeGreaterThanOrEqual(1)
    const texts = pages.flatMap((p) => p.items).filter((i) => i.t === 'text').map((i) => (i as { text: string }).text)
    expect(texts).toContain('$1,234.00')
    expect(pages.flatMap((p) => p.items).some((i) => i.t === 'image')).toBe(true)
    // Unsafe colours never reach the page.
    for (const item of pages.flatMap((p) => p.items)) {
      if (item.t === 'rect') expect(item.fill).toMatch(/^#[0-9a-f]{3,8}$/i)
      if (item.t === 'text') expect(item.color).toMatch(/^#[0-9a-f]{3,8}$/i)
    }
    const bytes = await writePdf(pages, { title: snapshot.title, date: new Date('2026-12-14T10:00:00Z') })
    const doc = await PDFDocument.load(bytes)
    expect(doc.getPageCount()).toBe(pages.length)
  })

  it('flows long text over several pages', () => {
    const text = b('text', { text: Array.from({ length: 300 }, (_v, i) => `Line ${i} of a long report.`).join('\n\n') } as Partial<Block>)
    const pages = notebookPages({ title: 'Long', workbook: '', date: new Date(), blocks: [{ block: text, result: { kind: 'text', values: [] } }] })
    expect(pages.length).toBeGreaterThan(3)
    for (const page of pages) for (const item of page.items) if (item.t === 'text') expect(item.box.y + item.box.height).toBeLessThanOrEqual(page.height)
  })
})

describe('notebooks in .xlsx', () => {
  it('travel in a custom XML part Excel keeps, with a report line', async () => {
    const state: NotebooksState = { version: 1, notebooks: [{ id: 'nb-1', title: 'Q1 <report>', blocks: [{ id: 'b1', type: 'text', text: 'Total {{=SUM(A1:A3)}} & more' }, { id: 'b2', type: 'range', ref: 'Data!A1:B3', title: '', maxRows: 25 }] }] }
    const report = new FileReport()
    const bytes = await exportWorkbook({ sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', cellData: { 0: { 0: { v: 1 } } } } }, resources: [{ name: NOTEBOOK_RESOURCE, data: JSON.stringify(state) }] } as unknown as Partial<IWorkbookData>, report)
    expect(JSON.stringify(report)).toContain('1 notebook saved in the file for this app only')
    const parts = await readParts(bytes)
    const items = parts.paths.filter((p) => /^customXml\/item\d+\.xml$/.test(p))
    expect(items.length).toBe(1)
    const back = await importBytes('back.xlsx', bytes)
    expect(back.resource<NotebooksState>(NOTEBOOK_RESOURCE)).toEqual(state)
  })

  it('writes nothing when the workbook has no notebooks', async () => {
    const bytes = await exportWorkbook({ sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data' } } } as unknown as Partial<IWorkbookData>)
    const parts = await readParts(bytes)
    expect(parts.paths.some((p) => p.startsWith('customXml/'))).toBe(false)
  })
})
