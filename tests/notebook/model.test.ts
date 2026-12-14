import { describe, expect, it } from 'vitest'
import { insertBlock, LIMITS, moveBlock, newBlock, newNotebook, readNotebooks, removeBlock, updateBlock } from '../../src/notebook/model'
import { findRefs, parseNotebookMarkdown, parseRef } from '../../src/notebook/markdown'
import { showValue, scalarOf } from '../../src/notebook/values'

describe('notebook model', () => {
  it('reads stored notebooks defensively', () => {
    const state = readNotebooks({
      version: 1,
      notebooks: [
        { id: 'nb-1', title: 'Q1', blocks: [
          { id: 'b1', type: 'text', text: 'Hello', extra: '<script>' },
          { id: 'b2', type: 'formula', formula: '=SUM(A1:A3)', label: 'Total', format: 42 },
          { id: 'b1', type: 'divider' },
          { id: 'b3', type: 'nope' },
          { id: 'bad id with spaces', type: 'divider' },
          { id: 'b4', type: 'range', ref: 'Table1', maxRows: 1e9 },
          { id: 'b5', type: 'chart', chartType: 'evil', chartId: '"><x>', height: -5 },
          { id: 'b6', type: 'callout', tone: 'shout', text: 'Careful' },
        ] },
        { id: 'nb-1', title: 'duplicate' },
        { title: 'no id' },
        'junk',
      ],
    })
    expect(state.notebooks).toHaveLength(1)
    expect(state.notebooks[0].blocks).toEqual([
      { id: 'b1', type: 'text', text: 'Hello' },
      { id: 'b2', type: 'formula', formula: '=SUM(A1:A3)', label: 'Total', format: '' },
      { id: 'b4', type: 'range', ref: 'Table1', title: '', maxRows: 1000 },
      { id: 'b5', type: 'chart', chartId: '', ref: '', chartType: 'column', title: '', height: 120 },
      { id: 'b6', type: 'callout', tone: 'info', text: 'Careful' },
    ])
    expect(readNotebooks(null)).toEqual({ version: 1, notebooks: [] })
    expect(readNotebooks({ notebooks: 'x' })).toEqual({ version: 1, notebooks: [] })
  })

  it('caps sizes so a hostile file cannot make the page unusable', () => {
    const state = readNotebooks({ notebooks: Array.from({ length: LIMITS.notebooks + 5 }, (_v, i) => ({ id: `n${i}`, title: 'x'.repeat(5000), blocks: [{ id: 'b', type: 'text', text: 'y'.repeat(LIMITS.text + 10) }] })) })
    expect(state.notebooks).toHaveLength(LIMITS.notebooks)
    expect(state.notebooks[0].title).toHaveLength(200)
    expect((state.notebooks[0].blocks[0] as { text: string }).text).toHaveLength(LIMITS.text)
  })

  it('inserts, updates, moves and removes blocks', () => {
    const a = newBlock('text', { text: 'A' } as never)
    const b = newBlock('divider')
    const c = newBlock('formula', { formula: '=1+1' } as never)
    let nb = newNotebook('T', [a, b])
    nb = insertBlock(nb, c, 1)
    expect(nb.blocks.map((x) => x.id)).toEqual([a.id, c.id, b.id])
    nb = moveBlock(nb, c.id, -1)
    expect(nb.blocks.map((x) => x.id)).toEqual([c.id, a.id, b.id])
    expect(moveBlock(nb, c.id, -1)).toBe(nb)
    nb = moveBlock(nb, c.id, 5)
    expect(nb.blocks.map((x) => x.id)).toEqual([a.id, b.id, c.id])
    nb = updateBlock(nb, c.id, { formula: '=2+2', type: 'text' } as never)
    expect(nb.blocks[2]).toMatchObject({ id: c.id, type: 'formula', formula: '=2+2' })
    nb = removeBlock(nb, a.id)
    expect(nb.blocks.map((x) => x.id)).toEqual([b.id, c.id])
  })
})

describe('inline references', () => {
  it('parses formulas, names and formats', () => {
    expect(parseRef('=Sales!B2')).toEqual({ source: '=Sales!B2', formula: '=Sales!B2', format: '' })
    expect(parseRef('Revenue')).toEqual({ source: 'Revenue', formula: '=Revenue', format: '' })
    expect(parseRef("'Q1 data'!B2")).toMatchObject({ formula: "='Q1 data'!B2" })
    expect(parseRef('=SUM(B2:B9) | $#,##0.00')).toEqual({ source: '=SUM(B2:B9) | $#,##0.00', formula: '=SUM(B2:B9)', format: '$#,##0.00' })
    // A bar inside a string is part of the formula.
    expect(parseRef('="a|b"&A1')).toMatchObject({ formula: '="a|b"&A1', format: '' })
    expect(parseRef('hello world')).toMatchObject({ formula: null })
    expect(parseRef('=')).toMatchObject({ formula: null })
    expect(findRefs('A {{=A1*2}} and {{Revenue}}, {{ =B1 | 0% }}').map((r) => r.formula)).toEqual(['=A1*2', '=Revenue', '=B1'])
  })

  it('keeps * and | inside references away from emphasis and tables', () => {
    const { blocks, refs } = parseNotebookMarkdown('Double is {{=A1*2}} and triple is {{=A1*3}}.\n\n| Item | Value |\n| --- | --- |\n| Rate | {{=B1 | 0.0%}} |')
    expect(refs.map((r) => r.formula)).toEqual(['=A1*2', '=A1*3', '=B1'])
    expect(blocks[0]).toEqual({ type: 'paragraph', children: [{ type: 'text', text: 'Double is ' }, { type: 'ref', index: 0 }, { type: 'text', text: ' and triple is ' }, { type: 'ref', index: 1 }, { type: 'text', text: '.' }] })
    expect(blocks[1]).toMatchObject({ type: 'table', rows: [[[{ type: 'text', text: 'Rate' }], [{ type: 'ref', index: 2 }]]] })
  })

  it('leaves references inside code as written', () => {
    const { blocks } = parseNotebookMarkdown('Type `{{=A1}}` here.\n\n```\n{{Revenue}}\n```')
    expect(blocks[0]).toMatchObject({ children: [{ type: 'text', text: 'Type ' }, { type: 'code', text: '{{=A1}}' }, { type: 'text', text: ' here.' }] })
    expect(blocks[1]).toEqual({ type: 'code', text: '{{Revenue}}' })
  })

  it('formats values', () => {
    expect(showValue(1234.5, '$#,##0.00')).toEqual({ text: '$1,234.50', kind: 'number' })
    expect(showValue(0.125, '0.0%')).toEqual({ text: '12.5%', kind: 'number' })
    expect(showValue(0.1 + 0.2)).toEqual({ text: '0.3', kind: 'number' })
    expect(showValue(true)).toEqual({ text: 'TRUE', kind: 'boolean' })
    expect(showValue({ error: '#DIV/0!' })).toEqual({ text: '#DIV/0!', kind: 'error' })
    expect(scalarOf([[7, 8]])).toBe(7)
    expect(scalarOf('#N/A')).toEqual({ error: '#N/A' })
  })
})

describe('markdown safety', () => {
  const flat = (text: string) => JSON.stringify(parseNotebookMarkdown(text).blocks)

  it('keeps markup as text', () => {
    const blocks = parseNotebookMarkdown('<script>alert(1)</script> <img src=x onerror=alert(1)> &lt;b&gt; &amp;').blocks
    expect(blocks).toEqual([{ type: 'paragraph', children: [{ type: 'text', text: '<script>alert(1)</script> <img src=x onerror=alert(1)> &lt;b&gt; &amp;' }] }])
  })

  it('drops links that are not http(s) or mailto', () => {
    const blocks = parseNotebookMarkdown('[a](javascript:alert(1)) [b](data:text/html,<b>x</b>) [c](vbscript:x) [d](https://example.com/x) [e](mailto:a@b.c) [f]( JaVaScRiPt:alert(1))').blocks
    const hrefs = [...JSON.stringify(blocks).matchAll(/"href":"([^"]*)"/g)].map((m) => m[1])
    expect(hrefs).toEqual(['https://example.com/x', 'mailto:a@b.c'])
  })

  it('loads pictures only from embedded data, blobs or the app itself', () => {
    const images = (text: string) => parseNotebookMarkdown(text).blocks.flatMap((b) => (b.type === 'paragraph' ? b.children : [])).filter((n) => n.type === 'image')
    expect(images('![t](https://tracker.example/p.png?d=secret)')).toEqual([{ type: 'image', alt: 't', src: null }])
    expect(images('![x](javascript:alert(1))')).toEqual([{ type: 'image', alt: 'x', src: null }])
    expect(images('![x](//evil.example/a.png)')).toEqual([{ type: 'image', alt: 'x', src: null }])
    expect(images('![logo](data:image/png;base64,iVBORw0KGgo=)')).toEqual([{ type: 'image', alt: 'logo', src: 'data:image/png;base64,iVBORw0KGgo=' }])
    expect(images('![local](/icons/a.png)')).toEqual([{ type: 'image', alt: 'local', src: '/icons/a.png' }])
  })

  it('cannot forge a reference placeholder', () => {
    expect(flat('0 and 0')).not.toContain('"type":"ref"')
    expect(parseNotebookMarkdown('0').refs).toEqual([])
  })
})
