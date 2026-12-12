import { describe, expect, it } from 'vitest'
import { escapeMarkdownCell, parseMarkdownTable, sheetsToHtmlDocument, sheetsToMarkdown, type TableCell, tableToHtml, tableToMarkdown } from '../../src/io/tables'
import type { PrintCellStyle } from '../../src/print/layout'

const text = (value: string): TableCell => ({ text: value, kind: 'text' })
const num = (value: string): TableCell => ({ text: value, kind: 'number' })
const style = (extra: Partial<PrintCellStyle>): PrintCellStyle => ({
  font: { family: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false },
  color: '#000000', fill: null, hAlign: null, vAlign: 'bottom', wrap: false, indent: 0, borders: {}, ...extra,
})

describe('Markdown tables', () => {
  it('writes a GitHub-flavoured table with numbers right-aligned', () => {
    const md = tableToMarkdown([
      [text('Item'), text('Qty'), text('Note')],
      [text('Apple'), num('3'), text('red | green')],
      [text('Pear'), num('1,200.50'), null],
    ])
    expect(md).toBe([
      '| Item | Qty | Note |',
      '| --- | ---: | --- |',
      '| Apple | 3 | red \\| green |',
      '| Pear | 1,200.50 |  |',
    ].join('\n'))
  })

  it('escapes pipes, backslashes and line breaks', () => {
    expect(escapeMarkdownCell('a|b\\c\nd')).toBe('a\\|b\\\\c<br>d')
  })

  it('keeps an explicit centre alignment and leaves merged-over cells blank', () => {
    const md = tableToMarkdown([
      [text('A'), text('B')],
      [{ ...text('wide'), colSpan: 2, style: style({ hAlign: 'center' }) }, { text: '', kind: 'text', covered: true }],
    ])
    expect(md.split('\n')[1]).toBe('| :---: | --- |')
    expect(md.split('\n')[2]).toBe('| wide |  |')
  })

  it('names each sheet when exporting several', () => {
    const md = sheetsToMarkdown([{ name: 'One', rows: [[text('a')]] }, { name: 'Two', rows: [] }])
    expect(md).toContain('## One\n\n| a |\n| --- |')
    expect(md).toContain('## Two\n\n_(empty)_')
  })

  it('parses a Markdown table back into cells', () => {
    const rows = parseMarkdownTable('Some heading\n\n| Item | Qty |\n|:-----|----:|\n| Apple | 3 |\n| a \\| b | 4<br>5 |\n\nAfter')
    expect(rows).toEqual([['Item', 'Qty'], ['Apple', '3'], ['a | b', '4\n5']])
  })

  it('parses tables without outer pipes and pads short rows', () => {
    expect(parseMarkdownTable('a | b | c\n--- | --- | ---\n1 | 2')).toEqual([['a', 'b', 'c'], ['1', '2', '']])
  })

  it('is not fooled by text that only has pipes', () => {
    expect(parseMarkdownTable('a | b\nc | d')).toBeNull()
    expect(parseMarkdownTable('just text')).toBeNull()
    expect(parseMarkdownTable('---\nnot a table')).toBeNull()
  })

  it('round-trips through its own output', () => {
    const rows = [[text('x|y'), text('z')], [num('1'), text('two\nlines')]]
    expect(parseMarkdownTable(tableToMarkdown(rows))).toEqual([['x|y', 'z'], ['1', 'two\nlines']])
  })
})

describe('HTML tables', () => {
  it('writes inline styles, merges and escapes text', () => {
    const html = tableToHtml([
      [{ ...text('<b>Title</b>'), colSpan: 2, style: style({ font: { family: 'Georgia', size: 14, bold: true, italic: true, underline: true, strike: false }, color: '#ff0000', fill: '#ffff00', hAlign: 'center', borders: { bottom: { style: 1, color: '#000000' } } }) }, { text: '', kind: 'text', covered: true }],
      [num('42'), text('a\nb')],
    ])
    expect(html).toContain('<td colspan="2" style="font-family:Georgia, sans-serif;font-size:14pt;font-weight:bold;font-style:italic;text-decoration:underline;color:#ff0000;background:#ffff00;border-bottom:1px solid #000000;text-align:center">&lt;b&gt;Title&lt;/b&gt;</td>')
    expect(html).toContain('<td style="text-align:right">42</td><td>a<br>b</td>')
    expect(html.match(/<td/g)).toHaveLength(3)
  })

  it('writes a standalone document with a heading per sheet', () => {
    const doc = sheetsToHtmlDocument([{ name: 'A & B', rows: [[text('1')]] }, { name: 'C', rows: [[text('2')]] }], 'Book')
    expect(doc.startsWith('<!DOCTYPE html>')).toBe(true)
    expect(doc).toContain('<title>Book</title>')
    expect(doc).toContain('<h2>A &amp; B</h2>')
    expect(doc.match(/<table/g)).toHaveLength(2)
  })
})
