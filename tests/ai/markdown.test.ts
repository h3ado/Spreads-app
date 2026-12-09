import { describe, expect, it } from 'vitest'
import { parseInline, parseMarkdown, safeHref } from '../../src/ai/markdown'

describe('markdown', () => {
  it('reads paragraphs, emphasis, code and lists', () => {
    expect(parseMarkdown('**Total** is `=SUM(A1:A3)`.\n\n- one\n- *two*\n\n1. first\n2. second')).toEqual([
      { type: 'paragraph', children: [{ type: 'strong', children: [{ type: 'text', text: 'Total' }] }, { type: 'text', text: ' is ' }, { type: 'code', text: '=SUM(A1:A3)' }, { type: 'text', text: '.' }] },
      { type: 'list', ordered: false, items: [[{ type: 'text', text: 'one' }], [{ type: 'em', children: [{ type: 'text', text: 'two' }] }]] },
      { type: 'list', ordered: true, items: [[{ type: 'text', text: 'first' }], [{ type: 'text', text: 'second' }]] },
    ])
  })

  it('reads code blocks and tables', () => {
    const blocks = parseMarkdown('```\n<b>x</b>\n```\n| A | B |\n|---|---|\n| 1 | 2 |')
    expect(blocks[0]).toEqual({ type: 'code', text: '<b>x</b>' })
    expect(blocks[1]).toMatchObject({ type: 'table', header: [[{ text: 'A' }], [{ text: 'B' }]], rows: [[[{ text: '1' }], [{ text: '2' }]]] })
  })

  it('keeps HTML as text', () => {
    expect(parseInline('<img src=x onerror=alert(1)>')).toEqual([{ type: 'text', text: '<img src=x onerror=alert(1)>' }])
  })

  it('drops unsafe links but keeps their text', () => {
    expect(JSON.stringify(parseInline('[click](javascript:alert(1))'))).not.toContain('link')
    expect(parseInline('[click](javascript:void)')).toEqual([{ type: 'text', text: 'click' }])
    expect(parseInline('[docs](https://example.com/a)')).toEqual([{ type: 'link', href: 'https://example.com/a', children: [{ type: 'text', text: 'docs' }] }])
    expect(safeHref('data:text/html,hi')).toBeNull()
    expect(safeHref('mailto:a@b.c')).toBe('mailto:a@b.c')
  })

  it('links bare URLs', () => {
    expect(parseInline('see https://example.com.')).toEqual([
      { type: 'text', text: 'see ' },
      { type: 'link', href: 'https://example.com/', children: [{ type: 'text', text: 'https://example.com' }] },
      { type: 'text', text: '.' },
    ])
  })
})
