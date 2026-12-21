import { describe, expect, it } from 'vitest'
import { addsControls, containsWords } from '../../src/a11y/labels'

describe('ribbon labels: visible text as whole words of the accessible name', () => {
  it('matches whole words, case ignored', () => {
    expect(containsWords('Get Data, Load data from a web address', 'Get Data')).toBe(true)
    expect(containsWords('Sort the selection', 'sort')).toBe(true)
    expect(containsWords('Share…', 'Share…')).toBe(true)
    expect(containsWords('Lookup & Reference', 'Lookup & Reference')).toBe(true)
  })

  it('does not count a word inside a longer word (axe label-content-name-mismatch)', () => {
    expect(containsWords('Insert subtotals and a grand total', 'Subtotal')).toBe(false)
    expect(containsWords('Refresh All Connections', 'Refresh All')).toBe(true)
    expect(containsWords('Data validation', 'Data Validation (x)')).toBe(false)
  })
})

describe('app menu items: the visible label is the accessible name (WCAG 2.5.3)', () => {
  it('names a menu item by its label and keeps the description as aria-description and title', async () => {
    const { menuItemProps } = await import('../../src/app/menu-item')
    expect(menuItemProps('PowerPoint (.pptx)…', 'The selection as a native table, a chart or a notebook as 16:9 slides')).toEqual({
      'aria-label': 'PowerPoint (.pptx)…',
      'aria-description': 'The selection as a native table, a chart or a notebook as 16:9 slides',
      title: 'The selection as a native table, a chart or a notebook as 16:9 slides',
    })
    expect(menuItemProps('PDF…')).toEqual({ 'aria-label': 'PDF…' })
  })
})

describe('which page changes start a labelling pass', () => {
  const html = (tag: string) => ({ nodeType: 1, namespaceURI: 'http://www.w3.org/1999/xhtml', tagName: tag }) as unknown as Node
  const svg = { nodeType: 1, namespaceURI: 'http://www.w3.org/2000/svg', tagName: 'polygon' } as unknown as Node
  const text = { nodeType: 3 } as unknown as Node
  const record = (...nodes: Node[]) => ({ addedNodes: nodes as unknown as NodeList })
  it('an added HTML element (a menu, a dialog, a button)', () => {
    expect(addsControls(record(html('DIV')))).toBe(true)
    expect(addsControls(record(text, html('BUTTON')))).toBe(true)
  })
  it('not removals, text, or the SVG layers redrawn while the grid scrolls', () => {
    expect(addsControls(record())).toBe(false)
    expect(addsControls(record(text))).toBe(false)
    expect(addsControls(record(svg, svg))).toBe(false)
  })
})
