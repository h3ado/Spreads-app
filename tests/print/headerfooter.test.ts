import { describe, expect, it } from 'vitest'
import { headerFooterFor, joinSections, parseHeaderFooter, plainText, splitSections } from '../../src/print/headerfooter'

const ctx = { page: 3, pages: 12, date: new Date(2026, 11, 9, 15, 7), file: 'Budget', sheet: 'Q4', path: '/reports' }

describe('header and footer codes', () => {
  it('splits sections and fills in fields', () => {
    const s = parseHeaderFooter('&LConfidential&CPage &P of &N&R&D &T', ctx)
    expect(plainText(s.left)).toBe('Confidential')
    expect(plainText(s.center)).toBe('Page 3 of 12')
    expect(plainText(s.right)).toBe('12/9/2026 3:07 PM')
  })

  it('puts text before any section code in the centre', () => {
    expect(plainText(parseHeaderFooter('Page &P', ctx).center)).toBe('Page 3')
  })

  it('expands file, path, sheet and literal ampersands', () => {
    const s = parseHeaderFooter('&L&F && &A&R&Z', ctx)
    expect(plainText(s.left)).toBe('Budget & Q4')
    expect(plainText(s.right)).toBe('/reports')
  })

  it('does page arithmetic', () => {
    expect(plainText(parseHeaderFooter('&P+10', ctx).center)).toBe('13')
    expect(plainText(parseHeaderFooter('&P-1', ctx).center)).toBe('2')
  })

  it('toggles bold, italic, underline and keeps font, size and colour', () => {
    const s = parseHeaderFooter('&C&BBold&B plain &I&Uboth&"Times New Roman,Bold"&14&KFF0000Big', ctx)
    expect(s.center).toEqual([
      { text: 'Bold', bold: true },
      { text: ' plain ' },
      { text: 'both', italic: true, underline: 'single' },
      { text: 'Big', bold: true, italic: false, underline: 'single', size: 14, font: 'Times New Roman', color: '#ff0000' },
    ].map((run) => Object.fromEntries(Object.entries(run).filter(([, v]) => v !== false))))
  })

  it('starts each section with plain formatting', () => {
    const s = parseHeaderFooter('&L&Bleft&Rright', ctx)
    expect(s.left).toEqual([{ text: 'left', bold: true }])
    expect(s.right).toEqual([{ text: 'right' }])
  })

  it('shows placeholders without a context', () => {
    expect(plainText(parseHeaderFooter('&CPage &P of &N, &A').center)).toBe('Page [Page] of [Pages], [Tab]')
  })

  it('ignores pictures and unknown codes', () => {
    expect(plainText(parseHeaderFooter('&G&Qx', ctx).center)).toBe('x')
  })

  it('splits and joins the raw sections for the editor', () => {
    expect(splitSections('&LA&"Arial,Bold"B&C&P&RR')).toEqual({ left: 'A&"Arial,Bold"B', center: '&P', right: 'R' })
    expect(joinSections('A', '', 'R')).toBe('&LA&RR')
  })

  it('picks the first-page and even-page variants', () => {
    const hf = { oddHeader: 'odd', evenHeader: 'even', firstHeader: 'first', differentFirst: true, differentOddEven: true }
    expect(headerFooterFor(hf, 0, 1).header).toBe('first')
    expect(headerFooterFor(hf, 1, 2).header).toBe('even')
    expect(headerFooterFor(hf, 2, 3).header).toBe('odd')
    expect(headerFooterFor({ oddHeader: 'odd' }, 0, 1).header).toBe('odd')
  })
})
