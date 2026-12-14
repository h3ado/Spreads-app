import { describe, expect, it } from 'vitest'
import { styleOf } from '../../src/print/cells'
import { attr, cssFontFamily, renderPageHtml, safeImageSrc } from '../../src/print/html'
import type { PageLayout } from '../../src/print/layout'
import { isSafeCssColor, safeCssColor, sanitizeColorsDeep, sanitizeStyleColors, sanitizeWorkbookStyles } from '../../src/security/css-color'
import { decodeFile, encodeFile } from '../../src/io/index'
import { shapeBody } from '../../src/objects/svg'

const PAYLOAD = 'red"><img src=x onerror=alert(1)>'

/** Whether HTML text, parsed by a browser, would contain an element other than the ones the renderer writes. */
function elementsIn(html: string): string[] {
  return [...html.matchAll(/<([a-z]+)[\s>/]/gi)].map((m) => m[1].toLowerCase())
}

describe('safeCssColor', () => {
  it('accepts plain colour syntax only', () => {
    for (const ok of ['#fff', '#FFFF', '#a1b2c3', '#a1b2c3d4', 'rgb(1, 2, 3)', 'rgba(1,2,3,0.5)', 'rgb(10% 20% 30% / 0.4)', 'Red', 'transparent']) expect(isSafeCssColor(ok)).toBe(true)
    for (const bad of [PAYLOAD, 'url(http://evil/x)', 'red;background:url(x)', 'var(--x)', 'expression(alert(1))', 'rgb(1,2,3);x', '#12', 'notacolour', '', 5, null]) expect(isSafeCssColor(bad)).toBe(false)
    expect(safeCssColor(PAYLOAD, '#000000')).toBe('#000000')
    expect(safeCssColor(' #ABC ')).toBe('#ABC')
  })

  it('drops bad colours from style data and mutations, keeping the rest', () => {
    const style = { bl: 1, cl: { rgb: PAYLOAD }, bg: { rgb: '#ff0000' }, bd: { t: { s: 1, cl: { rgb: 'url(x)' } }, b: { s: 1, cl: { rgb: '#000' } } } }
    const fixed = sanitizeStyleColors(style)
    expect(fixed).toEqual({ bl: 1, cl: {}, bg: { rgb: '#ff0000' }, bd: { t: { s: 1, cl: {} }, b: { s: 1, cl: { rgb: '#000' } } } })
    const mutation = { unitId: 'u', cellValue: { 0: { 0: { v: 1, s: { bg: { rgb: PAYLOAD } } } } } }
    expect(JSON.stringify(sanitizeColorsDeep(mutation))).not.toContain('onerror')
  })

  it('cleans a native .sheet file as it is read', async () => {
    const bytes = await encodeFile('sheet', {
      id: 'w', sheetOrder: ['s'], styles: { st1: { bg: { rgb: PAYLOAD } } },
      sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 'x', s: { cl: { rgb: PAYLOAD } } } } } } },
    } as never)
    const data = await decodeFile('evil.sheet', bytes)
    expect(JSON.stringify(data)).not.toContain('onerror')
    expect(sanitizeWorkbookStyles({ styles: { a: { cl: { rgb: '#123456' } } } })).toEqual({ styles: { a: { cl: { rgb: '#123456' } } } })
  })
})

describe('print HTML', () => {
  const page = (items: PageLayout['items']): PageLayout => ({ width: 100, height: 100, items, sheet: 'S', number: 1 })
  const font = { family: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false }

  it('never lets a colour, font or picture source out of its attribute', () => {
    const html = renderPageHtml(page([
      { t: 'rect', x: 0, y: 0, w: 10, h: 10, fill: PAYLOAD },
      { t: 'line', x1: 0, y1: 0, x2: 10, y2: 0, color: PAYLOAD, width: 1 },
      { t: 'text', box: { x: 0, y: 0, width: 10, height: 10 }, clip: { x: 0, y: 0, width: 10, height: 10 }, text: '<b>x</b>', font: { ...font, family: `Arial"><script>alert(1)</script>` }, color: PAYLOAD, hAlign: 'left', vAlign: 'top', wrap: false, padding: 0, indent: 0 },
      { t: 'image', x: 0, y: 0, w: 1, h: 1, src: 'http://evil.example/track.png' },
      { t: 'poly', points: [[0, 0], [1, 1]], color: PAYLOAD, width: 1 },
      { t: 'dot', x: 1, y: 1, r: 1, color: PAYLOAD },
      { t: 'hf', x: 0, y: 0, w: 10, align: 'center', anchor: 'top', scale: 1, runs: [{ text: 'h', color: PAYLOAD }] },
    ] as PageLayout['items']))
    expect(html).not.toContain('onerror')
    expect(html).not.toContain('<script')
    expect(html).not.toContain('evil.example')
    expect(new Set(elementsIn(html))).toEqual(new Set(['div', 'span', 'img', 'svg', 'polyline']))
    // Fonts now reach the style intact (their quotes are escaped, not ending the attribute).
    expect(html).toContain('font-family:&quot;Arialscriptalert1script&quot;, sans-serif')
  })

  it('keeps good colours and same-origin or embedded pictures', () => {
    const html = renderPageHtml(page([{ t: 'rect', x: 0, y: 0, w: 1, h: 1, fill: '#ff0000' }, { t: 'image', x: 0, y: 0, w: 1, h: 1, src: 'data:image/png;base64,AAAA' }]))
    expect(html).toContain('background:#ff0000')
    expect(html).toContain('src="data:image/png;base64,AAAA"')
    expect(safeImageSrc('javascript:alert(1)')).toBe('')
    expect(safeImageSrc('//evil.example/x.png')).toBe('')
    expect(safeImageSrc('/icons/x.png')).toBe('/icons/x.png')
    expect(attr('a"b<c')).toBe('a&quot;b&lt;c')
    expect(cssFontFamily('Times New Roman')).toBe('"Times New Roman", serif')
  })

  it('reads cell style colours as plain colours only', () => {
    const style = styleOf({ cl: { rgb: PAYLOAD }, bg: { rgb: PAYLOAD } } as never)
    expect(style.color).toBe('#000000')
    expect(style.fill).toBeNull()
  })
})

describe('shape SVG', () => {
  it('draws untrusted fill and line colours as plain colours', () => {
    const svg = shapeBody({ type: 'shape', kind: 'rect', name: '', fill: PAYLOAD, line: 'url(http://evil/x)', lineWidth: 1, dash: 'solid', shadow: false, flipH: false, flipV: false, text: null } as never, 20, 20)
    expect(svg).not.toContain('onerror')
    expect(svg).not.toContain('evil')
  })
})
