import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import type { OpenPanel, PluginManager } from '../../src/plugins/manager'
import { initialValues, PANEL_LIMITS, validatePanelUi } from '../../src/plugins/panel-schema'
import { PermissionChips } from '../../src/plugins/ui/ManagerDialog'
import { PanelView } from '../../src/plugins/ui/PanelView'

const ok = (input: unknown) => {
  const result = validatePanelUi(input)
  if (!result.ok) throw new Error(result.error)
  return result.ui
}
const refused = (input: unknown) => {
  const result = validatePanelUi(input)
  return result.ok ? null : result.error
}

describe('panel schema', () => {
  it('accepts every element and keeps only known fields', () => {
    const ui = ok({ body: [
      { type: 'heading', text: 'Totals', level: 1, style: 'color:red' },
      { type: 'text', text: 'Hello', tone: 'muted', html: '<b>x</b>' },
      { type: 'number', id: 'n', label: 'N', value: 3, min: 0, max: 10, step: 1 },
      { type: 'input', id: 'name', label: 'Name', value: 'x', placeholder: 'Type', onclick: 'alert(1)' },
      { type: 'select', id: 'pick', label: 'Pick', options: ['a', { value: 'b', label: 'Bee' }], value: 'b' },
      { type: 'button', id: 'go', label: 'Go', variant: 'primary', href: 'javascript:alert(1)' },
      { type: 'table', columns: ['A', 'B'], rows: [[1, 'x'], [true, null]] },
      { type: 'chart', chartType: 'pie', title: 'Share', data: [['K', 'V'], ['a', 1], ['b', 2]] },
      { type: 'divider' },
      { type: 'row', children: [{ type: 'button', id: 'r', label: 'R' }] },
    ] })
    expect(ui.body).toHaveLength(10)
    expect(ui.body[0]).toEqual({ type: 'heading', text: 'Totals', level: 1 })
    expect(ui.body[1]).toEqual({ type: 'text', text: 'Hello', tone: 'muted' })
    expect(ui.body[5]).toEqual({ type: 'button', id: 'go', label: 'Go', variant: 'primary' })
    expect(initialValues(ui)).toEqual({ n: 3, name: 'x', pick: 'b' })
  })

  it('refuses anything outside the schema', () => {
    expect(refused({ body: [{ type: 'html', html: '<script>alert(1)</script>' }] })).toMatch(/Unknown panel element/)
    expect(refused({ body: [{ type: 'iframe', src: 'https://evil.example' }] })).toMatch(/Unknown panel element/)
    expect(refused('<div>hi</div>')).toMatch(/body/)
    expect(refused({ body: [{ type: 'button', id: '1bad', label: 'x' }] })).toMatch(/id/)
    expect(refused({ body: [{ type: 'button', id: 'a', label: 'x' }, { type: 'button', id: 'a', label: 'y' }] })).toMatch(/used twice/)
    expect(refused({ body: [{ type: 'number', id: 'n', label: 'N', value: Infinity }] })).toMatch(/finite/)
    expect(refused({ body: [{ type: 'text', text: 5 }] })).toMatch(/must be text/)
    expect(refused({ body: [{ type: 'text', text: 'x'.repeat(PANEL_LIMITS.text + 1) }] })).toMatch(/longer than/)
    expect(refused({ body: [{ type: 'chart', chartType: 'map', data: [['a'], [1]] }] })).toMatch(/chartType/)
    expect(refused({ body: Array.from({ length: PANEL_LIMITS.nodes + 1 }, () => ({ type: 'divider' })) })).toMatch(/at most/)
    const deep = { type: 'row', children: [{ type: 'row', children: [{ type: 'row', children: [{ type: 'divider' }] }] }] }
    expect(refused({ body: [deep] })).toMatch(/nested/)
    const cyclic: Record<string, unknown> = { type: 'row' }
    cyclic.children = [cyclic]
    expect(refused({ body: [cyclic] })).toMatch(/plain data/)
  })

  it('renders plugin text as text only: no markup, no attributes from the plugin', () => {
    const attack = '<img src=x onerror=alert(1)><script>alert(2)</script>'
    const ui = ok({ body: [
      { type: 'heading', text: attack },
      { type: 'text', text: attack },
      { type: 'input', id: 'q', label: attack, value: '"><svg onload=alert(3)>', placeholder: attack },
      { type: 'select', id: 's', label: 'S', options: [{ value: '"x', label: attack }] },
      { type: 'button', id: 'b', label: attack },
      { type: 'table', caption: attack, columns: [attack], rows: [[attack]] },
    ] })
    const panel: OpenPanel = { key: 'user:x', panelId: 'p', title: attack, pluginName: attack, ui, error: null, busy: false }
    const manager = { panelEvent: async () => {}, closePanel: () => {} } as unknown as PluginManager
    const html = renderToStaticMarkup(createElement(PanelView, { manager, panel }))
    expect(html).not.toMatch(/<img|<script|<svg/i)
    expect(html).toContain('&lt;img src=x onerror=alert(1)&gt;')
    // Every attribute of every element: none is an event handler, a style, a link or a source.
    const tags = html.match(/<[a-z][^>]*>/g) ?? []
    const names = tags.flatMap((tag) => [...tag.matchAll(/\s([^\s=>"']+)(?:="[^"]*")?/g)].map((m) => m[1].toLowerCase()))
    expect(names.filter((n) => n.startsWith('on') || ['style', 'href', 'src', 'srcdoc', 'formaction'].includes(n))).toEqual([])
    // Field ids are the app's, prefixed, never the plugin's raw id.
    expect(html).not.toMatch(/\sid="q"/)
  })

  it('highlights the permissions that can change or send data', () => {
    const html = renderToStaticMarkup(createElement(PermissionChips, { permissions: ['read-workbook', 'write-workbook', 'network', 'ui'], added: ['network'] }))
    expect(html.match(/pl-chip--sensitive/g)).toHaveLength(2)
    expect(html).toContain('Use the internet')
    expect(html).toContain('(new)')
  })
})
