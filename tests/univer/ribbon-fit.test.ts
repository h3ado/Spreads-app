import { describe, expect, it } from 'vitest'
import {
  compactColumns,
  decideFit,
  FIT_STATES,
  type FitGroup,
  fitCss,
  fitSteps,
  FitWidthCache,
  measureGroupWidths,
  shrinkOrder,
  stepTotals,
  TAB_PRIORITIES,
} from '../../src/univer/ribbon-fit'
import { EXCEL_RIBBON, groupCells, type RibbonGroupSpec } from '../../src/univer/ribbon-layout'

const rank = (state: string) => FIT_STATES.indexOf(state as (typeof FIT_STATES)[number])

/** Widths in each state: full, compact, icons, collapsed. */
const g = (key: string, ...widths: number[]): FitGroup => ({ key, widths })

// Something like the Start tab: Clipboard, Font, Alignment, Number, Styles, Tools, Assistant.
const START: FitGroup[] = [
  g('ribbon.start.history', 206, 190, 150, 70),
  g('ribbon.start.format', 275, 275, 275, 60),
  g('ribbon.start.layout', 252, 252, 190, 80),
  g('ribbon.start.number', 141, 141, 141, 71),
  g('ribbon.start.styles', 70, 82, 46, 60),
  g('ribbon.start.others', 172, 150, 110, 56),
  g('ribbon.start.assistant', 158, 110, 61, 70),
]
const startOrder = () => shrinkOrder(START.map((x) => x.key), TAB_PRIORITIES['ribbon.start'])
const full = (groups: FitGroup[]) => groups.reduce((sum, x) => sum + x.widths[0], 0)

describe('shrink order', () => {
  it('shrinks the rightmost group first by default', () => {
    expect(shrinkOrder(['a', 'b', 'c'])).toEqual([['c', 'b', 'a']])
  })

  it('keeps the protected groups whole longest (rightmost of them first) and takes `first` groups first', () => {
    expect(startOrder()).toEqual([
      ['ribbon.start.assistant', 'ribbon.start.others', 'ribbon.start.styles', 'ribbon.start.number'],
      ['ribbon.start.layout', 'ribbon.start.format', 'ribbon.start.history'],
    ])
    expect(shrinkOrder(['a', 'b', 'c', 'd'], { first: ['a'], last: ['b'] })).toEqual([['a', 'd', 'c'], ['b']])
  })

  it('ignores priorities for groups that are not on the tab', () => {
    expect(shrinkOrder(['a'], { first: ['x'], last: ['y'] })).toEqual([['a']])
  })
})

describe('shrinking steps', () => {
  it('goes level by level (compact, icons, collapsed) through a tier before the next tier', () => {
    const steps = fitSteps(START, startOrder())
    const protectedKeys = new Set(TAB_PRIORITIES['ribbon.start'].last)
    const firstProtected = steps.findIndex((s) => protectedKeys.has(s.key))
    expect(steps.slice(firstProtected).every((s) => protectedKeys.has(s.key))).toBe(true)
    // Within the first tier: every compact step before any icons step, every icons step before any collapse.
    const tier = steps.slice(0, firstProtected)
    const levels = tier.map((s) => rank(s.state))
    expect([...levels].sort((a, b) => a - b)).toEqual(levels)
    // Rightmost first within a level.
    expect(tier.filter((s) => s.state === 'collapsed').map((s) => s.key)).toEqual(['ribbon.start.others', 'ribbon.start.number'])
  })

  it('leaves out steps that do not make the group narrower', () => {
    const steps = fitSteps(START, startOrder())
    // Styles compact (82) is wider than full (70); Assistant collapsed (70) is wider than icons (61);
    // Font has no large buttons and no names, so it only collapses.
    expect(steps).not.toContainEqual({ key: 'ribbon.start.styles', state: 'compact' })
    expect(steps).not.toContainEqual({ key: 'ribbon.start.assistant', state: 'collapsed' })
    expect(steps.filter((s) => s.key === 'ribbon.start.format')).toEqual([{ key: 'ribbon.start.format', state: 'collapsed' }])
    const totals = stepTotals(START, steps)
    for (let i = 1; i < totals.length; i++) expect(totals[i]).toBeLessThan(totals[i - 1])
  })
})

describe('decideFit', () => {
  it('changes nothing when everything fits', () => {
    const d = decideFit(START, full(START), { order: startOrder() })
    expect(d.steps).toBe(0)
    expect(d.fits).toBe(true)
    expect(new Set(Object.values(d.states))).toEqual(new Set(['full']))
  })

  it('takes the fewest steps that fit', () => {
    const order = startOrder()
    const steps = fitSteps(START, order)
    const totals = stepTotals(START, steps)
    for (let k = 1; k < totals.length; k++) {
      const d = decideFit(START, totals[k], { order })
      expect(d.steps).toBe(k)
      expect(d.width).toBe(totals[k])
      const tighter = decideFit(START, totals[k] - 0.1, { order })
      if (k < totals.length - 1) expect(tighter.steps).toBeGreaterThan(k)
      else expect(tighter.fits).toBe(false)
    }
  })

  it('keeps Clipboard, Font and Alignment full until the other groups have shrunk as far as they go', () => {
    const d = decideFit(START, 1024, { order: startOrder() })
    expect(d.fits).toBe(true)
    expect(d.states['ribbon.start.history']).toBe('full')
    expect(d.states['ribbon.start.format']).toBe('full')
    expect(d.states['ribbon.start.layout']).toBe('full')
    expect(d.states['ribbon.start.others']).not.toBe('full')
  })

  it('only ever shrinks groups as the width shrinks (monotonic)', () => {
    const order = startOrder()
    let previous: Record<string, string> | null = null
    for (let width = full(START) + 50; width >= 300; width -= 3) {
      const d = decideFit(START, width, { order })
      expect(d.width <= width || !d.fits).toBe(true)
      if (previous) for (const key of Object.keys(d.states)) expect(rank(d.states[key]), `${key} at ${width}`).toBeGreaterThanOrEqual(rank(previous[key]))
      previous = d.states
    }
  })

  it('takes every step when even that does not fit (Univer’s More menu takes the rest)', () => {
    const d = decideFit(START, 200, { order: startOrder() })
    expect(d.fits).toBe(false)
    expect(d.steps).toBe(fitSteps(START, startOrder()).length)
    expect(d.states['ribbon.start.history']).toBe('collapsed')
  })

  it('needs room to spare before growing back (hysteresis), so a boundary width does not flap', () => {
    const order = startOrder()
    const totals = stepTotals(START, fitSteps(START, order))
    const boundary = totals[3]
    const shrunk = decideFit(START, boundary - 1, { order })
    expect(shrunk.steps).toBe(4)
    // A pixel or two wider: the fewest steps would be 3, but there is not 12 px to spare, so it stays.
    const wiggle = decideFit(START, boundary + 2, { order, previousSteps: shrunk.steps, hysteresis: 12 })
    expect(wiggle.steps).toBe(4)
    expect(decideFit(START, boundary - 1, { order, previousSteps: wiggle.steps, hysteresis: 12 }).steps).toBe(4)
    // With room to spare it grows back.
    expect(decideFit(START, boundary + 12, { order, previousSteps: 4, hysteresis: 12 }).steps).toBe(3)
    // Growing far: as few steps as the spare room allows.
    expect(decideFit(START, full(START) + 20, { order, previousSteps: 4, hysteresis: 12 }).steps).toBe(0)
    // Shrinking never waits.
    expect(decideFit(START, totals[5] - 1, { order, previousSteps: 4, hysteresis: 12 }).steps).toBe(6)
  })

  it('is monotonic with hysteresis in both directions too', () => {
    const order = startOrder()
    let steps: number | undefined
    let last = -1
    for (let width = 1400; width >= 400; width -= 7) {
      const d = decideFit(START, width, { order, previousSteps: steps })
      expect(d.steps).toBeGreaterThanOrEqual(last)
      last = d.steps
      steps = d.steps
    }
    for (let width = 400; width <= 1400; width += 7) {
      const d = decideFit(START, width, { order, previousSteps: steps })
      expect(d.steps).toBeLessThanOrEqual(last)
      last = d.steps
      steps = d.steps
    }
    expect(last).toBe(0)
  })
})

describe('compact layouts and CSS', () => {
  const spec = (key: string): RibbonGroupSpec => EXCEL_RIBBON.flatMap((t) => t.groups).find((x) => x.key === key)!

  it('stacks runs of large buttons three high as small ones and keeps the existing stacks', () => {
    const sort = compactColumns(spec('ribbon.data.organization'))!
    expect(sort.map((c) => (Array.isArray(c) ? c.map((x) => `${x.size}:${x.id}`) : c))).toEqual([
      ['S:xl.sort-asc', 'S:xl.sort-desc', 'S:sheet-tools.custom-sort'],
      ['S:sheet.menu.sheets-sort', 'S:sheet.command.smart-toggle-filter'],
      ['S:xl.filter-clear', 'S:xl.filter-reapply', 'S:sheet-tools.menu.filter'],
    ])
    const setup = compactColumns(spec('ribbon.pageLayout.setup'))!
    expect(setup.map((c) => (Array.isArray(c) ? c.length : 1))).toEqual([3, 3, 1, 1])
    // Every button is still there.
    for (const key of ['ribbon.data.organization', 'ribbon.pageLayout.setup', 'ribbon.formulas.basic']) {
      const before = groupCells(spec(key)).map((c) => c.id)
      const after = compactColumns(spec(key))!.flatMap((c) => (Array.isArray(c) ? c : [c])).map((c) => c.id)
      expect(after).toEqual(before)
    }
  })

  it('has no compact layout for groups without large buttons or laid out in rows', () => {
    expect(compactColumns(spec('ribbon.start.format'))).toBeNull()
    expect(compactColumns(spec('ribbon.data.tools'))).toBeNull()
  })

  it('writes CSS keyed by group key for each state (nothing for full groups)', () => {
    const specs = new Map(EXCEL_RIBBON.flatMap((t) => t.groups.map((x) => [x.key, x] as [string, RibbonGroupSpec])))
    expect(fitCss({ 'ribbon.data.organization': 'full' }, specs)).toBe('')
    const css = fitCss({ 'ribbon.data.organization': 'compact', 'ribbon.data.tools': 'icons', 'ribbon.data.queries': 'collapsed' }, specs)
    expect(css).toContain(`[data-group-key="ribbon.data.organization"][data-group-key]>[data-testid='ribbon-grid-group-grid']>div:has([data-u-command="sheet.menu.sheets-sort"]){grid-area:1/2/span 1/span 1!important}`)
    expect(css).toMatch(/:is\(\[data-u-comp='ribbon-grid-group'\]\[data-group-key="ribbon.data.tools"\]\) \[data-u-command\][^{]*>span/)
    expect(css).toContain(`[data-group-key="ribbon.data.queries"])>[data-testid='ribbon-grid-group-grid']{display:none!important}`)
    expect(css).not.toContain('position:fixed')
    // The open collapsed group's buttons become a popover at the given place.
    const open = fitCss({ 'ribbon.data.queries': 'collapsed' }, specs, { key: 'ribbon.data.queries', x: 100.4, y: 180 })
    expect(open).toContain('position:fixed!important;left:100px!important;top:180px!important')
    // …but only while the group is collapsed.
    expect(fitCss({ 'ribbon.data.queries': 'icons' }, specs, { key: 'ribbon.data.queries', x: 1, y: 1 })).not.toContain('position:fixed')
  })
})

describe('width cache', () => {
  it('keeps widths per group and density bucket, and clears on a new environment', () => {
    const cache = new FitWidthCache()
    expect(cache.setEnvironment('light|1')).toBe(true)
    cache.set('a', 0, [100, 90, 50, 40])
    cache.set('a', 1, [80, 70, 50, 40])
    expect(cache.get('a', 0)).toEqual([100, 90, 50, 40])
    expect(cache.get('a', 1)).toEqual([80, 70, 50, 40])
    expect(cache.setEnvironment('light|1')).toBe(false)
    expect(cache.size).toBe(2)
    expect(cache.setEnvironment('dark|2')).toBe(true)
    expect(cache.get('a', 0)).toBeUndefined()
  })

  it('clears itself when the page shows another width than it holds for the state', () => {
    const cache = new FitWidthCache()
    cache.set('a', 0, [100, 90, 50, 40])
    cache.set('b', 0, [10, 10, 10, 10])
    expect(cache.verify('a', 0, 'icons', 50.6)).toBe(true)
    expect(cache.verify('x', 0, 'icons', 999)).toBe(true)
    expect(cache.size).toBe(2)
    expect(cache.verify('a', 0, 'icons', 58)).toBe(false)
    expect(cache.size).toBe(0)
  })
})

describe('measuring', () => {
  it('reads every group once per state, one style change per state, and restores the sheet', () => {
    const css: string[] = []
    let current = ''
    const width = (key: string) => () => {
      // A fake element whose width depends on the state the CSS puts it in.
      const state = current === '' ? 0 : current.includes('::before') ? 3 : current.includes('span{display:none') ? 2 : 1
      return { width: (key === 'a' ? 100 : 60) - state * 10 } as DOMRect
    }
    const elements = new Map([
      ['a', { getBoundingClientRect: width('a') } as unknown as Element],
      ['b', { getBoundingClientRect: width('b') } as unknown as Element],
    ])
    const specs = new Map<string, RibbonGroupSpec>()
    const out = measureGroupWidths(elements, specs, (text) => {
      css.push(text)
      current = text
    }, 'RESTORED')
    expect(css.length).toBe(FIT_STATES.length + 1)
    expect(css.at(-1)).toBe('RESTORED')
    expect(out.get('a')).toEqual([100, 90, 80, 70])
    expect(out.get('b')).toEqual([60, 50, 40, 30])
  })
})
