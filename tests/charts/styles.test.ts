import { describe, expect, it } from 'vitest'
import { createSpec, migrateSpec } from '../../src/charts/model'
import { buildOption } from '../../src/charts/options'
import { PALETTES, setChartTheme, setChartVariant, styleOfSpec, THEME } from '../../src/charts/options/common'
import {
  applyStyle, BUILT_IN_STYLES, builtInStyle, classicWithPalette, readStyleValues, resolveStyle,
} from '../../src/charts/styles/model'
import {
  addUserStyle, defaultStyleRef, importStyles, loadDefaultStyle, loadUserStyles, parseStyleFile, removeUserStyle, saveDefaultStyle,
  StyleFileError, stylesToJson, type StyleStorage, uniqueName,
} from '../../src/charts/styles/store'
import { REGIONS, specOf, tableOf } from './helpers'

function memory(): StyleStorage {
  const items = new Map<string, string>()
  return { getItem: (k) => items.get(k) ?? null, setItem: (k, v) => void items.set(k, v) }
}

const terminal = builtInStyle('terminal')!
const ocean = builtInStyle('ocean')!
const source = { sheetId: 's1', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 } }

describe('built-in chart styles', () => {
  it('has eight styles with valid values and original names', () => {
    expect(BUILT_IN_STYLES.map((s) => s.name)).toEqual(['Classic', 'Clean', 'Ink', 'Ocean', 'Earth', 'High contrast', 'Night', 'Terminal'])
    for (const style of BUILT_IN_STYLES) expect(readStyleValues(style.values, true)).toEqual(style.values)
  })

  it('Classic is today\'s default look and Terminal is black with green up and red down', () => {
    expect(builtInStyle('classic')!.values.palette).toEqual([...PALETTES.default])
    expect(terminal.values).toMatchObject({ background: '#000000', title: '#ffffff', up: '#21c45d', down: '#ff4136', font: 'mono' })
  })
})

describe('style resolution', () => {
  const light = { scheme: 'light' as const, variant: null }
  const dark = { scheme: 'dark' as const, variant: null }
  const term = { scheme: 'dark' as const, variant: 'terminal' as const }

  it('follows the app theme: Night in dark themes, Terminal in Terminal, the chart\'s own style otherwise', () => {
    const own = { id: 'ocean', values: ocean.values, followApp: true }
    expect(resolveStyle(own, PALETTES.default, light).id).toBe('ocean')
    expect(resolveStyle(own, PALETTES.default, dark).id).toBe('night')
    expect(resolveStyle(own, PALETTES.default, { scheme: 'dark', variant: 'blackout' }).id).toBe('night')
    expect(resolveStyle(own, PALETTES.default, term).id).toBe('terminal')
    expect(resolveStyle({ ...own, followApp: false }, PALETTES.default, term).id).toBe('ocean')
  })

  it('keeps the chart\'s colours, stepped for the dark background, under Night', () => {
    const night = resolveStyle(classicWithPalette(PALETTES.aqua), PALETTES.default, dark)
    expect(night.values.background).toBe('#191919')
    expect(night.values.palette[0]).toBe('#00a888')
  })

  it('draws a chart without a style as Classic with its palette, following the app', () => {
    expect(resolveStyle(undefined, PALETTES.violet, light)).toEqual({ id: 'classic', values: classicWithPalette(PALETTES.violet).values })
  })

  it('reads a version-2 palette as Classic with that palette', () => {
    const migrated = migrateSpec({ version: 2, id: 'c', type: 'line', source, palette: 'sunset' })!
    expect(migrated.version).toBe(3)
    expect(migrated.style).toEqual({ id: 'classic', followApp: true, values: { ...builtInStyle('classic')!.values, palette: [...PALETTES.sunset] } })
    expect(migrated.palette).toBe('sunset')
  })

  it('keeps a stored style through migration and repairs bad fields', () => {
    const spec = { ...createSpec({ id: 'c', type: 'line', source }), style: { id: 'terminal', followApp: false, values: { ...terminal.values, titleSize: 900, background: 'url(x)' } } }
    const migrated = migrateSpec(JSON.parse(JSON.stringify(spec)))!
    expect(migrated.style!.id).toBe('terminal')
    expect(migrated.style!.values.titleSize).toBe(14)
    expect(migrated.style!.values.background).toBe('#ffffff')
    expect(migrated.style!.values.palette).toEqual(terminal.values.palette)
  })
})

describe('applying a style', () => {
  it('changes only the look: never the data, type, titles, axes or series', () => {
    const spec = { ...specOf('line', 'markers'), title: 'Sales', subtitle: 'FY', dataLabels: true, series: { 0: { name: 'A', trendline: undefined } }, chartArea: { fill: '#eeeeee', border: null } }
    const next = applyStyle(spec, terminal)
    const keep = (s: typeof spec) => ({ ...s, style: undefined, legend: undefined, chartArea: undefined, plotArea: undefined })
    expect(keep(next)).toEqual(keep(spec))
    expect(next.style).toEqual({ id: 'terminal', values: terminal.values, followApp: false })
    expect(next.style!.values).not.toBe(terminal.values)
    expect(next.legend.position).toBe('top')
    expect(next.chartArea).toEqual({ fill: null, border: null })
  })

  it('hides the legend for a style without one', () => {
    expect(applyStyle(specOf('column'), { id: 'x', values: { ...ocean.values, legend: 'none' } }).legend.show).toBe(false)
  })
})

describe('option builder with a style', () => {
  const table = tableOf(REGIONS)

  it('uses the style\'s background, palette, gridlines, legend position, fonts and sizes', () => {
    const spec = applyStyle(specOf('column'), terminal)
    const option = buildOption(spec, table) as Record<string, any>
    expect(option.backgroundColor).toBe('#000000')
    expect(option.series[0].itemStyle.color).toBe(terminal.values.palette[0])
    expect(option.series[1].itemStyle.color).toBe(terminal.values.palette[1])
    expect(option.series[0].itemStyle.borderRadius).toEqual([0, 0, 0, 0])
    const y = Array.isArray(option.yAxis) ? option.yAxis[0] : option.yAxis
    expect(y.splitLine.lineStyle).toMatchObject({ type: 'dashed', color: terminal.values.gridColor })
    expect(y.axisLabel).toMatchObject({ color: terminal.values.text, fontSize: terminal.values.axisLabelSize })
    expect(y.axisLabel.fontFamily).toContain('monospace')
    expect(option.legend.top).toBeDefined()
    expect(option.legend.bottom).toBeUndefined()
  })

  it('draws the title in the style\'s colour, size and weight, and gridlines can be off', () => {
    const values = { ...ocean.values, title: '#123456', titleSize: 20, titleWeight: 'normal' as const, gridStyle: 'none' as const, axisLine: false, lineWidth: 4, markers: true }
    const spec = applyStyle({ ...specOf('line'), title: 'Hello' }, { id: 'mine', values })
    const option = buildOption(spec, table) as Record<string, any>
    expect(option.title.textStyle).toMatchObject({ color: '#123456', fontSize: 20, fontWeight: 400 })
    const y = Array.isArray(option.yAxis) ? option.yAxis[0] : option.yAxis
    const x = Array.isArray(option.xAxis) ? option.xAxis[0] : option.xAxis
    expect(y.splitLine.show).toBe(false)
    expect(x.axisLine.show).toBe(false)
    expect(option.series[0].lineStyle.width).toBe(4)
    expect(option.series[0].showSymbol).toBe(true)
  })

  it('colours waterfall rises and falls with the style\'s up and down', () => {
    const spec = applyStyle(specOf('waterfall'), terminal)
    const text = JSON.stringify(buildOption(spec, tableOf([['Step', 'Amount'], ['Start', 100], ['Up', 20], ['Down', -30]])))
    expect(text).toContain(terminal.values.up)
    expect(text).toContain(terminal.values.down)
  })

  it('puts the shared theme back after a build', () => {
    const before = { ...THEME }
    buildOption(applyStyle(specOf('column'), terminal), table)
    expect(THEME).toEqual(before)
  })

  it('follows the app: a Classic chart draws Night in dark mode and Terminal in the Terminal theme', () => {
    const spec = createSpec({ id: 'c', type: 'column', source })
    try {
      setChartTheme('dark')
      expect(styleOfSpec(spec).id).toBe('night')
      expect((buildOption(spec, table) as Record<string, unknown>).backgroundColor).toBe('#191919')
      setChartVariant('terminal')
      expect((buildOption(spec, table) as Record<string, unknown>).backgroundColor).toBe('#000000')
    } finally {
      setChartTheme('light')
      setChartVariant(null)
    }
  })
})

describe('My styles and the default style', () => {
  it('adds, renames uniquely, deletes, and falls back to Classic as default', () => {
    const store = memory()
    const a = addUserStyle('Brand', ocean.values, store)
    const b = addUserStyle('Brand', terminal.values, store)
    expect(b.name).toBe('Brand (2)')
    saveDefaultStyle({ styleId: b.id, followApp: false }, store)
    expect(defaultStyleRef(store)).toEqual({ id: b.id, values: terminal.values, followApp: false })
    removeUserStyle(b.id, store)
    expect(loadUserStyles(store).map((s) => s.id)).toEqual([a.id])
    expect(loadDefaultStyle(store).styleId).toBe('classic')
    expect(uniqueName('  ', [])).toBe('My style')
  })

  it('starts new charts in Classic, following the app theme', () => {
    expect(defaultStyleRef(memory())).toMatchObject({ id: 'classic', followApp: true })
  })
})

describe('style files', () => {
  const good = stylesToJson([{ id: 'x', name: 'Brand', values: ocean.values }])

  it('exports and imports a round trip', () => {
    const store = memory()
    const { added, skipped } = importStyles(good, store)
    expect(skipped).toBe(0)
    expect(added.map((s) => s.name)).toEqual(['Brand'])
    expect(loadUserStyles(store)[0].values).toEqual(ocean.values)
    expect(JSON.parse(good)).toMatchObject({ kind: 'chart-styles', version: 1 })
  })

  it('refuses files that are not style files', () => {
    const bad = (text: string) => expect(() => parseStyleFile(text)).toThrow(StyleFileError)
    bad('not json')
    bad('[]')
    bad(JSON.stringify({ kind: 'chart-templates', version: 1, templates: [] }))
    bad(JSON.stringify({ kind: 'chart-styles', version: 2, styles: [] }))
    bad(JSON.stringify({ kind: 'chart-styles', version: '1', styles: [] }))
    bad(JSON.stringify({ kind: 'chart-styles', version: 1 }))
    bad(JSON.stringify({ kind: 'chart-styles', version: 1, styles: [] }))
    bad(JSON.stringify({ kind: 'chart-styles', version: 1, styles: Array.from({ length: 201 }, () => ({ name: 'x', values: ocean.values })) }))
    bad('x'.repeat(1_000_001))
  })

  it('leaves out styles with a bad field instead of trusting them', () => {
    const entries = [
      { name: 'Good', values: ocean.values },
      { name: 'Short palette', values: { ...ocean.values, palette: ocean.values.palette.slice(0, 5) } },
      { name: 'Script colour', values: { ...ocean.values, background: 'red;background:url(javascript:x)' } },
      { name: 'Huge title', values: { ...ocean.values, titleSize: 400 } },
      { name: 'Unknown font', values: { ...ocean.values, font: 'Comic Sans' } },
      { name: '', values: ocean.values },
      { name: 'No palette', values: { background: '#000000' } },
      'not an object',
    ]
    const parsed = parseStyleFile(JSON.stringify({ kind: 'chart-styles', version: 1, styles: entries }))
    expect(parsed.styles.map((s) => s.name)).toEqual(['Good'])
    expect(parsed.skipped).toBe(7)
  })

  it('drops unknown fields and control characters in names', () => {
    const parsed = parseStyleFile(JSON.stringify({ kind: 'chart-styles', version: 1, styles: [{ name: 'A\u0000B\n', values: { ...ocean.values, evil: '<script>' } }] }))
    expect(parsed.styles[0].name).toBe('AB')
    expect(parsed.styles[0].values).not.toHaveProperty('evil')
  })
})
