import { describe, expect, it } from 'vitest'
import {
  CHART_LABELS, CHART_SPEC_VERSION, CHART_SUBTYPES, CHART_TYPES, changeType, createSpec, migrateSpec, subtypeLabel, tableOptionsOf,
} from '../../src/charts/model'
import { classicWithPalette } from '../../src/charts/styles/model'
import { PALETTES } from '../../src/charts/options/common'
import { specOf } from './helpers'

const source = { sheetId: 's1', range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 2 } }

describe('createSpec', () => {
  it('fills every field with a default and is plain JSON', () => {
    const spec = createSpec({ id: 'c', type: 'line', source })
    expect(spec.version).toBe(CHART_SPEC_VERSION)
    expect(spec.subtype).toBe('plain')
    expect(spec.title).toBeNull()
    expect(spec.legend).toEqual({ show: 'auto', position: 'bottom' })
    expect(spec.axes.y.gridlines).toBe(true)
    expect(spec.axes.x.gridlines).toBe(false)
    expect(JSON.parse(JSON.stringify(spec))).toEqual(spec)
  })

  it('has a label and at least one subtype for every chart type', () => {
    for (const type of CHART_TYPES) {
      expect(CHART_LABELS[type]).toBeTruthy()
      expect(CHART_SUBTYPES[type].length).toBeGreaterThan(0)
      for (const subtype of CHART_SUBTYPES[type]) expect(subtypeLabel(type, subtype)).toBeTruthy()
    }
    expect(CHART_TYPES).toHaveLength(19)
  })
})

describe('migrateSpec', () => {
  it('round-trips a current spec unchanged', () => {
    const spec = specOf('combo', 'default', {
      title: 'Revenue',
      subtitle: 'FY24',
      legend: { show: false, position: 'right' },
      series: { 0: { name: 'Rev', color: '#112233', kind: 'line', secondary: true }, 2: { hidden: true } },
      dataLabels: true,
      labelFormat: '0.0%',
      palette: 'forest',
    })
    expect(migrateSpec(JSON.parse(JSON.stringify(spec)))).toEqual(spec)
  })

  it('upgrades the unversioned draft shape', () => {
    const migrated = migrateSpec({ id: 'old', kind: 'column', stacked: true, sheetId: 's1', range: source.range, title: 'Old chart' })
    expect(migrated).not.toBeNull()
    expect(migrated?.version).toBe(CHART_SPEC_VERSION)
    expect(migrated?.type).toBe('column')
    expect(migrated?.subtype).toBe('stacked')
    expect(migrated?.source).toEqual(source)
    expect(migrated?.title).toBe('Old chart')
    expect(migrated?.options.holeSize).toBe(55)
  })

  it('fills fields a file is missing with defaults', () => {
    const migrated = migrateSpec({ version: 1, id: 'c', type: 'pie', source })
    // A version-2 chart is read as the built-in Classic style (with its palette), following the app theme.
    expect(migrated).toEqual({ ...createSpec({ id: 'c', type: 'pie', source }), style: classicWithPalette(PALETTES.default) })
  })

  it('drops unknown fields and repairs invalid values', () => {
    const migrated = migrateSpec({
      version: 1,
      id: 'c',
      type: 'histogram',
      subtype: 'nonsense',
      source: { sheetId: 's1', range: { startRow: 5, endRow: 0, startColumn: 2, endColumn: 0 } },
      orientation: 'diagonal',
      legend: { show: 'yes', position: 'middle' },
      axes: { y: { min: 'low', max: 10, log: 'true', format: 0 } },
      series: { 0: { color: '#fff', kind: 'pie' }, x: { name: 'bad key' }, 3: 'nope' },
      palette: 'neon',
      options: { holeSize: 500, binCount: -3, binRule: 'magic', totals: [1, 'a', -1, 2.5, 4], quartiles: 'median' },
      future: { anything: true },
    })
    expect(migrated?.subtype).toBe('histogram')
    expect(migrated?.source.range).toEqual({ startRow: 0, endRow: 5, startColumn: 0, endColumn: 2 })
    expect(migrated?.orientation).toBe('auto')
    expect(migrated?.legend).toEqual({ show: 'auto', position: 'bottom' })
    expect(migrated?.axes.y).toMatchObject({ min: null, max: 10, log: false, format: null })
    expect(migrated?.series).toEqual({ 0: { color: '#fff' } })
    expect(migrated?.palette).toBe('default')
    expect(migrated?.options).toMatchObject({ holeSize: 90, binCount: 10, binRule: 'auto', totals: [1, 4], quartiles: 'exclusive' })
    expect(migrated).not.toHaveProperty('future')
  })

  it('keeps what it understands from a newer version', () => {
    const migrated = migrateSpec({ ...specOf('line', 'smooth'), version: 99, hologram: true })
    expect(migrated?.type).toBe('line')
    expect(migrated?.subtype).toBe('smooth')
  })

  it('rejects things that are not charts', () => {
    expect(migrateSpec(null)).toBeNull()
    expect(migrateSpec('chart')).toBeNull()
    expect(migrateSpec({ version: 1, type: 'hologram', source })).toBeNull()
    expect(migrateSpec({ version: 1, type: 'line' })).toBeNull()
    expect(migrateSpec({ version: 1, type: 'line', source: { sheetId: 's1', range: { startRow: -1, endRow: 2, startColumn: 0, endColumn: 0 } } })).toBeNull()
  })
})

describe('tableOptionsOf', () => {
  it('passes the data settings through for most charts', () => {
    expect(tableOptionsOf(specOf('column'))).toEqual({ orientation: 'auto', headers: 'auto', categories: 'auto' })
    expect(tableOptionsOf(specOf('line', 'plain', { orientation: 'rows', headers: false, categories: true }))).toEqual({ orientation: 'rows', headers: false, categories: true })
  })

  it('reads the first column as X for scatter and bubble charts unless told otherwise', () => {
    expect(tableOptionsOf(specOf('scatter')).categories).toBe(true)
    expect(tableOptionsOf(specOf('bubble')).categories).toBe(true)
    expect(tableOptionsOf(specOf('scatter', 'markers', { categories: false })).categories).toBe(false)
  })
})

describe('changeType', () => {
  it('keeps data, titles, legend, axes, palette and series colours', () => {
    const spec = specOf('column', 'stacked', {
      title: 'Sales',
      legend: { show: true, position: 'top' },
      palette: 'aqua',
      series: { 0: { color: '#123456', name: 'A' } },
      dataLabels: true,
    })
    const next = changeType(spec, 'line', 'markers')
    expect(next).toMatchObject({ type: 'line', subtype: 'markers', title: 'Sales', palette: 'aqua', dataLabels: true })
    expect(next.legend).toEqual(spec.legend)
    expect(next.source).toEqual(spec.source)
    expect(next.series).toEqual({ 0: { color: '#123456', name: 'A' } })
  })

  it('falls back to the first subtype when the requested one does not exist', () => {
    expect(changeType(specOf('column', 'stacked'), 'pie').subtype).toBe('pie')
    expect(changeType(specOf('column', 'stacked'), 'bar', 'nope').subtype).toBe('clustered')
  })

  it('drops combo-only series settings when leaving combo', () => {
    const spec = specOf('combo', 'default', { series: { 0: { kind: 'line', secondary: true, color: '#abcdef' }, 1: { kind: 'area' } } })
    expect(changeType(spec, 'column').series).toEqual({ 0: { color: '#abcdef' } })
    expect(changeType(spec, 'combo').series).toEqual(spec.series)
  })
})
