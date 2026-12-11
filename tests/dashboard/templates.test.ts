import { describe, expect, it } from 'vitest'
import { migrateSpec } from '../../src/charts/model'
import { migrateSlicer } from '../../src/data/pivot/slicers'
import { DASHBOARD_TEMPLATES } from '../../src/dashboard/templates'
import { readDashboard } from '../../src/dashboard/model'

describe('dashboard templates', () => {
  for (const template of DASHBOARD_TEMPLATES) {
    it(`${template.title}: a table, two charts, two slicers on it, KPI cells and dashboard settings`, () => {
      const book = template.build()
      const resource = (name: string) => JSON.parse(book.resources!.find((r) => r.name === name)!.data)
      const tables = resource('SHEET_TABLE_PLUGIN') as Record<string, { tables: Array<{ id: string; columns: Array<{ displayName: string }> }> }>
      const [table] = Object.values(tables).flatMap((entry) => entry.tables)
      const drawings = resource('SHEET_DRAWING_PLUGIN') as Record<string, { data: Record<string, { componentKey: string; data: { slicer?: unknown; spec?: unknown } }> }>
      const all = Object.values(drawings).flatMap((entry) => Object.values(entry.data))
      const charts = all.filter((d) => d.componentKey === 'sheet-chart').map((d) => migrateSpec(d.data.spec))
      const slicers = all.filter((d) => d.componentKey === 'sheet-data-slicer').map((d) => migrateSlicer(d.data.slicer))
      expect(charts).toHaveLength(2)
      expect(charts.every((c) => c !== null && book.sheets![c.source.sheetId])).toBe(true)
      expect(slicers).toHaveLength(2)
      for (const slicer of slicers) {
        expect(slicer?.source).toEqual({ kind: 'table', tableId: table.id })
        expect(table.columns.map((c) => c.displayName)).toContain(slicer?.column)
      }
      const settings = readDashboard(resource('SHEET_DASHBOARD_PLUGIN'))
      expect(settings.sheets).toHaveLength(1)
      const dash = book.sheets![settings.sheets[0]]!
      // KPI formulas follow the slicers through SUBTOTAL; they carry a cached value for the first paint.
      const kpi = dash.cellData![4][0]
      expect(kpi.f).toMatch(/^=SUBTOTAL\(109,/)
      expect(typeof kpi.v).toBe('number')
    })
  }
})
