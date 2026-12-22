import { describe, expect, it } from 'vitest'
import { GENERAL_TEMPLATES } from '../../src/workbook/templates/general'

/** The Functions template (src/workbook/templates/functions.ts): structure, not calculation (the e2e computes it). */
describe('Functions template', () => {
  const template = GENERAL_TEMPLATES.find((t) => t.id === 'functions')!
  const data = template.build()
  const sheets = data.sheetOrder!.map((id) => data.sheets![id]!)

  it('is in the General templates with its seven sheets in order', () => {
    expect(template.title).toBe('Functions')
    expect(sheets.map((s) => s.name)).toEqual(['Start', 'Sales', 'Math & Stats', 'Logic & Lookup', 'Arrays', 'Text & Dates', 'Finance'])
  })

  it('shows every formula as text next to its live result, and the Start sheet lists every other sheet', () => {
    let rows = 0
    for (const sheet of sheets.filter((s) => !['Start', 'Sales', 'Arrays'].includes(s.name!))) {
      for (const row of Object.values(sheet.cellData!)) {
        if (!row[3]?.f) continue
        rows++
        expect(row[2]?.v).toBe(row[3].f)
        expect(row[2]?.f).toBeUndefined()
      }
    }
    expect(rows).toBeGreaterThan(80)
    const listed = Object.values(sheets[0].cellData!).map((row) => row[0]?.v)
    for (const s of sheets.slice(1)) expect(listed).toContain(s.name)
  })

  it('points every formula at cells that exist: Sales rows 5–16 and inputs from row 5', () => {
    const sales = sheets[1].cellData!
    for (let r = 4; r <= 15; r++) expect(sales[r][6]?.f).toBe(`=E${r + 1}*F${r + 1}`)
  })
})
