import type { ICellData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { BUSINESS_TEMPLATES, GRADE_BOOK_TEMPLATE, PERSONAL_TEMPLATES } from '../../src/workbook/templates/everyday'

/** The Personal and Business templates (src/workbook/templates/everyday.ts): structure only; the e2e calculates them. */
describe('Personal and Business templates', () => {
  const all = [...PERSONAL_TEMPLATES, ...BUSINESS_TEMPLATES, GRADE_BOOK_TEMPLATE]

  it('has six personal and three business templates and the grade book (School), with unique ids, titles and descriptions', () => {
    expect(PERSONAL_TEMPLATES.map((t) => t.id)).toEqual(['expenses', 'timesheet', 'net-worth', 'savings', 'debt', 'habits'])
    expect(BUSINESS_TEMPLATES.map((t) => t.id)).toEqual(['inventory', 'pipeline', 'break-even'])
    expect(GRADE_BOOK_TEMPLATE.id).toBe('grades')
    expect(new Set(all.map((t) => t.title)).size).toBe(all.length)
    for (const t of all) expect(t.description.length).toBeGreaterThan(20)
  })

  it('builds each one as a workbook with a titled sheet, formulas and yellow inputs', () => {
    for (const t of all) {
      const data = t.build()
      const sheets = data.sheetOrder!.map((id) => data.sheets![id]!)
      expect(sheets.length, t.id).toBeGreaterThan(0)
      const cells: ICellData[] = sheets.flatMap((s) => Object.values(s.cellData!).flatMap((row) => Object.values(row) as ICellData[]))
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(5)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      expect(sheets[0].cellData![0][0].v, t.id).toBeTruthy()
    }
  })

  it('makes the habit tracker follow the month in A3', () => {
    const data = PERSONAL_TEMPLATES.find((t) => t.id === 'habits')!.build()
    const sheet = Object.values(data.sheets!)[0]!
    expect(sheet.cellData![2][0].v).toBe(46023)
    expect(sheet.cellData![4][1].f).toContain('$A$3')
  })
})
