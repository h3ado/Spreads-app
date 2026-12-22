import { getNumfmtParseValueFilter, isRealNum, type ICellData, type IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { parseCell } from '../../src/io/a1'
import { MORE_PERSONAL_TEMPLATES } from '../../src/workbook/templates/personal'
import { rangeOf, type SheetRange } from '../../src/workbook/templates/sheet-builder'

const resource = (data: Partial<IWorkbookData>, name: string) => JSON.parse(data.resources!.find((r) => r.name === name)!.data) as Record<string, any>
const build = (id: string) => MORE_PERSONAL_TEMPLATES.find((t) => t.id === id)!.build()
/** The cell at an A1 address; undefined where the template leaves it empty. */
const cell = (data: Partial<IWorkbookData>, sheetId: string, address: string): ICellData => {
  const { row, column } = parseCell(address)!
  return data.sheets![sheetId]!.cellData![row]?.[column] as ICellData
}

/** The later Personal templates (src/workbook/templates/personal.ts): structure only; the e2e personal-templates.spec.ts calculates them. */
describe('More Personal templates', () => {
  it('has the nine templates in gallery order, with unique sentence-case titles and a description each', () => {
    expect(MORE_PERSONAL_TEMPLATES.map((t) => t.id)).toEqual(['annual-budget', 'subscriptions', 'trip', 'split', 'workout', 'meals', 'fuel', 'job-search', 'event'])
    expect(new Set(MORE_PERSONAL_TEMPLATES.map((t) => t.title)).size).toBe(9)
    for (const t of MORE_PERSONAL_TEMPLATES) {
      expect(t.title, t.id).toMatch(/^[A-Z][a-z]+( [a-z]+)*$/)
      expect(t.description.length, t.id).toBeGreaterThan(20)
    }
  })

  it('builds each one as a workbook with a title and a subtitle on every sheet, formulas and yellow inputs', () => {
    for (const t of MORE_PERSONAL_TEMPLATES) {
      const data = t.build()
      const sheets = data.sheetOrder!.map((id) => data.sheets![id]!)
      expect(sheets.length, t.id).toBeGreaterThan(0)
      expect(new Set(sheets.map((s) => s.id)).size, t.id).toBe(sheets.length)
      for (const s of sheets) {
        const title = s.cellData![0][0]
        expect(title.v ?? title.f, `${t.id} ${s.name}`).toBeTruthy()
        expect((title.s as { fs?: number }).fs, `${t.id} ${s.name}`).toBe(18)
        expect(typeof s.cellData![1][0].v, `${t.id} ${s.name}`).toBe('string')
        // Only header rows are frozen: a frozen first column would clip the title.
        expect(s.freeze?.xSplit ?? 0, `${t.id} ${s.name}`).toBe(0)
      }
      const cells: ICellData[] = sheets.flatMap((s) => Object.values(s.cellData!).flatMap((row) => Object.values(row) as ICellData[]))
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(5)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      for (const c of cells) {
        if (c.t !== 1 || typeof c.v !== 'string') continue
        // No text that looks like a number or a date with a two-digit year (the error checks would flag it).
        expect(/^\s*[-+]?[$€£¥]?\s*[\d,]*\.?\d+\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
        expect(/^\s*(\d{1,2}[-/ ])?[A-Za-z]{3,9}[-/ ,]+'?\d{2}\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
        // Nor text that Univer itself reads as a number or a date ("21 Dec"): it marks such a cell with a green corner.
        expect(isRealNum(c.v) || !!getNumfmtParseValueFilter(c.v), `${t.id}: "${c.v}"`).toBe(false)
        // An empty string is not a value: such a cell stops the text beside it from running over.
        expect(c.v, t.id).not.toBe('')
      }
    }
  })

  it('never puts the same sample formula on both sides of a different one (the inconsistent-formula check)', () => {
    for (const t of MORE_PERSONAL_TEMPLATES) {
      const data = t.build()
      for (const s of Object.values(data.sheets!)) {
        const rows = s!.cellData!
        for (const [r, row] of Object.entries(rows)) {
          for (const [c, value] of Object.entries(row)) {
            const own = (value as ICellData).f
            if (!own || !/^=TODAY\(\)[-+]\d+$/.test(own)) continue
            const above = rows[Number(r) - 1]?.[Number(c)]?.f
            const below = rows[Number(r) + 1]?.[Number(c)]?.f
            expect(above !== undefined && above === below && above !== own, `${t.id} ${s!.name} row ${Number(r) + 1}: ${above} / ${own} / ${below}`).toBe(false)
          }
        }
      }
    }
  })

  it('keeps every sample value inside its own dropdown, tick box or number limit', () => {
    type Rule = { type: string; ranges: SheetRange[]; formula1?: string; formula2?: string }
    let checked = 0
    for (const t of MORE_PERSONAL_TEMPLATES) {
      const data = t.build()
      const validations = data.resources?.find((r) => r.name === 'SHEET_DATA_VALIDATION_PLUGIN')
      if (!validations) continue
      for (const [sheetId, rules] of Object.entries(JSON.parse(validations.data) as Record<string, Rule[]>)) {
        const rows = data.sheets![sheetId]!.cellData!
        /** The typed values in a range (formulas and empty cells left out). */
        const valuesIn = (range: SheetRange): Array<string | number> => {
          const values: Array<string | number> = []
          for (let r = range.startRow; r <= range.endRow; r++) {
            for (let c = range.startColumn; c <= range.endColumn; c++) {
              const value = rows[r]?.[c]
              if (value && !value.f && (typeof value.v === 'string' || typeof value.v === 'number')) values.push(value.v)
            }
          }
          return values
        }
        for (const rule of rules) {
          const samples = rule.ranges.flatMap(valuesIn)
          const where = `${t.id} ${sheetId} ${JSON.stringify(rule.ranges[0])}`
          if (rule.type === 'list') {
            // The items themselves, or the cells of this sheet they are taken from ("=$L$11:$L$18").
            const source = rule.formula1!
            expect(source.includes('!'), where).toBe(false)
            const items = source.startsWith('=') ? valuesIn(rangeOf(source.slice(1))) : (JSON.parse(source) as string[])
            expect(items.length, where).toBeGreaterThan(1)
            for (const sample of samples) expect(items, where).toContain(sample)
          } else if (rule.type === 'checkbox') {
            for (const sample of samples) expect(sample, where).toBe(1)
          } else {
            expect(rule.type, where).toBe('whole')
            for (const sample of samples) {
              expect(Number.isInteger(sample), `${where}: ${sample}`).toBe(true)
              expect(Number(sample), where).toBeGreaterThanOrEqual(Number(rule.formula1))
              expect(Number(sample), where).toBeLessThanOrEqual(Number(rule.formula2))
            }
          }
          checked += samples.length
        }
      }
    }
    // Dropdown, tick box and number samples across the nine templates.
    expect(checked).toBeGreaterThan(200)
  })

  it('charts the annual budget by rows: the month header and the two summary rows under it', () => {
    const data = build('annual-budget')
    const spec = resource(data, 'SHEET_DRAWING_PLUGIN').annual.data['annual-chart'].data.spec
    expect(spec).toMatchObject({ type: 'column', orientation: 'rows', headers: true, categories: true, source: { sheetId: 'annual', range: { startRow: 3, endRow: 5, startColumn: 0, endColumn: 12 } } })
    // Month names are text, the average divides the total, and the running balance adds to last month's.
    expect(cell(data, 'annual', 'B4')).toMatchObject({ v: 'Jan', t: 1 })
    expect(cell(data, 'annual', 'N12').f).toBe('=SUM(B12:M12)')
    expect(cell(data, 'annual', 'O12').f).toBe('=N12/12')
    expect(cell(data, 'annual', 'B9').f).toBe('=B7')
    expect(cell(data, 'annual', 'C9').f).toBe('=B9+C7')
    expect(data.sheets!.annual!.freeze).toMatchObject({ xSplit: 0, ySplit: 4 })
    expect(resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').annual[0].rule).toMatchObject({ subType: 'number', operator: 'lessThan', value: 0 })
  })

  it('gives the subscription tracker its dropdowns, the category list as a range, and renewal colours', () => {
    const data = build('subscriptions')
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').subs
    expect(rules.map((r: { formula1: string }) => r.formula1)).toEqual(['=$L$11:$L$18', '["Weekly","Monthly","Quarterly","Yearly"]', '["Yes","No","Maybe"]'])
    // The category list only warns; billing and Keep? refuse anything else.
    expect(rules.map((r: { errorStyle: number }) => r.errorStyle)).toEqual([2, 1, 1])
    const formats = resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').subs
    expect(formats[0].rule.value).toBe('=AND(ISNUMBER($I11),$I11<=7)')
    expect(formats.map((f: { rule: { type: string } }) => f.rule.type)).toEqual(['highlightCell', 'highlightCell', 'highlightCell', 'dataBar'])
    expect(cell(data, 'subs', 'H11').f).toContain('EDATE(G11,CEILING(DATEDIF(G11,TODAY(),"m")+1,')
    // Sample dates are day serial numbers.
    expect(cell(data, 'subs', 'G11').v).toBe(45354)
  })

  it('keeps a blank column between the amount and the tick boxes of Split expenses', () => {
    const data = build('split')
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').split
    expect(rules[0]).toMatchObject({ type: 'list', formula1: '=$A$5:$A$8', errorStyle: 1 })
    expect(rules[1]).toMatchObject({ type: 'checkbox', ranges: [{ startRow: 13, endRow: 32, startColumn: 5, endColumn: 8 }] })
    expect(cell(data, 'split', 'E14')).toBeUndefined()
    expect(cell(data, 'split', 'F14')).toMatchObject({ v: 1, t: 2 })
    expect(cell(data, 'split', 'J14').f).toBe('=IF(D14="","",SUM(F14:I14))')
    expect(cell(data, 'split', 'C6').f).toBe('=IF(A6="","",SUMPRODUCT($G$14:$G$33,$K$14:$K$33))')
    // The tick columns are headed with the names typed above.
    expect(cell(data, 'split', 'G13').f).toBe('=$A$6&""')
    // A balance is green only when it is a number above zero: "greater than 0" alone is also true of text, such as the empty balance of a row without a name.
    expect(resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').split[0].rule).toMatchObject({ subType: 'formula', value: '=AND(ISNUMBER($D5),$D5>0)' })
  })

  it('uses tick boxes that hold 1, and strikes the ticked rows through', () => {
    const packing = build('trip')
    expect(packing.sheetOrder).toEqual(['trip-budget', 'trip-days', 'trip-pack'])
    expect(resource(packing, 'SHEET_DATA_VALIDATION_PLUGIN')['trip-pack'].map((r: { type: string }) => r.type)).toEqual(['list', 'checkbox'])
    expect(resource(packing, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN')['trip-pack'][0].rule).toMatchObject({ value: '=$C7=1', style: { st: { s: 1 } } })
    expect(cell(packing, 'trip-pack', 'C7').v).toBe(1)
    const meals = build('meals')
    expect(meals.sheetOrder).toEqual(['meal-plan', 'groceries'])
    expect(cell(meals, 'groceries', 'B7').f).toBe('=SUMIFS(E11:E35,F11:F35,"<>1")')
    // "Tue · 6 Jan": with the dot it is not a date to Univer, which would mark "Tue 6 Jan" as a number stored as text.
    expect(cell(meals, 'meal-plan', 'C7').f).toBe('=IF($B$4="","Day 2",TEXT($B$4+1,"ddd")&" · "&TEXT($B$4+1,"d mmm"))')
    expect(getNumfmtParseValueFilter('Tue 6 Jan')).toBeTruthy()
    expect(getNumfmtParseValueFilter('Tue · 6 Jan')).toBeNull()
    // The meal rows are two lines tall and stay so (ia: 0 turns the automatic row height off).
    expect(meals.sheets!['meal-plan']!.rowData).toMatchObject({ 7: { h: 46, ia: 0 }, 10: { h: 46, ia: 0 } })
    const event = build('event')
    expect(event.sheetOrder).toEqual(['event-overview', 'event-guests', 'event-budget', 'event-tasks'])
    expect(resource(event, 'SHEET_DATA_VALIDATION_PLUGIN')['event-tasks'].map((r: { type: string }) => r.type)).toEqual(['checkbox', 'whole'])
  })

  it('takes the workout log\'s exercises from its summary and charts the best lifts', () => {
    const data = build('workout')
    expect(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').workout[0]).toMatchObject({ formula1: '=$I$8:$I$15', errorStyle: 1 })
    const spec = resource(data, 'SHEET_DRAWING_PLUGIN').workout.data['workout-chart'].data.spec
    expect(spec.extraRanges).toEqual([{ startRow: 6, endRow: 14, startColumn: 10, endColumn: 11 }])
    expect(cell(data, 'workout', 'G8').f).toBe('=IF(OR(D8="",E8=""),"",ROUND(E8*(1+D8/30),1))')
  })

  it('works out the fuel log\'s distance with one formula for every row, and charts consumption by date', () => {
    const data = build('fuel')
    expect(cell(data, 'fuel', 'F10').f).toBe('=IF(AND(ISNUMBER(B10),ISNUMBER(B9)),B10-B9,"")')
    expect(cell(data, 'fuel', 'F11').f).toBe('=IF(AND(ISNUMBER(B11),ISNUMBER(B10)),B11-B10,"")')
    expect(resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').fuel[0].rule.type).toBe('colorScale')
    const spec = resource(data, 'SHEET_DRAWING_PLUGIN').fuel.data['fuel-chart'].data.spec
    expect(spec).toMatchObject({ type: 'line', headers: true, categories: true, source: { range: { startColumn: 0, endColumn: 0 } }, extraRanges: [{ startColumn: 6, endColumn: 6 }] })
  })

  it('lists the job search stages as a strict dropdown and greys out the closed rows', () => {
    const data = build('job-search')
    expect(JSON.parse(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').jobs[0].formula1)).toEqual(['Wishlist', 'Applied', 'Phone screen', 'Interview', 'Offer', 'Rejected', 'Withdrawn'])
    const formats = resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').jobs
    expect(formats[2].rule).toMatchObject({ value: '=OR($D14="Rejected",$D14="Withdrawn")', style: { cl: { rgb: '#595959' } } })
    expect(cell(data, 'jobs', 'C14').f).toBe('=TODAY()-45')
    // Every sample value under the strict list is one of its items.
    const stages = new Set(JSON.parse(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').jobs[0].formula1) as string[])
    for (let row = 14; row <= 43; row++) {
      const stage = cell(data, 'jobs', `D${row}`)?.v
      if (stage !== undefined) expect(stages.has(String(stage)), String(stage)).toBe(true)
    }
  })

  it('adds the event planner up across its sheets', () => {
    const data = build('event')
    expect(cell(data, 'event-overview', 'B9').f).toBe('=SUM(Guests!C5:C44)')
    expect(cell(data, 'event-overview', 'B5').f).toBe('=TODAY()+60')
    expect(cell(data, 'event-tasks', 'C5').f).toBe('=IF(OR(B5="",Overview!$B$5=""),"",Overview!$B$5-7*B5)')
    // The budget's totals are a blank row away from the data its category summary reads.
    expect(data.sheets!['event-budget']!.cellData![24]).toBeUndefined()
    expect(cell(data, 'event-budget', 'C26').f).toBe('=SUM(C5:C24)')
    expect(cell(data, 'event-budget', 'J5').f).toBe('=IF(I5="","",SUMIFS($C$5:$C$24,$B$5:$B$24,I5))')
    expect(resource(data, 'SHEET_DRAWING_PLUGIN')['event-overview'].data['event-replies'].data.spec).toMatchObject({ type: 'pie', subtype: 'doughnut' })
    expect(cell(data, 'event-guests', 'E5').f).toBe('=IF(A5="","",IF(D5="Yes",C5,0))')
  })
})
