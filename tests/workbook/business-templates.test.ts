import type { ICellData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { createChecker, type RuleSheet } from '../../src/audit/errors/rules'
import { DEFAULT_RULES } from '../../src/audit/store'
import { parseCell } from '../../src/io/a1'
import { MORE_BUSINESS_TEMPLATES } from '../../src/workbook/templates/business'
import { col } from '../../src/workbook/templates/sheet-builder'

type Book = Partial<IWorkbookData>
type Sheet = Partial<IWorksheetData>
interface Area { startRow: number; endRow: number; startColumn: number; endColumn: number }
interface Validation { type: string; ranges: Area[]; formula1?: string; errorStyle?: number }

const build = (id: string): Book => MORE_BUSINESS_TEMPLATES.find((t) => t.id === id)!.build()
const sheetsOf = (data: Book): Sheet[] => data.sheetOrder!.map((id) => data.sheets![id]!)
const cellsOf = (sheet: Sheet): ICellData[] => Object.values(sheet.cellData!).flatMap((row) => Object.values(row) as ICellData[])
const resource = (data: Book, name: string) => JSON.parse(data.resources!.find((r) => r.name === name)!.data) as Record<string, any>
/** The cell at an A1 address, on the first sheet unless another is named. */
function at(data: Book, address: string, sheetId = data.sheetOrder![0]): ICellData {
  const { row, column } = parseCell(address)!
  return (data.sheets![sheetId]!.cellData as Record<number, Record<number, ICellData>>)[row]?.[column] ?? {}
}

/**
 * A built sheet as the error-checking rules see one. Formula results are not known here (the
 * e2e calculates them), so the rules that only read formula text and typed values are exact,
 * and "omits adjacent cells" finds typed numbers beside a range but not calculated ones.
 */
function ruleSheet(sheet: Sheet): RuleSheet {
  const cellData = sheet.cellData as Record<number, Record<number, ICellData>>
  return {
    rowCount: sheet.rowCount!,
    columnCount: sheet.columnCount!,
    cell: (row, column) => {
      const raw = cellData[row]?.[column]
      const formula = typeof raw?.f === 'string' ? raw.f : null
      const value = formula ? null : (raw?.v as string | number | undefined) ?? null
      return value === null && !formula ? null : { value, formula, text: typeof value === 'string' }
    },
    protection: null,
    tables: [],
  }
}

/** The Business group's later templates (src/workbook/templates/business.ts): structure only; the e2e calculates them. */
describe('More Business templates', () => {
  it('has the twelve templates in gallery order, with unique titles in sentence case and a description each', () => {
    expect(MORE_BUSINESS_TEMPLATES.map((t) => t.id)).toEqual(['cash-flow', 'pnl', 'quote', 'rota', 'leave', 'okr', 'risks', 'issues', 'billable', 'price-list', 'kpi', 'assets'])
    expect(MORE_BUSINESS_TEMPLATES.map((t) => t.title)).toEqual([
      'Cash flow forecast', 'Profit and loss', 'Quote', 'Staff rota', 'Leave tracker', 'OKR tracker', 'Risk register', 'Issue tracker', 'Billable hours', 'Price list', 'KPI scorecard', 'Asset register',
    ])
    for (const t of MORE_BUSINESS_TEMPLATES) expect(t.description.length, t.id).toBeGreaterThan(20)
  })

  it('builds each one with a title and a subtitle, formulas, yellow inputs and no text that looks like a number', () => {
    for (const t of MORE_BUSINESS_TEMPLATES) {
      const data = t.build()
      const sheets = sheetsOf(data)
      expect(new Set(sheets.map((s) => s.id)).size, t.id).toBe(sheets.length)
      for (const address of ['A1', 'A2']) expect(typeof at(data, address).v, `${t.id} ${address}`).toBe('string')
      const cells = sheets.flatMap(cellsOf)
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(5)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      // No text that looks like a number (the "number stored as text" check would flag it).
      for (const c of cells) if (c.t === 1 && typeof c.v === 'string') expect(/^\s*[-+]?\d+(\.\d+)?\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
    }
  })

  it('gives the background error checks nothing to flag in what is typed and how the formulas are written', () => {
    for (const t of MORE_BUSINESS_TEMPLATES) {
      for (const sheet of sheetsOf(t.build())) {
        const checker = createChecker(ruleSheet(sheet), DEFAULT_RULES)
        const found: string[] = []
        for (const [row, cells] of Object.entries(sheet.cellData!)) {
          for (const column of Object.keys(cells)) {
            const issue = checker.check(Number(row), Number(column))
            if (issue) found.push(`${t.id} ${sheet.name} ${col(Number(column))}${Number(row) + 1}: ${issue.title}`)
          }
        }
        expect(found).toEqual([])
      }
    }
  })

  it('uses functions Excel has: none of this app\'s own', () => {
    for (const t of MORE_BUSINESS_TEMPLATES) {
      for (const c of sheetsOf(t.build()).flatMap(cellsOf)) {
        if (c.f) expect(/\b(CAGR|PAYBACK|WACC|CAPM)\(|\b(BS|TA|PERF)\.[A-Z]/i.test(c.f), `${t.id}: ${c.f}`).toBe(false)
      }
    }
  })

  it('keeps every sample value inside its own dropdown list', () => {
    for (const t of MORE_BUSINESS_TEMPLATES) {
      const data = t.build()
      if (!data.resources?.some((r) => r.name === 'SHEET_DATA_VALIDATION_PLUGIN')) continue
      const names = new Map(sheetsOf(data).map((s) => [s.name!, s.id!]))
      for (const [sheetId, rules] of Object.entries(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN') as Record<string, Validation[]>)) {
        for (const rule of rules.filter((r) => r.type === 'list')) {
          let allowed: string[]
          if (rule.formula1!.startsWith('=')) {
            // A range of this sheet or another: "=$I$9:$I$14", "=Team!$A$9:$A$18".
            const [, name, from, to] = /^=(?:(.+)!)?(\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?\d+)$/.exec(rule.formula1!)!
            const [a, b] = [parseCell(from.replace(/\$/g, ''))!, parseCell(to.replace(/\$/g, ''))!]
            const source = (data.sheets![name ? names.get(name)! : sheetId]!.cellData ?? {}) as Record<number, Record<number, ICellData>>
            allowed = []
            for (let r = a.row; r <= b.row; r++) for (let c = a.column; c <= b.column; c++) if (source[r]?.[c]?.v !== undefined) allowed.push(String(source[r][c].v))
          } else allowed = JSON.parse(rule.formula1!) as string[]
          expect(allowed.length, `${t.id} ${rule.formula1}`).toBeGreaterThan(1)
          const sheet = data.sheets![sheetId]!.cellData as Record<number, Record<number, ICellData>>
          for (const area of rule.ranges) {
            for (let r = area.startRow; r <= area.endRow; r++) {
              for (let c = area.startColumn; c <= area.endColumn; c++) {
                const value = sheet[r]?.[c]?.v
                if (value !== undefined) expect(allowed, `${t.id} ${col(c)}${r + 1}`).toContain(String(value))
              }
            }
          }
        }
      }
    }
  })

  it('charts the two month grids from a table of formulas beside them, one month a row', () => {
    const cash = build('cash-flow')
    expect(resource(cash, 'SHEET_DRAWING_PLUGIN')['cash-flow'].data['cash-chart'].data.spec).toMatchObject({
      type: 'column', headers: true, categories: true, extraRanges: [], source: { sheetId: 'cash-flow', range: { startRow: 16, endRow: 28, startColumn: 15, endColumn: 16 } },
    })
    expect([at(cash, 'P18').f, at(cash, 'Q18').f, at(cash, 'P29').f, at(cash, 'Q29').f]).toEqual(['=B7', '=B23', '=M7', '=M23'])
    // Month names are text formulas ("Dec '26"), and the balances have no total beside them.
    expect(at(cash, 'M7').f).toBe('=IF($B$4="","",TEXT(EDATE($B$4,11),"mmm \'yy"))')
    expect(at(cash, 'N22').f).toBe('=SUM(B22:M22)')
    expect(at(cash, 'N23')).toEqual({})

    const pnl = build('pnl')
    expect(resource(pnl, 'SHEET_DRAWING_PLUGIN').pnl.data['pnl-chart'].data.spec).toMatchObject({ type: 'combo', headers: true, categories: true, source: { range: { startRow: 16, endRow: 28, startColumn: 16, endColumn: 18 } } })
    expect([at(pnl, 'Q29').f, at(pnl, 'R29').f, at(pnl, 'S29').f]).toEqual(['=M7', '=M12', '=M32'])
    // In the Total column a margin is the months' ratio, not a sum of percentages.
    expect(at(pnl, 'M18').f).toBe('=IF(M12=0,0,M17/M12)')
    expect(at(pnl, 'N18').f).toBe('=IF(N12=0,0,N17/N12)')
    expect(at(pnl, 'N17').f).toBe('=SUM(B17:M17)')
    expect(at(pnl, 'M31').f).toBe('=MAX(0,M28*$B$5)')
  })

  it('opens the two month grids on a healthy year: cash never below zero, and a profit every month', () => {
    const month = (data: Book, column: number, rows: number[]) => rows.reduce((sum, row) => sum + Number(at(data, `${col(column)}${row}`).v), 0)
    const cash = build('cash-flow')
    let balance = Number(at(cash, 'B5').v)
    const closing: number[] = []
    for (let c = 1; c <= 12; c++) closing.push(balance += month(cash, c, [10, 11, 12]) - month(cash, c, [15, 16, 17, 18, 19, 20]))
    expect(closing).toEqual([12200, 11100, 12500, 10900, 13800, 17900, 16200, 14500, 17600, 18000, 22300, 29600])
    expect(Math.min(...closing)).toBeGreaterThan(0)

    const pnl = build('pnl')
    const operating = Array.from({ length: 12 }, (_, i) => month(pnl, 1 + i, [9, 10, 11]) - month(pnl, 1 + i, [14, 15]) - month(pnl, 1 + i, [20, 21, 22, 23, 24, 25, 26]))
    expect(operating).toEqual([2930, 1100, 1470, 3600, 7570, 7990, 5320, 1560, 5040, 11440, 12410, 14730])
    expect(Math.min(...operating)).toBeGreaterThan(0)
  })

  it('takes the leave requests\' employees from the Team sheet and counts working days without its holidays', () => {
    const data = build('leave')
    expect(data.sheetOrder).toEqual(['team', 'requests'])
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').requests as Validation[]
    expect(rules.map((r) => r.formula1)).toEqual(['=Team!$A$9:$A$18', '["Holiday","Sick","Other"]', '["Approved","Pending","Declined"]'])
    expect(rules.every((r) => r.errorStyle === 1)).toBe(true)
    expect(at(data, 'E5', 'requests').f).toBe('=IF(OR(C5="",D5=""),"",NETWORKDAYS(C5,D5,Team!$I$9:$I$18))')
    expect(at(data, 'E9').f).toBe('=IF(A9="","",B9-C9)')
    // The holidays are dates: 2026-01-01 first.
    expect([at(data, 'H9').v, at(data, 'I9').v]).toEqual(['New Year\'s Day', 46023])
    // 2026-04-06 to 2026-04-17, entered as dates.
    expect([at(data, 'C7', 'requests').v, at(data, 'D7', 'requests').v]).toEqual([46118, 46129])
  })

  it('scores risks, limits likelihood and impact to 1 to 5, and counts the open ones on a five by five heat map', () => {
    const data = build('risks')
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').risks as Array<Validation & { formula2?: string }>
    expect(rules.find((r) => r.type === 'whole')).toMatchObject({ formula1: '1', formula2: '5', ranges: [{ startRow: 7, endRow: 26, startColumn: 3, endColumn: 4 }] })
    expect(rules.filter((r) => r.type === 'list').map((r) => r.errorStyle)).toEqual([2, 1])
    expect(at(data, 'G8').f).toBe('=IF(F8="","",IFS(F8>=15,"Critical",F8>=10,"High",F8>=5,"Medium",TRUE,"Low"))')
    // Likelihood 5 in the top row, impact 5 in the last column.
    expect([at(data, 'L16').v, at(data, 'L20').v, at(data, 'M15').v, at(data, 'Q15').v]).toEqual([5, 1, 1, 5])
    expect(at(data, 'Q16').f).toBe('=LET(n,COUNTIFS($D$8:$D$27,$L16,$E$8:$E$27,Q$15,$J$8:$J$27,"<>Closed"),IF(n=0,"",n))')
    const formats = resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').risks as Array<{ rule: { value: string; style: { bg?: { rgb: string } } } }>
    // Closed rows are greyed before any rating colour applies.
    expect(formats[0].rule.value).toBe('=$J8="Closed"')
    expect(formats.filter((f) => f.rule.value?.startsWith('=$L16*M$15')).map((f) => f.rule.style.bg?.rgb)).toEqual(['#C00000', '#FFC7CE', '#FFEB9C', '#C6EFCE'])
  })

  it('keeps sample dates that follow today from forming a run the error checks would flag', () => {
    for (const id of ['issues', 'assets']) {
      const offsets = sheetsOf(build(id)).flatMap(cellsOf).map((c) => /^=TODAY\(\)-(\d+)$/.exec(c.f ?? '')?.[1]).filter(Boolean)
      expect(offsets.length, id).toBeGreaterThan(9)
      expect(new Set(offsets).size, id).toBe(offsets.length)
    }
  })

  it('takes the billable rate and the asset categories from tables on the sheet', () => {
    const billable = build('billable')
    expect((resource(billable, 'SHEET_DATA_VALIDATION_PLUGIN').billable as Validation[])[0]).toMatchObject({ formula1: '=$I$9:$I$14', errorStyle: 1 })
    expect(at(billable, 'E9').f).toBe('=IF(B9="","",XLOOKUP(B9,$I$9:$I$14,$J$9:$J$14,0))')
    expect(at(billable, 'M9').f).toBe('=IF(I9="","",SUMIFS($F$9:$F$28,$B$9:$B$28,I9,$G$9:$G$28,"<>Yes"))')
    const assets = build('assets')
    expect((resource(assets, 'SHEET_DATA_VALIDATION_PLUGIN').assets as Validation[])[0]).toMatchObject({ formula1: '=$O$8:$O$12', errorStyle: 2 })
    expect(at(assets, 'I8').f).toBe('=IF(OR(F8="",H8="",H8=0),"",SLN(F8,G8,H8))')
  })
})
