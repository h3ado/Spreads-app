import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { EvalValue } from '../../src/audit/engine'
import { formatValue, Stepper } from '../../src/audit/evaluate/stepper'
import { FIXTURE } from '../parity/cases/types'
import { GROUPS } from '../parity/suite'
import { at, createRig, type Rig, UNIT } from './helpers'

let rig: Rig
const HOME = 'H20'

beforeAll(async () => {
  rig = createRig()
  await rig.set({
    A1: 1, A2: 2, A3: 3, B1: 'k2', B2: '=A1+A2', B3: '=1/0', C1: 0,
    D1: 'k1', E1: 10, D2: 'k2', E2: 20, D3: 'k3', E3: 30, D4: 'k4', E4: 40, D5: 'k5', E5: 50,
  })
  await rig.set({ A1: 7 }, 's2')
})
afterAll(() => rig?.dispose())

const evaluateIn = (cell = HOME) => (expressions: string[]) => rig.audit.evaluate({ unitId: UNIT, cell: at(cell), expressions })

/** Every display from the first to the final value. */
async function steps(formula: string): Promise<string[]> {
  const stepper = new Stepper(formula, evaluateIn())
  const shown = [stepper.displayText()]
  for (let i = 0; i < 100 && !stepper.done; i++) {
    await stepper.step()
    shown.push(stepper.displayText())
  }
  return shown
}

describe('Evaluate Formula steps', () => {
  const table: Array<[string, string[]]> = [
    ['=A1+A2*A3', ['«A1»+A2*A3', '1+«A2»*A3', '1+2*«A3»', '1+«2*3»', '«1+6»', '7']],
    ['=(A1+A2)*2', ['(«A1»+A2)*2', '(1+«A2»)*2', '(«1+2»)*2', '«(3)*2»', '6']],
    ['=SUM(A1:A3)', ['«SUM(A1:A3)»', '6']],
    // Arguments a function takes as references are not evaluated one by one.
    ['=SUM(A1,A2)+A3', ['«SUM(A1,A2)»+A3', '3+«A3»', '«3+3»', '6']],
    ['=-A1^2', ['-«A1»^2', '«-1»^2', '«-1^2»', '1']],
    ['=A1&"x"&A2', ['«A1»&"x"&A2', '«1&"x"»&A2', '"1x"&«A2»', '«"1x"&2»', '"1x2"']],
    ['=A2%', ['«A2»%', '«2%»', '0.02']],
    // Only the branch that is taken is evaluated.
    ['=IF(A1>5,1/C1,A2*10)', ['IF(«A1»>5,1/C1,A2*10)', 'IF(«1>5»,1/C1,A2*10)', 'IF(FALSE,1/C1,«A2»*10)', 'IF(FALSE,1/C1,«2*10»)', '«IF(FALSE,1/C1,20)»', '20']],
    ['=IF(A3>2,"big","small")', ['IF(«A3»>2,"big","small")', 'IF(«3>2»,"big","small")', '«IF(TRUE,"big","small")»', '"big"']],
    ['=IFERROR(A1/C1,A2+1)', ['IFERROR(«A1»/C1,A2+1)', 'IFERROR(1/«C1»,A2+1)', 'IFERROR(«1/0»,A2+1)', 'IFERROR(#DIV/0!,«A2»+1)', 'IFERROR(#DIV/0!,«2+1»)', '«IFERROR(#DIV/0!,3)»', '3']],
    ['=IFERROR(A1*2,A2/C1)', ['IFERROR(«A1»*2,A2/C1)', 'IFERROR(«1*2»,A2/C1)', '«IFERROR(2,A2/C1)»', '2']],
    ['=IFS(A1>1,"a",A2>1,"b",TRUE,"c")', ['IFS(«A1»>1,"a",A2>1,"b",TRUE,"c")', 'IFS(«1>1»,"a",A2>1,"b",TRUE,"c")', 'IFS(FALSE,"a",«A2»>1,"b",TRUE,"c")', 'IFS(FALSE,"a",«2>1»,"b",TRUE,"c")', '«IFS(FALSE,"a",TRUE,"b",TRUE,"c")»', '"b"']],
    ['=CHOOSE(A2,A1*10,A3*10,1/C1)', ['CHOOSE(«A2»,A1*10,A3*10,1/C1)', 'CHOOSE(2,A1*10,«A3»*10,1/C1)', 'CHOOSE(2,A1*10,«3*10»,1/C1)', '«CHOOSE(2,A1*10,30,1/C1)»', '30']],
    ['=SWITCH(A2,1,A1/C1,2,A3+1,"none")', ['SWITCH(«A2»,1,A1/C1,2,A3+1,"none")', 'SWITCH(2,1,A1/C1,2,«A3»+1,"none")', 'SWITCH(2,1,A1/C1,2,«3+1»,"none")', '«SWITCH(2,1,A1/C1,2,4,"none")»', '4']],
    ['=SWITCH(A3,1,"one",2,"two",A1+A2)', ['SWITCH(«A3»,1,"one",2,"two",A1+A2)', 'SWITCH(3,1,"one",2,"two",«A1»+A2)', 'SWITCH(3,1,"one",2,"two",1+«A2»)', 'SWITCH(3,1,"one",2,"two",«1+2»)', '«SWITCH(3,1,"one",2,"two",3)»', '3']],
    // Arrays are shown as array constants.
    ['=SUM(A1:A3*2)', ['SUM(«A1:A3*2»)', '«SUM({2;4;6})»', '12']],
    ['=SUM(A1:A3*{1,2})', ['SUM(«A1:A3*{1,2}»)', '«SUM({1,2;2,4;3,6})»', '18']],
    ['=B3+1', ['«B3»+1', '«#DIV/0!+1»', '#DIV/0!']],
    ["='My Data'!A1*2", ["«'My Data'!A1»*2", '«7*2»', '14']],
    // LET and LAMBDA bind names, so each call is a single step.
    ['=LET(x,A1,y,A2,x+y)*A3', ['«LET(x,A1,y,A2,x+y)»*A3', '3*«A3»', '«3*3»', '9']],
    ['=SUM(MAP(A1:A3,LAMBDA(v,v*2)))', ['SUM(«MAP(A1:A3,LAMBDA(v,v*2))»)', '«SUM({2;4;6})»', '12']],
    ['=LAMBDA(x,x*2)(A1)+1', ['«LAMBDA(x,x*2)(A1)»+1', '«2+1»', '3']],
    ['=ROW(A3)+COLUMN(A3)', ['«ROW(A3)»+COLUMN(A3)', '3+«COLUMN(A3)»', '«3+1»', '4']],
    ['= A1 + 1 ', [' «A1» + 1 ', ' «1 + 1» ', '2']],
    ['=5', ['«5»', '5']],
    ['=TRUE', ['«TRUE»', 'TRUE']],
  ]
  for (const [formula, expected] of table) {
    it(formula, async () => {
      expect(await steps(formula)).toEqual(expected)
    })
  }

  it('steps through the worked example with a lookup in the taken branch', async () => {
    expect(await steps('=IF(SUM(A1:A3)>5,VLOOKUP(B1,D1:E5,2,FALSE)*1.2,0)')).toEqual([
      'IF(«SUM(A1:A3)»>5,VLOOKUP(B1,D1:E5,2,FALSE)*1.2,0)',
      'IF(«6>5»,VLOOKUP(B1,D1:E5,2,FALSE)*1.2,0)',
      'IF(TRUE,VLOOKUP(«B1»,D1:E5,2,FALSE)*1.2,0)',
      'IF(TRUE,«VLOOKUP("k2",D1:E5,2,FALSE)»*1.2,0)',
      'IF(TRUE,«20*1.2»,0)',
      '«IF(TRUE,24,0)»',
      '24',
    ])
  })

  it('offers Step In on a single-cell reference and nothing else', async () => {
    const stepper = new Stepper('=B2*SUM(A1:A3)', evaluateIn())
    expect(stepper.pendingReference()).toEqual({ sheet: undefined, row: 1, column: 1 })
    await stepper.step()
    expect(stepper.pendingReference()).toBeNull()
    const other = new Stepper("='My Data'!A1+1", evaluateIn())
    expect(other.pendingReference()).toEqual({ sheet: 'My Data', row: 0, column: 0 })
  })

  it('evaluates in the context of the cell: relative functions see its position', async () => {
    const here = new Stepper('=ROW()*10', evaluateIn('C7'))
    expect(await here.finish()).toEqual({ type: 'number', value: 70 })
  })

  it('falls back to one step for text it cannot parse', async () => {
    const stepper = new Stepper('=SUM(A1:A3', evaluateIn())
    expect(stepper.displayText()).toBe('«SUM(A1:A3»')
    await stepper.step()
    expect(stepper.done).toBe(true)
  })

  it('shortens long arrays to twenty items and a count', () => {
    const items = Array.from({ length: 21 }, (_, i) => ({ type: 'number' as const, value: i + 1 }))
    expect(formatValue({ type: 'array', rows: 100, columns: 1, items })).toBe('{1;2;3;4;5;6;7;8;9;10;11;12;13;14;15;16;17;18;19;20,…} (100 items)')
    expect(formatValue({ type: 'array', rows: 2, columns: 2, items: items.slice(0, 4) })).toBe('{1,2;3,4}')
    expect(formatValue({ type: 'string', value: 'say "hi"' })).toBe('"say ""hi"""')
    expect(formatValue({ type: 'empty', value: null })).toBe('0')
  })
})

describe('Evaluate Formula ends on the value the cell shows', () => {
  // Volatile results differ between two evaluations by design.
  const VOLATILE = /\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY)\(/i
  // Formulas that spill are left out: stacked in one column they would block each other (#SPILL!).
  const cases = Object.values(GROUPS).flat().filter((parityCase) => !VOLATILE.test(parityCase.formula) && !Array.isArray(parityCase.expected))
  let fixture: Rig
  let cellValues: Map<string, unknown>
  let stepped: Map<string, { final: EvalValue; steps: number }>

  beforeAll(async () => {
    fixture = createRig({ id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 4000, columnCount: 60 } } })
    await fixture.engine.set(FIXTURE)
    // Each formula in its own cell of column BA, then stepped through in that same cell's context.
    const formulas = cases.map((parityCase) => parityCase.formula)
    const sheet = fixture.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    const first = 2000
    sheet.getRange(first, 52, formulas.length, 1).setValues(formulas.map((formula) => [formula]))
    await fixture.engine.set({})
    cellValues = new Map(formulas.map((formula, i) => [formula, fixture.engine.get(`BA${first + i + 1}`)]))
    stepped = new Map()
    for (const [i, formula] of formulas.entries()) {
      const cell = { sheetId: 's1', row: first + i, column: 52 }
      const stepper = new Stepper(formula, (expressions) => fixture.audit.evaluate({ unitId: UNIT, cell, expressions }))
      let count = 0
      while (!stepper.done && count < 500) {
        await stepper.step()
        count++
      }
      stepped.set(formula, { final: stepper.result!, steps: count })
    }
  }, 120_000)
  afterAll(() => fixture?.dispose())

  it('covers at least 100 formulas', () => {
    expect(cases.length).toBeGreaterThanOrEqual(100)
  })

  it('matches the cell for every parity formula', () => {
    const wrong: string[] = []
    let multiStep = 0
    for (const { formula } of cases) {
      const { final, steps: count } = stepped.get(formula)!
      if (count > 1) multiStep++
      const cell = cellValues.get(formula)
      // A formula that spills shows its first value in the cell.
      const top = final.type === 'array' ? final.items[0] : final
      const value = top.type === 'lambda' ? '#CALC!' : top.type === 'empty' ? null : top.value
      const same = typeof value === 'number' && typeof cell === 'number'
        ? Math.abs(value - cell) <= 1e-9 * Math.max(1, Math.abs(cell))
        : value === cell || (value === null && (cell === 0 || cell === '')) || (cell === null && (value === 0 || value === ''))
      if (!same) wrong.push(`${formula}: stepped to ${JSON.stringify(value)}, cell shows ${JSON.stringify(cell)}`)
    }
    expect(wrong).toEqual([])
    // Most parity formulas are one call on constants (a single step); the property needs
    // well over a hundred that really went through several.
    expect(multiStep).toBeGreaterThanOrEqual(150)
  })
})
