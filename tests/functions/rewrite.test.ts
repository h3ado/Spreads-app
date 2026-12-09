import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { rewriteForEngine, rewriteLambdas, rewriteIntersections, rewriteSpillOperator } from '../../src/functions/rewrite'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

describe('spill operator rewrite (text)', () => {
  it('turns A1# into ANCHORARRAY(A1) for every kind of anchor', () => {
    expect(rewriteSpillOperator('=SUM(AE2#)')).toBe('=SUM(ANCHORARRAY(AE2))')
    expect(rewriteSpillOperator('=$A$1#')).toBe('=ANCHORARRAY($A$1)')
    expect(rewriteSpillOperator("=ROWS('My Sheet'!B2#)+COUNT(Sheet2!C3#)")).toBe("=ROWS(ANCHORARRAY('My Sheet'!B2))+COUNT(ANCHORARRAY(Sheet2!C3))")
    expect(rewriteSpillOperator('=SUM(Totals#)')).toBe('=SUM(ANCHORARRAY(Totals))')
    expect(rewriteSpillOperator('=A1# * 2 + B1#')).toBe('=ANCHORARRAY(A1) * 2 + ANCHORARRAY(B1)')
  })

  it('leaves everything else alone', () => {
    for (const formula of ['=SUM(A1:A3)', '="A1#"', '=IFERROR(A1,#N/A)', '=A1+#REF!', '=IF(A1="#",1,2)', '=#N/A', '=A1&"#"&B1', '=SUM(A1:A3)*1']) {
      expect(rewriteSpillOperator(formula), formula).toBe(formula)
    }
  })
})

describe('LAMBDA and LET rewrite (text)', () => {
  it('leaves formulas the engine already handles exactly as written', () => {
    for (const formula of [
      '=LET(x,1,y,x+1,x*y)', '=SUM(MAP(A1:A3,LAMBDA(v,v*2)))', '=LET(k,3,BYROW(A1:B2,LAMBDA(r,SUM(r)*k)))', '=A1+B1', '=LET(x,2,LET(y,3,x*y))',
      '=REDUCE(0,A1:A3,LAMBDA(a,b,a+b))', '=LET( rate , 0.2 , A1 * rate )',
    ]) expect(rewriteLambdas(formula), formula).toBe(formula)
  })

  it('replaces a call of a LET-bound LAMBDA by its body', () => {
    expect(rewriteLambdas('=LET(f,LAMBDA(a,a*2),f(5))')).toBe('=((5*2))')
    expect(rewriteLambdas('=LET(f,LAMBDA(a,b,a+b),f(1,2)+f(3,4))')).toBe('=((1+2)+(3+4))')
    // The LAMBDA stays when it is also used as a value.
    expect(rewriteLambdas('=LET(f,LAMBDA(a,a*2),SUM(MAP(A1:A3,f))+f(1))')).toBe('=LET(_xl2_f,LAMBDA(_xl1_a,_xl1_a*2),SUM(MAP(A1:A3,_xl2_f))+(1*2))')
  })

  it('binds an argument with LET when putting it in place would evaluate it twice', () => {
    expect(rewriteLambdas('=LET(sq,LAMBDA(a,a*a),sq(A1+1))')).toBe('=(LET(_xl1_a,A1+1,_xl1_a*_xl1_a))')
    // Used once: in place, in parentheses.
    expect(rewriteLambdas('=LET(f,LAMBDA(a,a*2),f(A1+1))')).toBe('=(((A1+1)*2))')
  })

  it('lets a LAMBDA called on the spot see the names of the LET around it', () => {
    expect(rewriteLambdas('=LET(x,2,LAMBDA(y,x*y)(3))')).toBe('=LET(_xl1_x,2,(_xl1_x*3))')
  })

  it('gives shadowed names their own name', () => {
    expect(rewriteLambdas('=LET(x,1,y,LET(x,10,x+1),x+y)')).toBe('=LET(_xl1_x,1,_xl3_y,LET(_xl2_x,10,_xl2_x+1),_xl1_x+_xl3_y)')
    // A parameter that shadows a LET name.
    expect(rewriteLambdas('=LET(x,5,SUM(MAP(A1:A3,LAMBDA(x,x*2)))+x)')).toBe('=LET(_xl1_x,5,SUM(MAP(A1:A3,LAMBDA(_xl2_x,_xl2_x*2)))+_xl1_x)')
  })

  it('reduces curried calls and LAMBDAs passed to LAMBDAs', () => {
    expect(rewriteLambdas('=LAMBDA(a,LAMBDA(b,a+b))(1)(2)')).toBe('=(1+2)')
    expect(rewriteLambdas('=LAMBDA(f,f(3))(LAMBDA(x,x*2))')).toBe('=((3*2))')
    expect(rewriteLambdas('=LET(add,LAMBDA(a,LAMBDA(b,a+b)),add(1)(2))')).toBe('=((1+2))')
    // LAMBDAs handed to a LAMBDA by name: every call is reduced in turn.
    expect(rewriteLambdas('=LET(compose,LAMBDA(f,g,LAMBDA(x,f(g(x)))),inc,LAMBDA(n,n+1),dbl,LAMBDA(n,n*2),compose(inc,dbl)(5))')).toBe('=(((((5*2))+1)))')
  })

  it('hands the array a LAMBDA returns to the function around it', () => {
    expect(rewriteLambdas('=SUM(LAMBDA(x,x*{1,2,3})(2))')).toBe('=SUM((2*{1,2,3}))')
  })

  it('passes omitted arguments as empty ones', () => {
    expect(rewriteLambdas('=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5)')).toBe('=LAMBDA(_xl1_x,_xl2_y,IF(ISOMITTED(_xl2_y),_xl1_x,_xl1_x+_xl2_y))(5,)')
  })

  it('does not confuse names inside text, or names that are not bound', () => {
    expect(rewriteLambdas('=LET(f,LAMBDA(a,a&"f(5)"),f("x"))')).toBe('=(("x"&"f(5)"))')
    expect(rewriteLambdas('=LET(x,1,MyNamedFn(x))')).toBe('=LET(x,1,MyNamedFn(x))')
  })

  it('gives up on a LAMBDA that would call itself for ever, and on text it cannot read', () => {
    const omega = '=LAMBDA(g,g(g))(LAMBDA(h,h(h)))'
    expect(rewriteLambdas(omega)).toBe(omega)
    expect(rewriteLambdas('=LET(f,LAMBDA(a,a*2),f(5)')).toBe('=LET(f,LAMBDA(a,a*2),f(5)')
  })

  it('combines both rewrites', () => {
    expect(rewriteForEngine('=LET(f,LAMBDA(r,SUM(r)),f(D1#))')).toBe('=((SUM((ANCHORARRAY(D1)))))')
    expect(rewriteForEngine('=A1+1')).toBe('=A1+1')
  })
})

describe('rewrites on the engine', () => {
  let engine: HeadlessEngine
  beforeAll(async () => {
    engine = createHeadlessEngine()
    await engine.set({ A1: 1, A2: 2, A3: 3, D1: '=SEQUENCE(3)', F1: '=SEQUENCE(2,2)', H1: '=A1*10', J1: 'text' })
  })
  afterAll(() => engine.dispose())

  it('calculates what Excel calculates for the LAMBDA and LET cases', async () => {
    const cases: Array<[string, number | string]> = [
      ['=LET(f,LAMBDA(a,a*2),f(5))', 10],
      ['=LET(f,LAMBDA(a,b,a+b),f(1,2)+f(3,4))', 10],
      ['=LET(x,2,LAMBDA(y,x*y)(3))', 6],
      ['=LET(x,1,y,LET(x,10,x+1),x+y)', 12],
      ['=LAMBDA(a,LAMBDA(b,a+b))(1)(2)', 3],
      ['=SUM(LAMBDA(x,x*{1,2,3})(2))', 12],
      ['=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5)', 5],
      ['=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5,2)', 7],
      ['=LET(sq,LAMBDA(a,a*a),sq(A2+1)+sq(2))', 13],
      ['=LET(k,10,f,LAMBDA(a,a*k),f(A1)+f(A2))', 30],
      ['=LET(f,LAMBDA(a,a*2),SUM(MAP(A1:A3,f))+f(1))', 14],
      ['=LET(compose,LAMBDA(f,g,LAMBDA(x,f(g(x)))),inc,LAMBDA(n,n+1),dbl,LAMBDA(n,n*2),compose(inc,dbl)(5))', 11],
      ['=LET(f,LAMBDA(r,SUM(r)),f(A1:A3))', 6],
      ['=LET(x,5,SUM(MAP(A1:A3,LAMBDA(x,x*2)))+x)', 17],
      ['=LET(f,LAMBDA(a,IF(a>1,"big","small")),f(A2)&"/"&f(A1))', 'big/small'],
    ]
    const values = await engine.evaluateAll(cases.map(([formula]) => formula))
    cases.forEach(([formula, expected], i) => expect(values[i], formula).toBe(expected))
  })

  it('reads a spill through the # operator', async () => {
    const cases: Array<[string, number | string]> = [
      ['=SUM(D1#)', 6],
      ['=ROWS(D1#)', 3],
      ['=COUNT(D1#)+1', 4],
      ['=SUM(D1#*2)', 12],
      ['=SUM(F1#)', 10],
      ['=COLUMNS(F1#)', 2],
      ['=INDEX(D1#,2)', 2],
      ['=MAX($D$1#)-MIN(Sheet1!D1#)', 2],
      // A formula that returns one value spills into its own cell; a constant has no spill.
      ['=SUM(H1#)', 10],
      ['=SUM(J1#)', '#REF!'],
      ['=SUM(K99#)', '#REF!'],
      ['=LET(f,LAMBDA(r,SUM(r)),f(D1#))', 6],
    ]
    const values = await engine.evaluateAll(cases.map(([formula]) => formula))
    cases.forEach(([formula, expected], i) => expect(values[i], formula).toBe(expected))
    expect(await engine.evaluateArray('=D1#*10')).toEqual([[10], [20], [30]])
    expect(await engine.evaluateArray('=F1#')).toEqual([[1, 2], [3, 4]])
  })

  it('follows a spill that changes size, and edits inside what it spills from', async () => {
    await engine.set({ M1: 3, N1: '=SEQUENCE(M1)', P1: '=SUM(N1#)', P2: '=ROWS(N1#)' })
    expect([engine.get('P1'), engine.get('P2')]).toEqual([6, 3])
    await engine.set({ M1: 5 })
    expect([engine.get('P1'), engine.get('P2')]).toEqual([15, 5])
    await engine.set({ M1: 2 })
    expect([engine.get('P1'), engine.get('P2')]).toEqual([3, 2])
    // The spilling formula itself is replaced.
    await engine.set({ N1: '=SEQUENCE(4)*10' })
    expect([engine.get('P1'), engine.get('P2')]).toEqual([100, 4])
  })

  it('reads a text condition in IF as Excel does', async () => {
    const cases: Array<[string, number | string]> = [
      ['=IF("",1,2)', '#VALUE!'],
      ['=IF("abc",1,2)', '#VALUE!'],
      ['=IF("TRUE",1,2)', 1],
      ['=IF("false",1,2)', 2],
      ['=IF(" True ",1,2)', 1],
      ['=IF("FALSE",1)', false as unknown as string],
      // Everything that is not text is as it was: only the branch taken is evaluated.
      ['=IF(1,"yes",1/0)', 'yes'],
      ['=IF(0,1/0,"no")', 'no'],
      ['=IF(A1>0,"pos","neg")', 'pos'],
      ['=IF(J1="text",A2,A3)', 2],
      ['=IF(1/0,1,2)', '#DIV/0!'],
      ['=IFERROR(IF("x",1,2),"caught")', 'caught'],
      ['=SUM(IF(A1:A3>1,A1:A3,0))', 5],
    ]
    const values = await engine.evaluateAll(cases.map(([formula]) => formula))
    cases.forEach(([formula, expected], i) => expect(values[i], formula).toBe(expected))
    // Through a cell: text in the cell is text, a formula returning text likewise.
    await engine.set({ AA1: 'FALSE', AA2: '=IF(AA1,1,2)', AA3: '="no"', AA4: '=IF(AA3,1,2)' })
    expect(engine.get('AA4')).toBe('#VALUE!')
  })

  it('keeps the text of the cell as the user typed it', async () => {
    await engine.set({ R1: '=LET(f,LAMBDA(a,a*2),f(5))', R2: '=SUM(D1#)' })
    const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    expect(sheet.getRange('R1').getFormula()).toBe('=LET(f,LAMBDA(a,a*2),f(5))')
    expect(sheet.getRange('R2').getFormula()).toBe('=SUM(D1#)')
    const saved = engine.snapshot().sheets.s1.cellData!
    expect(saved[0][17].f).toBe('=LET(f,LAMBDA(a,a*2),f(5))')
    expect(saved[1][17].f).toBe('=SUM(D1#)')
    expect([engine.get('R1'), engine.get('R2')]).toEqual([10, 6])
  })

  it('survives row inserts: references shift in the original text and the result follows', async () => {
    await engine.set({ T5: 4, T6: '=SEQUENCE(T5)', U5: '=SUM(T6#)', U6: '=LET(f,LAMBDA(a,a*T5),f(2))' })
    expect([engine.get('U5'), engine.get('U6')]).toEqual([10, 8])
    const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.insertRowBefore(4)
    await engine.set({})
    expect(sheet.getRange('U6').getFormula()).toBe('=SUM(T7#)')
    expect(sheet.getRange('U7').getFormula()).toBe('=LET(f,LAMBDA(a,a*T6),f(2))')
    expect([engine.get('U6'), engine.get('U7')]).toEqual([10, 8])
    await engine.set({ T6: 5 })
    expect([engine.get('U6'), engine.get('U7')]).toEqual([15, 10])
  })

  it('survives copy and fill: the copy is the original text, shifted', async () => {
    const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    await engine.set({ W1: 2, W2: 3, X1: '=LET(f,LAMBDA(a,a*W1),f(10))' })
    const formula = engine.univerAPI.getFormula()
    // What a fill-down or a paste one row lower does to the text.
    const shifted = formula.moveFormulaRefOffset(sheet.getRange('X1').getFormula(), 0, 1)
    expect(shifted).toBe('=LET(f,LAMBDA(a,a*W2),f(10))')
    await engine.set({ X2: shifted, Y1: formula.moveFormulaRefOffset('=SUM(D1#)', 1, 0) })
    expect(sheet.getRange('Y1').getFormula()).toBe('=SUM(E1#)')
    expect([engine.get('X1'), engine.get('X2')]).toEqual([20, 30])
  })
})

describe('rewriteIntersections', () => {
  it('turns two plain ranges that share no cell into #NULL!', () => {
    expect(rewriteIntersections('=SUM(C2:C4 D5:D6)')).toBe('=SUM(#NULL!)')
    expect(rewriteIntersections('=A1 B2+1')).toBe('=#NULL!+1')
    expect(rewriteIntersections("=SUM('My Sheet'!A1:A3 'my sheet'!C1:C3)")).toBe('=SUM(#NULL!)')
  })
  it('leaves overlapping ranges, other sheets, names and text alone', () => {
    for (const f of ['=SUM(C2:C4 C3:D3)', '=SUM(Sheet1!A1 Sheet2!B2)', '=SUM(Sales Q1)', '="A1 B2"', '=SUM(A1, B2)', '=SUM(A:A 1:1)']) {
      expect(rewriteIntersections(f)).toBe(f)
    }
  })
})
