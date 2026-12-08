import { describe, expect, it } from 'vitest'
import { FormulaSyntaxError, type Node, parseFormula, parseRef, quoteSheet, tokenize, toRelativeForm } from '../../src/audit/formula/parse'

/** The tree as fully parenthesised text, so precedence and grouping can be read off. */
function shape(node: Node): string {
  switch (node.kind) {
    case 'call': return `${node.name}(${node.args.map((arg) => (arg ? shape(arg) : '')).join(',')})`
    case 'invoke': return `${shape(node.callee)}!(${node.args.map((arg) => (arg ? shape(arg) : '')).join(',')})`
    case 'unary': return `(${node.op}${shape(node.operand)})`
    case 'postfix': return `(${shape(node.operand)}${node.op})`
    case 'binary': return `(${shape(node.left)}${node.op === ' ' ? '∩' : node.op}${shape(node.right)})`
    case 'paren': return `[${shape(node.inner)}]`
    default: return node.text
  }
}

const tree = (formula: string) => shape(parseFormula(formula))

describe('formula tokens', () => {
  const kinds = (formula: string) => tokenize(formula).filter((t) => t.kind !== 'space').map((t) => `${t.kind}:${t.text}`)

  it('recognises references of every kind', () => {
    expect(kinds('=A1+$B$2+A1:B2+$A:$C+3:10')).toEqual(['ref:A1', 'op:+', 'ref:$B$2', 'op:+', 'ref:A1:B2', 'op:+', 'ref:$A:$C', 'op:+', 'ref:3:10'])
    expect(kinds("=Sheet2!A1+'My Sheet'!$B$2:$C$3+'It''s'!A1")).toEqual(['ref:Sheet2!A1', 'op:+', "ref:'My Sheet'!$B$2:$C$3", 'op:+', "ref:'It''s'!A1"])
    expect(kinds('=Sheet1!A1:Sheet1!B2')).toEqual(['ref:Sheet1!A1:Sheet1!B2'])
  })

  it('does not mistake functions and names for references', () => {
    expect(kinds('=LOG10(A1)+ATAN2(1,2)+Rate2024+DAYS360(A1,B1)')).toEqual([
      'name:LOG10', 'open:(', 'ref:A1', 'close:)', 'op:+', 'name:ATAN2', 'open:(', 'number:1', 'comma:,', 'number:2', 'close:)', 'op:+', 'name:Rate2024', 'op:+',
      'name:DAYS360', 'open:(', 'ref:A1', 'comma:,', 'ref:B1', 'close:)',
    ])
  })

  it('keeps strings, array constants, errors and structured references whole', () => {
    expect(kinds('="a,""b"")"&{1,2;"x;y",4}')).toEqual(['string:"a,""b"")"', 'op:&', 'array:{1,2;"x;y",4}'])
    expect(kinds('=IFERROR(A1,#N/A)+#DIV/0!')).toEqual(['name:IFERROR', 'open:(', 'ref:A1', 'comma:,', 'error:#N/A', 'close:)', 'op:+', 'error:#DIV/0!'])
    expect(kinds('=SUM(Sales[Amount])+[@Qty]*Sales[[#This Row],[Price]]')).toEqual([
      'name:SUM', 'open:(', 'table:Sales[Amount]', 'close:)', 'op:+', 'table:[@Qty]', 'op:*', 'table:Sales[[#This Row],[Price]]',
    ])
    expect(kinds('=SUM(D1#)')).toEqual(['name:SUM', 'open:(', 'ref:D1', 'op:#', 'close:)'])
  })

  it('reads numbers and comparison operators', () => {
    expect(kinds('=1.5e-3+.5>=2<>3')).toEqual(['number:1.5e-3', 'op:+', 'number:.5', 'op:>=', 'number:2', 'op:<>', 'number:3'])
  })

  it('records positions in the text as given', () => {
    const formula = '= A1 +  "x"'
    for (const token of tokenize(formula)) expect(formula.slice(token.start, token.end)).toBe(token.text)
    expect(tokenize('A1+1')[0]).toMatchObject({ start: 0, end: 2 })
  })
})

describe('formula tree', () => {
  it('follows Excel\'s operator precedence', () => {
    expect(tree('=1+2*3')).toBe('(1+(2*3))')
    expect(tree('=1*2+3')).toBe('((1*2)+3)')
    expect(tree('=2^3^2')).toBe('((2^3)^2)')
    expect(tree('=-2^2')).toBe('((-2)^2)')
    expect(tree('=1-2-3')).toBe('((1-2)-3)')
    expect(tree('=A1&B1=C1&D1')).toBe('((A1&B1)=(C1&D1))')
    expect(tree('=1+2>3*4')).toBe('((1+2)>(3*4))')
    expect(tree('=50%*A1')).toBe('((50%)*A1)')
    expect(tree('=-A1%')).toBe('(-(A1%))')
    expect(tree('=(1+2)*3')).toBe('([(1+2)]*3)')
  })

  it('parses calls, empty arguments and nesting', () => {
    expect(tree('=IF(A1>1,SUM(B1:B3),)')).toBe('IF((A1>1),SUM(B1:B3),)')
    expect(tree('=IF(A1,,2)')).toBe('IF(A1,,2)')
    expect(tree('=NOW()+PI()')).toBe('(NOW()+PI())')
    expect(tree('=TRUE+FALSE')).toBe('(TRUE+FALSE)')
  })

  it('parses range, intersection and spill operators', () => {
    expect(tree('=SUM(A1:INDEX(B:B,3))')).toBe('SUM((A1:INDEX(B:B,3)))')
    expect(tree('=SUM(A1:B3 B2:C4)')).toBe('SUM((A1:B3∩B2:C4))')
    expect(tree('=SUM(D1#)*2')).toBe('(SUM((D1#))*2)')
    expect(tree('=@A1:A3')).toBe('(@A1:A3)')
    // Spaces around ordinary operators are not intersections.
    expect(tree('= A1 + B1 ')).toBe('(A1+B1)')
    expect(tree('=SUM( A1 , B1 )')).toBe('SUM(A1,B1)')
  })

  it('parses LAMBDA calls on the spot, including curried ones', () => {
    expect(tree('=LAMBDA(x,x*2)(5)')).toBe('LAMBDA(x,(x*2))!(5)')
    expect(tree('=LAMBDA(a,LAMBDA(b,a+b))(1)(2)')).toBe('LAMBDA(a,LAMBDA(b,(a+b)))!(1)!(2)')
    expect(tree('=LET(f,LAMBDA(a,a*2),f(5))')).toBe('LET(f,LAMBDA(a,(a*2)),f(5))')
  })

  it('records where each node is', () => {
    const formula = '=IF(SUM(A1:A3)>5,"yes",0)'
    const root = parseFormula(formula)
    expect(formula.slice(root.start, root.end)).toBe('IF(SUM(A1:A3)>5,"yes",0)')
    if (root.kind !== 'call') throw new Error('expected a call')
    expect(formula.slice(root.args[0]!.start, root.args[0]!.end)).toBe('SUM(A1:A3)>5')
    expect(formula.slice(root.start, root.nameEnd)).toBe('IF')
  })

  it('rejects text that is not one complete expression', () => {
    for (const bad of ['=SUM(A1', '=1+', '=)', '=1 2', '=A1,B1', '=*3', '']) expect(() => parseFormula(bad), bad).toThrow(FormulaSyntaxError)
  })
})

describe('references', () => {
  it('splits a reference into its parts', () => {
    expect(parseRef('$B3')).toMatchObject({ startRow: 2, endRow: 2, startColumn: 1, endColumn: 1, absolute: { startRow: false, startColumn: true } })
    expect(parseRef("'My Sheet'!A1:C5")).toMatchObject({ sheet: 'My Sheet', startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 })
    expect(parseRef('C5:A1')).toMatchObject({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 })
    expect(parseRef('B:D')).toMatchObject({ wholeColumns: true, startColumn: 1, endColumn: 3, startRow: 0 })
    expect(parseRef('2:4')).toMatchObject({ wholeRows: true, startRow: 1, endRow: 3, startColumn: 0 })
    expect(parseRef('Sheet1!A1:Sheet1!B2')).toMatchObject({ sheet: 'Sheet1', endRow: 1, endColumn: 1 })
    expect(parseRef('Total')).toBeNull()
  })

  it('quotes sheet names only when needed', () => {
    expect(quoteSheet('Sheet1')).toBe('Sheet1')
    expect(quoteSheet('My Sheet')).toBe("'My Sheet'")
    expect(quoteSheet("It's")).toBe("'It''s'")
    expect(quoteSheet('A1')).toBe("'A1'")
  })
})

describe('relative (R1C1) form', () => {
  it('makes a filled formula read the same in every cell', () => {
    expect(toRelativeForm('=A1*B1', 0, 2)).toBe(toRelativeForm('=A5*B5', 4, 2))
    expect(toRelativeForm('=SUM(B1:B4)', 4, 1)).toBe(toRelativeForm('=SUM(C1:C4)', 4, 2))
    expect(toRelativeForm('=A1*$F$1', 0, 2)).toBe(toRelativeForm('=A2*$F$1', 1, 2))
  })

  it('tells different patterns apart', () => {
    expect(toRelativeForm('=SUM(B1:B4)', 4, 1)).not.toBe(toRelativeForm('=SUM(C1:C3)', 4, 2))
    expect(toRelativeForm('=A1*2', 0, 2)).not.toBe(toRelativeForm('=$A$2*2', 1, 2))
    expect(toRelativeForm('=A1+1', 0, 1)).not.toBe(toRelativeForm('=A2+2', 1, 1))
  })

  it('writes offsets the way Excel does', () => {
    expect(toRelativeForm('=A1+$B$2+C$3+$D4', 4, 2)).toBe('R[-4]C[-2]+R2C2+R3C+R[-1]C4')
    expect(toRelativeForm('=sum( A:A ) + 3:3', 0, 0)).toBe('SUM(C:C)+R[2]:R[2]')
    expect(toRelativeForm("='My Sheet'!B2", 1, 1)).toBe("'MY SHEET'!RC")
    expect(toRelativeForm('=IF(A1="a b","X",1)', 0, 1)).toBe('IF(RC[-1]="a b","X",1)')
  })
})
