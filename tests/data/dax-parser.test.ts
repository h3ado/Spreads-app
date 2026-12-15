import { describe, expect, it } from 'vitest'
import { columnRef, DaxError, type Node, parse, parseDefinition, tableRef, tokenize } from '../../src/data/model/dax/parser'

/** The tree as compact text: (op a b), f(args), T[C], 'name'. */
function show(node: Node): string {
  switch (node.k) {
    case 'num': return String(node.v)
    case 'str': return JSON.stringify(node.v)
    case 'bool': return node.v ? 'TRUE' : 'FALSE'
    case 'col': return node.table ? `${node.table}[${node.name}]` : `[${node.name}]`
    case 'name': return node.quoted ? `'${node.name}'` : node.name
    case 'call': return `${node.name}(${node.args.map(show).join(', ')})`
    case 'bin': return `(${node.op} ${show(node.l)} ${show(node.r)})`
    case 'neg': return `(- ${show(node.e)})`
    case 'not': return `(NOT ${show(node.e)})`
  }
}

const tree = (text: string) => show(parse(text))
const error = (text: string): DaxError => {
  try {
    parse(text)
  } catch (e) {
    if (e instanceof DaxError) return e
    throw e
  }
  throw new Error(`"${text}" parsed`)
}

describe('DAX parser: precedence', () => {
  it('arithmetic, power and sign', () => {
    expect(tree('1 + 2 * 3')).toBe('(+ 1 (* 2 3))')
    expect(tree('(1 + 2) * 3')).toBe('(* (+ 1 2) 3)')
    expect(tree('2 ^ 3 ^ 2')).toBe('(^ (^ 2 3) 2)')
    expect(tree('-2 ^ 2')).toBe('(- (^ 2 2))')
    expect(tree('2 ^ -1')).toBe('(^ 2 (- 1))')
    expect(tree('10 - 4 - 3')).toBe('(- (- 10 4) 3)')
    expect(tree('8 / 2 * 4')).toBe('(* (/ 8 2) 4)')
  })

  it('concatenation, comparison, NOT, && and ||', () => {
    expect(tree('1 + 2 & "x"')).toBe('(& (+ 1 2) "x")')
    expect(tree('[A] & "b" = "ab"')).toBe('(= (& [A] "b") "ab")')
    expect(tree('a = 1 || b = 2 && c = 3')).toBe('(|| (= a 1) (&& (= b 2) (= c 3)))')
    expect(tree('NOT [A] > 1 && TRUE')).toBe('(&& (NOT (> [A] 1)) TRUE)')
    expect(tree('NOT(1 = 2)')).toBe('(NOT (= 1 2))')
    expect(tree('1 <> 2')).toBe('(<> 1 2)')
    expect(tree('1 == 2')).toBe('(== 1 2)')
    expect(tree('[x] >= 1')).toBe('(>= [x] 1)')
  })

  it('functions, columns, tables, numbers', () => {
    expect(tree('SUM(Sales[Amount])')).toBe('SUM(Sales[Amount])')
    expect(tree("TOTALYTD([Total Sales], 'Date'[Date])")).toBe('TOTALYTD([Total Sales], Date[Date])')
    expect(tree("COUNTROWS('Sales Data')")).toBe("COUNTROWS('Sales Data')")
    expect(tree('calculate([m], all(Region))')).toBe('CALCULATE([m], ALL(Region))')
    expect(tree('DATEADD(D[Date], -1, MONTH)')).toBe('DATEADD(D[Date], (- 1), MONTH)')
    expect(tree('BLANK()')).toBe('BLANK()')
    expect(tree('TRUE()')).toBe('TRUE')
    expect(tree('1.5e3 + .5')).toBe('(+ 1500 0.5)')
    expect(tree('STDEV.S(T[C])')).toBe('STDEV.S(T[C])')
  })
})

describe('DAX parser: quoting', () => {
  it('doubled quotes and brackets', () => {
    expect(tree('"say ""hi"""')).toBe(JSON.stringify('say "hi"'))
    expect(tree("'O''Brien Sales'[Amount]")).toBe("O'Brien Sales[Amount]")
    expect(tree('T[Price [USD]]]')).toBe('T[Price [USD]]')
    expect(tree('[Growth %]')).toBe('[Growth %]')
    expect(tableRef('Date')).toBe('Date')
    expect(tableRef('Sales Data')).toBe("'Sales Data'")
    expect(tableRef("O'Brien")).toBe("'O''Brien'")
    expect(columnRef('T', 'a]b')).toBe('T[a]]b]')
  })

  it('comments are skipped', () => {
    expect(tree('SUM(T[A]) // total\n + 1 -- and one\n /* block */ * 2')).toBe('(+ SUM(T[A]) (* 1 2))')
  })

  it('definitions: Name := expression', () => {
    expect(parseDefinition('Total Sales := SUM(Sales[Amount])')).toEqual({ name: 'Total Sales', expression: ' SUM(Sales[Amount])', offset: 14 })
    expect(parseDefinition('Growth % := 1').name).toBe('Growth %')
    expect(parseDefinition('[Sales LY] := 1').name).toBe('Sales LY')
    expect(parseDefinition('SUM(Sales[Amount])').name).toBeNull()
    expect(parseDefinition('IF([a] = 1, 2)').name).toBeNull()
    expect(() => parseDefinition(':= 1')).toThrow(DaxError)
  })

  it('tokens carry positions for highlighting', () => {
    const tokens = tokenize("SUM('Date'[Day]) + 1")
    expect(tokens.filter((t) => t.kind !== 'space').map((t) => [t.kind, t.at, t.end])).toEqual([
      ['word', 0, 3], ['op', 3, 4], ['table', 4, 10], ['col', 10, 15], ['op', 15, 16], ['op', 17, 18], ['num', 19, 20], ['end', 20, 20],
    ])
  })
})

describe('DAX parser: errors with positions', () => {
  it('unclosed things', () => {
    expect(error('SUM(T[A]').message).toMatch(/ends too early/)
    expect(error('"abc').message).toMatch(/text is not closed/)
    expect(error('"abc').at).toBe(0)
    expect(error('SUM(T[A)').message).toMatch(/column or measure name is not closed/)
    expect(error("'Sales[A]").message).toMatch(/table name is not closed/)
    expect(error('1 /* x').message).toMatch(/comment is not closed/)
  })

  it('unexpected tokens point at themselves', () => {
    const e = error('SUM(T[A]) SUM(T[B])')
    expect(e.message).toMatch(/Unexpected SUM: expected an operator/)
    expect([e.at, e.end]).toEqual([10, 13])
    expect(error('1 + * 2').at).toBe(4)
    expect(error('1 # 2').message).toMatch(/"#" cannot be used here/)
    expect(error('1 # 2').at).toBe(2)
    expect(error('').message).toMatch(/empty/)
    expect(error('[]').message).toMatch(/cannot be empty/)
    expect(error('VAR x = 1 RETURN x').message).toMatch(/VAR is not supported/)
    expect(error('{1, 2}').message).toMatch(/Table constructors/)
    expect(error('TRUE(1)').message).toMatch(/takes no arguments/)
    expect(error('1 := 2').message).toMatch(/":=" can only follow/)
  })

  it('injection attempts are only text: they parse as values or fail', () => {
    // A quote inside a string is part of the string; SQL never sees it as syntax (values are bound).
    expect(tree('"x\'); DROP TABLE t; --"')).toBe(JSON.stringify("x'); DROP TABLE t; --"))
    // A semicolon outside a string is a parse error, not a statement separator.
    expect(error('SUM(T[A]); DROP TABLE t').message).toMatch(/Unexpected ;/)
    // A name in brackets may contain anything; it only ever selects a column of the model.
    expect(tree('T["; DROP TABLE t; --]')).toBe('T["; DROP TABLE t; --]')
  })
})
