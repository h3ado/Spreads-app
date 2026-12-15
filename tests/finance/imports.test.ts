import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, join, sql } from '../../src/data/db/sql'
import { amountTextSql, type CategoryRule, categoriseSql, categoriseValue, orderedRules, parseAmountText, rulesFromRows, safeRegex, signedAmount } from '../../src/query/bank-steps'
import { compileQuery, tableRows } from '../../src/query/compile'
import { readQuery, type Query } from '../../src/query/model'
import { inferDateOrder } from '../../src/finance/imports/dates'
import { findDuplicates, type TxRow } from '../../src/finance/imports/duplicates'
import { proposeRules } from '../../src/finance/imports/learn'
import { decodeText, OFX_MAX_TRANSACTIONS, parseOfx } from '../../src/finance/imports/ofx'
import { readBankFile, sniffDelimiter } from '../../src/finance/imports/parse'
import { choicesProblem, defaultChoices, importSteps, rawRows } from '../../src/finance/imports/plan'
import type { PresetId } from '../../src/finance/imports/presets'
import { itemKeys, itemsFromRows, type ReconItem, reconcile } from '../../src/finance/imports/reconcile'
import { readBankItem } from '../../src/finance/imports/store'
import { openTestDb, type TestDb } from '../data/helpers'
import { describeTable } from '../query/helpers'
import * as F from './bank-fixtures'

let db: TestDb
let seq = 0
beforeAll(async () => {
  db = await openTestDb()
})
afterAll(() => db.close())

/** A VARCHAR table from rows (row 0 = names), like the import's raw data table. */
function textTable(rows: string[][]): string {
  const name = `bank_${++seq}`
  db.run(sql`CREATE TABLE ${ident(name)} (${join(rows[0].map((c) => sql`${ident(c)} VARCHAR`))})`)
  for (const row of rows.slice(1)) db.run(sql`INSERT INTO ${ident(name)} VALUES (${join(row.map((v) => (v === '' ? sql`NULL` : sql`${v}`)))})`)
  return name
}

function runQuery(table: string, query: Query, rules: CategoryRule[] | null = []): { columns: string[]; rows: unknown[][] } {
  const compiled = compileQuery(query, {
    source: () => ({ rows: tableRows(ident(table)), columns: describeTable(db, table) }),
    query: () => null,
    categoryRules: () => rules ?? 'There is no rules table.',
  })
  if (compiled.error) throw new Error(compiled.error)
  const result = db.run(compiled.select(query.steps.length - 1)!)
  return {
    columns: result.columns.map((c) => c.name),
    rows: result.rows.map((r) => r.map((v, i) => (v !== null && result.columns[i].kind === 'date' ? new Date(v as number).toISOString().slice(0, 10) : v))),
  }
}

/** Detects, plans and runs a whole import on DuckDB. */
function importFile(text: string, rules: CategoryRule[] = [], forced?: PresetId, patch: Partial<ReturnType<typeof defaultChoices>['choices']> = {}) {
  const read = readBankFile(text, forced)
  if (typeof read === 'string') throw new Error(read)
  const { choices, dates } = defaultChoices(read.detection)
  Object.assign(choices, patch)
  expect(choicesProblem(choices)).toBeNull()
  const table = textTable(rawRows(read.detection))
  const steps = importSteps(read.detection.headers, choices)
  const query = readQuery(JSON.parse(JSON.stringify({ id: 'q1', name: 'Bank', source: { kind: 'data-table', tableId: table }, steps, destination: { kind: 'none' } })))!
  expect(query.steps).toHaveLength(steps.length)
  const out = runQuery(table, query, rules)
  const col = (name: string) => out.columns.indexOf(name)
  return { read, choices, dates, steps, out, col, values: (name: string) => out.rows.map((r) => r[col(name)]) }
}

describe('bank import: header detection', () => {
  const cases: Array<[string, string, PresetId]> = [
    ['Chase checking', F.CHASE_CHECKING, 'chase-checking'],
    ['Chase card', F.CHASE_CARD, 'chase-card'],
    ['Bank of America checking', F.BOA_CHECKING, 'boa-checking'],
    ['Bank of America card', F.BOA_CARD, 'boa-card'],
    ['Wells Fargo', F.WELLS_FARGO, 'wells-fargo'],
    ['Barclays', F.BARCLAYS, 'barclays'],
    ['HSBC UK', F.HSBC_UK, 'hsbc-uk'],
    ['Lloyds', F.LLOYDS, 'lloyds'],
    ['Monzo', F.MONZO, 'monzo'],
    ['Starling', F.STARLING, 'starling'],
    ['Revolut', F.REVOLUT, 'revolut'],
    ['Wise', F.WISE, 'wise'],
    ['QuickBooks Transaction Detail', F.QBO_TRANSACTION_DETAIL, 'qbo-transaction-detail'],
    ['QuickBooks General Ledger', F.QBO_GENERAL_LEDGER, 'qbo-general-ledger'],
    ['Xero Account Transactions', F.XERO_ACCOUNT_TRANSACTIONS, 'xero-account-transactions'],
    ['Xero General Ledger', F.XERO_GENERAL_LEDGER, 'xero-general-ledger'],
    ['generic debit/credit', F.GENERIC_DEBIT_CREDIT, 'generic'],
    ['OFX SGML', F.OFX_SGML, 'ofx'],
    ['OFX XML', F.OFX_XML, 'ofx'],
  ]
  for (const [label, text, preset] of cases) {
    it(`${label} → ${preset}`, () => {
      const read = readBankFile(text)
      if (typeof read === 'string') throw new Error(read)
      expect(read.detection.preset).toBe(preset)
      expect(read.detection.columns.date).toBeDefined()
      expect(read.detection.columns.amount ?? read.detection.columns.moneyIn).toBeDefined()
      expect(read.detection.problems).toEqual([])
    })
  }

  it('skips report title lines above the header', () => {
    const read = readBankFile(F.QBO_TRANSACTION_DETAIL)
    if (typeof read === 'string') throw new Error(read)
    expect(read.detection.skipped).toBe(4)
    expect(read.detection.headers[0]).toBe('column_1')
  })

  it('sniffs semicolons and tabs', () => {
    expect(sniffDelimiter('Date;Description;Amount\n01/02/2024;A;1,50\n')).toBe(';')
    expect(sniffDelimiter('Date\tAmount\n2024-01-01\t1\n')).toBe('\t')
    expect(sniffDelimiter(F.QBO_TRANSACTION_DETAIL)).toBe(',')
  })

  it('a forced preset overrides detection', () => {
    const read = readBankFile(F.CHASE_CARD, 'generic')
    if (typeof read === 'string') throw new Error(read)
    expect(read.detection.preset).toBe('generic')
  })

  it('reports files it cannot read', () => {
    const read = readBankFile('just,some\nwords,here\n')
    if (typeof read === 'string') throw new Error(read)
    expect(read.detection.problems.length).toBeGreaterThan(0)
    expect(readBankFile('\n\n')).toMatch(/empty/)
  })
})

describe('bank import: date order', () => {
  it('a first number above 12 is the day', () => {
    expect(inferDateOrder(['03/01/2024', '15/01/2024']).order).toBe('dmy')
  })
  it('a second number above 12 is the day (month first)', () => {
    expect(inferDateOrder(['01/03/2024', '01/15/2024']).order).toBe('mdy')
  })
  it('year first and month names', () => {
    expect(inferDateOrder(['2024-01-05', '2024-02-01']).order).toBe('ymd')
    expect(inferDateOrder(['20240105']).order).toBe('ymd')
    expect(inferDateOrder(['02 Jan 2024', '09 Jan 2024']).order).toBe('dmy')
    expect(inferDateOrder(['Jan 2, 2024']).order).toBe('mdy')
  })
  it('all numbers ≤ 12: row order decides when only one reading is sorted', () => {
    // Day first: 1 Feb, 3 Feb, 5 Feb, 1 Mar, 4 Mar (sorted); month first: 2 Jan, 2 Mar, 2 May, 3 Jan, 3 Apr (not).
    const guess = inferDateOrder(['01/02/2024', '03/02/2024', '05/02/2024', '01/03/2024', '04/03/2024'])
    expect(guess).toMatchObject({ order: 'dmy', ambiguous: false })
  })
  it('undecidable: asks, offering the hint', () => {
    const guess = inferDateOrder(['01/02/2024', '02/02/2024'], 'mdy')
    expect(guess.ambiguous).toBe(true)
    expect(guess.order).toBe('mdy')
    expect(inferDateOrder(['01/02/2024']).order).toBeNull()
  })
  it('contradicting values are ambiguous', () => {
    expect(inferDateOrder(['13/01/2024', '01/13/2024']).ambiguous).toBe(true)
  })
  it('a bank preset settles undecidable values; the generic preset asks', () => {
    const generic = readBankFile('Date,Description,Amount\n01/02/2024,A,1\n02/02/2024,B,2\n')
    const chase = readBankFile('Transaction Date,Post Date,Description,Category,Type,Amount,Memo\n01/02/2024,01/02/2024,A,,Sale,-1,\n')
    if (typeof generic === 'string' || typeof chase === 'string') throw new Error('read')
    expect(defaultChoices(generic.detection).dates.ambiguous).toBe(true)
    expect(defaultChoices(chase.detection).dates).toMatchObject({ ambiguous: false, order: 'mdy' })
  })
})

describe('bank import: amounts', () => {
  const cases: Array<[string, '.' | ',', number | null]> = [
    ['1,234.56', '.', 1234.56], ['-12.00', '.', -12], ['(12.00)', '.', -12], ['($1,000.50)', '.', -1000.5], ['12.00-', '.', -12],
    ['12.00 DR', '.', -12], ['12.00CR', '.', 12], ['GBP 3.50', '.', 3.5], ['3.50 USD', '.', 3.5], ['£-4.25', '.', -4.25], ['-£4.25', '.', -4.25],
    ['€ 1.234,56', ',', 1234.56], ['1.234,56', ',', 1234.56], ['-1 234,5', ',', -1234.5], ["1'234.50", '.', 1234.5], ['+7', '.', 7], ['.5', '.', 0.5],
    ['', '.', null], ['abc', '.', null], ['-', '.', null], ['1.2.3', '.', null], ['12 34x', '.', null], ['(5', '.', null], ['1\u00A0000,00', ',', 1000],
  ]
  it('JavaScript reading', () => {
    for (const [text, decimal, expected] of cases) expect([text, parseAmountText(text, decimal)]).toEqual([text, expected])
  })
  it('SQL gives the same as JavaScript on DuckDB', () => {
    const table = textTable([['t'], ...cases.map(([t]) => [t])])
    for (const decimal of ['.', ','] as const) {
      const result = db.run(sql`SELECT ${amountTextSql(ident('t'), decimal)} FROM ${ident(table)} ORDER BY rowid`)
      const sqlValues = result.rows.map((r) => r[0])
      const jsValues = cases.map(([t]) => parseAmountText(t || null, decimal))
      expect(sqlValues).toEqual(jsValues)
    }
  })
  it('money in − money out, and flipping', () => {
    expect(signedAmount(null, 100, null, 'inOut', false)).toBe(100)
    expect(signedAmount(null, null, 25, 'inOut', false)).toBe(-25)
    expect(signedAmount(null, null, -25, 'inOut', false)).toBe(-25)
    expect(signedAmount(null, null, null, 'inOut', false)).toBeNull()
    expect(signedAmount(10, null, null, 'single', true)).toBe(-10)
  })
})

describe('bank import: whole files on DuckDB', () => {
  it('generic CSV: signed amounts, dates day first, year/month, balance', () => {
    const r = importFile(F.GENERIC_DEBIT_CREDIT)
    expect(r.out.columns).toEqual(['Date', 'Description', 'Amount', 'Balance', 'Year', 'Month', 'Category'])
    expect(r.values('Amount')).toEqual([-4.5, 100])
    expect(r.values('Date')).toEqual(['2024-01-02', '2024-01-03'])
    expect(r.values('Year')).toEqual([2024, 2024])
  })
  it('Chase checking, month first', () => {
    const r = importFile(F.CHASE_CHECKING)
    expect(r.values('Date')).toEqual(['2024-01-16', '2024-01-15', '2024-01-02'])
    expect(r.values('Amount')).toEqual([-54.21, 2000, -100])
    expect(r.values('Reference')).toEqual([null, null, '1001'])
  })
  it('Lloyds debit/credit columns become one signed amount', () => {
    const r = importFile(F.LLOYDS)
    expect(r.values('Amount')).toEqual([-3.5, 2000, -120])
    expect(r.values('Date')).toEqual(['2024-01-02', '2024-01-05', '2024-01-20'])
  })
  it('QuickBooks: titles, headings and totals are dropped; parentheses are negative', () => {
    const r = importFile(F.QBO_TRANSACTION_DETAIL)
    expect(r.values('Amount')).toEqual([-45, 1200, -900])
    expect(r.values('Description')).toEqual(['Printer paper', 'Invoice 1001 payment', 'January rent'])
  })
  it('Xero: a debit is money in for a bank account', () => {
    const r = importFile(F.XERO_ACCOUNT_TRANSACTIONS)
    expect(r.values('Date')).toEqual(['2024-01-02', '2024-01-09'])
    expect(r.values('Amount')).toEqual([-25, 1000])
  })
  it('Revolut date-times and Wise day-month-year with dashes', () => {
    expect(importFile(F.REVOLUT).values('Date')).toEqual(['2024-01-05', '2024-01-02'])
    expect(importFile(F.WISE).values('Date')).toEqual(['2024-01-15', '2024-01-20'])
  })
  it('headerless Wells Fargo and HSBC', () => {
    expect(importFile(F.WELLS_FARGO).values('Amount')).toEqual([-12.5, 1200, -80])
    expect(importFile(F.HSBC_UK).values('Amount')).toEqual([-32.4, 2100, -7.8])
  })
  it('OFX: dates, amounts, ids, entities decoded', () => {
    const r = importFile(F.OFX_SGML)
    expect(r.values('Date')).toEqual(['2024-01-05', '2024-01-10', '2024-01-15'])
    expect(r.values('Amount')).toEqual([-42.17, 1500, -200])
    expect(r.values('Description')[0]).toBe('GROCERY MART & DELI')
    expect(r.values('FITID')).toEqual(['2024010501', '2024011002', '2024011503'])
    expect(r.values('Account')).toEqual(['EXAMPLE-1234', 'EXAMPLE-1234', 'EXAMPLE-1234'])
  })
  it('de-duplicates exact repeats (date, amount, description, balance)', () => {
    const text = 'Date,Description,Amount,Balance\n03/01/2024,TESCO,-1,10\n03/01/2024,TESCO,-1,10\n03/01/2024,TESCO,-1,9\n15/01/2024,X,2,11\n'
    expect(importFile(text).out.rows).toHaveLength(3)
    expect(importFile(text, [], undefined, { dedupe: false }).out.rows).toHaveLength(4)
  })
  it('categories from rules; uncategorised stay blank', () => {
    const rules: CategoryRule[] = [{ match: 'contains', pattern: 'bakery', category: 'Food' }, { match: 'startsWith', pattern: 'transfer', category: 'Transfers' }]
    expect(importFile(F.GENERIC_DEBIT_CREDIT, rules).values('Category')).toEqual(['Food', 'Transfers'])
  })
  it('a missing rules table is a step error', () => {
    const read = readBankFile(F.GENERIC_DEBIT_CREDIT)
    if (typeof read === 'string') throw new Error(read)
    const table = textTable(rawRows(read.detection))
    const steps = importSteps(read.detection.headers, defaultChoices(read.detection).choices)
    const compiled = compileQuery({ id: 'q', name: 'q', source: { kind: 'data-table', tableId: table }, steps, destination: { kind: 'none' } }, {
      source: () => ({ rows: tableRows(ident(table)), columns: describeTable(db, table) }), query: () => null,
    })
    expect(compiled.error).toMatch(/rules table/)
  })
})

describe('bank import: OFX hostile input', () => {
  it('treats entities and declarations as text, never expanding them', () => {
    const text = `OFXHEADER:100\n<!DOCTYPE OFX [<!ENTITY boom "&boom;&boom;&boom;">]>\n<OFX><BANKTRANLIST><STMTTRN><TRNTYPE>DEBIT<DTPOSTED>20240101<TRNAMT>-1<FITID>a<NAME>&boom; &lt;b&gt; &#x41; &#0; &#xD800;</STMTTRN></BANKTRANLIST></OFX>`
    const ofx = parseOfx(text)
    if (typeof ofx === 'string') throw new Error(ofx)
    expect(ofx.transactions[0].name).toBe('&boom; <b> A')
    expect(decodeText('a\u0000b\u202Ec')).toBe('a b c')
  })
  it('nested and unclosed transactions do not recurse', () => {
    const deep = `<OFX>${'<STMTTRN><TRNAMT>1<DTPOSTED>20240101'.repeat(5000)}</OFX>`
    const ofx = parseOfx(deep)
    if (typeof ofx === 'string') throw new Error(ofx)
    expect(ofx.transactions).toHaveLength(5000)
    const nested = `<OFX>${'<A>'.repeat(100_000)}<STMTTRN><TRNAMT>2<DTPOSTED>20240102</STMTTRN>${'</A>'.repeat(100_000)}</OFX>`
    const parsed = parseOfx(nested)
    if (typeof parsed === 'string') throw new Error(parsed)
    expect(parsed.transactions.map((t) => t.amount)).toEqual(['2'])
  })
  it('caps values, transactions and size', () => {
    const long = parseOfx(`<OFX><STMTTRN><NAME>${'x'.repeat(100_000)}<TRNAMT>1</STMTTRN></OFX>`)
    if (typeof long === 'string') throw new Error(long)
    expect(long.transactions[0].name.length).toBeLessThanOrEqual(1000)
    const many = parseOfx(`<OFX>${'<STMTTRN><TRNAMT>1</STMTTRN>'.repeat(OFX_MAX_TRANSACTIONS + 5)}</OFX>`)
    if (typeof many === 'string') throw new Error(many)
    expect(many.transactions).toHaveLength(OFX_MAX_TRANSACTIONS)
    expect(many.warnings.join(' ')).toMatch(/first/)
    expect(parseOfx('<OFX>' + ' '.repeat(26 * 1024 * 1024))).toMatch(/larger/)
    expect(parseOfx('hello')).toMatch(/not an OFX/)
  })
  it('a long run of "<" is read in linear time', () => {
    const started = Date.now()
    parseOfx(`<OFX>${'<'.repeat(2_000_000)}>`)
    expect(Date.now() - started).toBeLessThan(2000)
  })
  it('bad dates are blank, not guessed', () => {
    const ofx = parseOfx('<OFX><STMTTRN><DTPOSTED>20241399<TRNAMT>1</STMTTRN><STMTTRN><DTPOSTED>20230229<TRNAMT>1</STMTTRN></OFX>')
    if (typeof ofx === 'string') throw new Error(ofx)
    expect(ofx.transactions.map((t) => t.date)).toEqual(['', ''])
  })
  it('reads account and ledger balance (XML)', () => {
    const ofx = parseOfx(F.OFX_XML)
    if (typeof ofx === 'string') throw new Error(ofx)
    expect(ofx.format).toBe('xml')
    expect(ofx.account.accountId).toBe('XXXX-9876')
    expect(ofx.ledgerBalance).toEqual({ amount: '-80.01', date: '2024-01-31' })
    expect(ofx.transactions[0]).toMatchObject({ name: 'Streaming Service', memo: 'Monthly <plan>', date: '2024-01-12' })
  })
})

describe('categorise step: rules, safe regex, SQL vs JS parity', () => {
  const rules: CategoryRule[] = [
    { match: 'contains', pattern: 'tesco', category: 'Groceries' },
    { match: 'startsWith', pattern: 'costa', category: 'Coffee', priority: 5 },
    { match: 'equals', pattern: 'netflix.com', category: 'Subscriptions' },
    { match: 'regex', pattern: '^shell|bp\\s+\\d+', category: 'Fuel' },
    { match: 'contains', pattern: '', min: 1000, category: 'Income' },
    { match: 'contains', pattern: 'amazon', max: 0, category: 'Shopping' },
    { match: 'contains', pattern: 'amazon', min: 0, category: 'Refunds' },
    { match: 'regex', pattern: 'caf[eé]', category: 'Cafes' },
    { match: 'regex', pattern: '(a+)+', category: 'Never' },
  ]
  const rows: Array<[string | null, number | null]> = [
    ['TESCO STORES 3297', -23.45], ['  Costa Coffee', -3.2], ['NETFLIX.COM ', -9.99], ['Shell Petrol', -55], ['BP 123 FUEL', -30], ['ACME SALARY', 2500],
    ['AMAZON MKTPL', -10], ['AMAZON REFUND', 10], ['Corner Café', -2], [null, 5], ['unknown', null], ['costa tesco', -1], ['tesco', null],
  ]
  it('the safe subset refuses nested quantifiers and unknown escapes', () => {
    expect(safeRegex('(a+)+')).toMatch(/group cannot be repeated/)
    expect(safeRegex('a**')).toMatch(/must follow/)
    expect(safeRegex('\\p{L}')).toMatch(/not supported/)
    expect(safeRegex('(?=x)')).toMatch(/Special groups/)
    expect(safeRegex('((a))')).toMatch(/inside groups/)
    expect(safeRegex('a{500}')).toMatch(/limited/)
    expect(safeRegex('x+?')).toMatch(/Lazy/)
    expect(typeof safeRegex('^(tesco|asda) [a-z]{2,5}\\.?$')).toBe('object')
  })
  it('JavaScript', () => {
    const ordered = orderedRules(rules)
    expect(ordered.map((r) => r.category)).toEqual(['Coffee', 'Groceries', 'Subscriptions', 'Fuel', 'Income', 'Shopping', 'Refunds', 'Cafes'])
    expect(rows.map(([t, a]) => categoriseValue(ordered, t, a))).toEqual(['Groceries', 'Coffee', 'Subscriptions', 'Fuel', 'Fuel', 'Income', 'Shopping', 'Refunds', 'Cafes', null, null, 'Coffee', 'Groceries'])
  })
  it('SQL gives the same categories on DuckDB', () => {
    const name = `cat_${++seq}`
    db.run(sql`CREATE TABLE ${ident(name)} (t VARCHAR, a DOUBLE)`)
    for (const [t, a] of rows) db.run(sql`INSERT INTO ${ident(name)} VALUES (${t}, ${a})`)
    const ordered = orderedRules(rules)
    const result = db.run(sql`SELECT ${categoriseSql(ordered, ident('t'), ident('a'), 'Other')} FROM ${ident(name)} ORDER BY rowid`)
    expect(result.rows.map((r) => r[0])).toEqual(rows.map(([t, a]) => categoriseValue(ordered, t, a, 'Other')))
  })
  it('rules from a sheet table: match words, blanks, problems', () => {
    const table = rulesFromRows([
      ['Match', 'Pattern', 'Min Amount', 'Max Amount', 'Category', 'Priority'],
      ['contains', 'tesco', null, null, 'Groceries', 1],
      ['starts with', 'costa', '', '', 'Coffee', ''],
      [null, null, null, null, null, null],
      ['regex', '(x+)*', null, null, 'Bad', null],
      ['sounds like', 'x', null, null, 'Bad', null],
      ['', 'salary', '1,000', null, 'Income', 2],
    ])
    expect(table.rules).toEqual([
      { match: 'contains', pattern: 'tesco', category: 'Groceries', priority: 1 },
      { match: 'startsWith', pattern: 'costa', category: 'Coffee' },
      { match: 'contains', pattern: 'salary', min: 1000, category: 'Income', priority: 2 },
    ])
    expect(table.problems.map((p) => p.row)).toEqual([4, 5])
  })
})

describe('learn categories from examples', () => {
  const sample = [
    'TESCO STORES 3297 LONDON', 'TESCO STORES 1111 LEEDS', 'COSTA COFFEE 1123', 'COSTA COFFEE 77', 'SHELL PETROL 88', 'NETFLIX.COM', 'POS CARD PAYMENT TESCO EXPRESS', 'ACME LTD SALARY',
  ].map((description) => ({ description, amount: -1 }))
  it('proposes merchant rules that reproduce the examples', () => {
    const proposals = proposeRules([
      { description: 'TESCO STORES 3297 LONDON', amount: -1, category: 'Groceries' },
      { description: 'POS CARD PAYMENT TESCO EXPRESS', amount: -1, category: 'Groceries' },
      { description: 'COSTA COFFEE 1123', amount: -1, category: 'Coffee' },
    ], sample)
    expect(proposals.map((p) => [p.rule.pattern, p.rule.category, p.covers.length])).toEqual([['TESCO', 'Groceries', 2], ['COSTA', 'Coffee', 1]])
    expect(proposals[0].matches).toBe(3)
  })
  it('avoids words that also belong to another category', () => {
    const proposals = proposeRules([
      { description: 'AMAZON PRIME VIDEO', amount: -1, category: 'Subscriptions' },
      { description: 'AMAZON MARKETPLACE', amount: -1, category: 'Shopping' },
    ], [])
    expect(proposals.map((p) => p.rule.pattern).sort()).toEqual(['AMAZON MARKETPLACE', 'AMAZON PRIME'])
  })
  it('skips examples the rules already get right', () => {
    const proposals = proposeRules([{ description: 'TESCO STORES', amount: -1, category: 'Groceries' }], sample, [{ match: 'contains', pattern: 'tesco', category: 'Groceries' }])
    expect(proposals).toEqual([])
  })
})

describe('reconciliation', () => {
  const item = (key: string, row: number, day: number, amount: number, text = '', reference?: string): ReconItem => ({ key, row, day, amount, text, ...(reference ? { reference } : {}) })
  it('exact matches and a date window', () => {
    const bank = [item('b1', 0, 100, -10, 'TESCO'), item('b2', 1, 105, 50, 'SALARY'), item('b3', 2, 110, -7)]
    const ledger = [item('l1', 0, 100, -10, 'Tesco'), item('l2', 1, 107, 50, 'Salary'), item('l3', 2, 120, -7)]
    const result = reconcile(bank, ledger, { windowDays: 3, useText: true, ledgerSign: 1 })
    expect(result.matches.map((m) => [m.bank.key, m.ledger.key, m.days])).toEqual([['b1', 'l1', 0], ['b2', 'l2', 2]])
    expect(result.unmatchedBank.map((b) => b.key)).toEqual(['b3'])
    expect(result.unmatchedLedger.map((l) => l.key)).toEqual(['l3'])
    expect(result.summary).toMatchObject({ bankTotal: 33, ledgerTotal: 33, difference: 0, explained: 0, unexplained: 0 })
  })
  it('one-to-one: the closer date wins, the other stays unmatched', () => {
    const bank = [item('b1', 0, 100, -5), item('b2', 1, 102, -5)]
    const ledger = [item('l1', 0, 102, -5)]
    const result = reconcile(bank, ledger, { windowDays: 5, useText: false, ledgerSign: 1 })
    expect(result.matches.map((m) => [m.bank.key, m.ledger.key])).toEqual([['b2', 'l1']])
    expect(result.unmatchedBank.map((b) => b.key)).toEqual(['b1'])
  })
  it('ambiguity: equal scores are flagged, description similarity breaks ties', () => {
    const bank = [item('b1', 0, 100, -3, 'COFFEE'), item('b2', 1, 100, -3, 'COFFEE')]
    const ledger = [item('l1', 0, 100, -3, 'coffee'), item('l2', 1, 100, -3, 'coffee')]
    const result = reconcile(bank, ledger)
    expect(result.matches).toHaveLength(2)
    expect(result.matches.every((m) => m.ambiguous)).toBe(true)
    const named = reconcile([item('b1', 0, 100, -3, 'NETFLIX'), item('b2', 1, 100, -3, 'SPOTIFY')], [item('l1', 0, 100, -3, 'Spotify'), item('l2', 1, 100, -3, 'Netflix')])
    expect(named.matches.map((m) => [m.bank.key, m.ledger.key])).toEqual([['b1', 'l2'], ['b2', 'l1']])
    expect(named.matches.some((m) => m.ambiguous)).toBe(false)
  })
  it('references and the opposite sign convention', () => {
    const result = reconcile([item('b1', 0, 100, -40, 'PAYMENT INV-77')], [item('l1', 0, 101, 40, 'Supplier', 'INV-77')], { windowDays: 3, useText: true, ledgerSign: -1 })
    expect(result.matches).toHaveLength(1)
    expect(result.matches[0].score).toBeGreaterThan(1300)
    expect(result.summary.difference).toBe(0)
  })
  it('manual matches and unmatches survive a re-run', () => {
    const bank = [item('b1', 0, 100, -10), item('b2', 1, 100, -99)]
    const ledger = [item('l1', 0, 100, -10), item('l2', 1, 140, -98)]
    const first = reconcile(bank, ledger)
    expect(first.matches.map((m) => m.bank.key)).toEqual(['b1'])
    const again = reconcile(bank, ledger, undefined, { matched: [['b2', 'l2']], separated: [['b1', 'l1']] })
    expect(again.matches.map((m) => [m.bank.key, m.ledger.key, m.manual])).toEqual([['b2', 'l2', true]])
    expect(again.unmatchedBank.map((b) => b.key)).toEqual(['b1'])
    expect(reconcile(bank, ledger, undefined, { matched: [['gone', 'l1']], separated: [] }).staleDecisions).toBe(1)
  })
  it('keys are stable and repeat-numbered; rows are read from cells', () => {
    expect(itemKeys([{ day: 1, amount: -3.2, text: 'COSTA 1' }, { day: 1, amount: -3.2, text: 'costa 2' }, { day: 1, amount: 1, text: 'x', id: 'F1' }])).toEqual(['1|-320|costa', '1|-320|costa#2', 'id:F1'])
    const { items, skipped } = itemsFromRows([[45306, -10, 'A'], ['2024-01-16', '(5.00)', 'B'], ['Total', 15, null]], { date: 0, amount: 1, text: 2, reference: null, id: null })
    expect(items.map((i) => [i.day, i.amount])).toEqual([[19737, -10], [19738, -5]])
    expect(skipped).toBe(1)
  })
})

describe('duplicate transactions across imports', () => {
  const tx = (source: string, row: number, day: number, amount: number, description: string, fitid?: string, account = 'Main'): TxRow => ({ source, account, row, day, amount, description, ...(fitid ? { fitid } : {}) })
  it('groups overlapping imports, ranks by confidence', () => {
    const groups = findDuplicates([
      tx('Jan', 0, 10, -3.2, 'COSTA COFFEE 1123'), tx('Feb', 0, 10, -3.2, 'Costa  Coffee 1123'),
      tx('Jan', 1, 12, -5, 'SHOP', 'F9'), tx('Feb', 1, 12, -5, 'SHOP', 'F9'),
      tx('Jan', 2, 15, -2, 'BUS'), tx('Jan', 3, 15, -2, 'BUS'),
      tx('Jan', 4, 16, -1, 'TEA', 'A'), tx('Jan', 5, 16, -1, 'TEA', 'B'),
      tx('Jan', 6, 17, -1, 'GYM', undefined, 'Main'), tx('Feb', 6, 17, -1, 'GYM', undefined, 'Savings'),
    ])
    expect(groups.map((g) => [g.confidence, g.rows.map((r) => `${r.source}${r.row}`).join(',')])).toEqual([
      ['certain', 'Jan1,Feb1'], ['likely', 'Jan0,Feb0'], ['possible', 'Jan2,Jan3'],
    ])
  })
})

describe('bank resource: stored items are re-validated', () => {
  it('keeps valid imports and reconciliations, drops the rest', () => {
    expect(readBankItem({ kind: 'import', queryId: 'q1', preset: 'monzo', account: 'Main', fileName: 'a.csv', importedAt: '2024-01-01' })).toMatchObject({ kind: 'import', preset: 'monzo' })
    expect(readBankItem({ kind: 'import', queryId: 'q1', preset: 'evil' })).toMatchObject({ preset: 'generic' })
    expect(readBankItem({ kind: 'import' })).toBeNull()
    expect(readBankItem({ kind: 'nope' })).toBeNull()
    const recon = readBankItem({
      kind: 'recon', bank: { kind: 'query', queryId: 'q1' }, ledger: { kind: 'range', sheetId: 's', row: 0, column: 0, rows: 9, columns: 4 },
      ledgerColumns: { date: 0, amount: 3, text: 2, reference: 'x' }, options: { windowDays: 1e9, ledgerSign: -1 },
      matched: [['a', 'b'], ['c'], [1, 2], 'x'], separated: 'no', output: { sheetId: 'r', rows: 10, columns: 9 },
    })
    expect(recon).toMatchObject({ options: { windowDays: 366, useText: true, ledgerSign: -1 }, matched: [['a', 'b']], separated: [], ledgerColumns: { reference: null }, output: { sheetId: 'r' } })
    expect(readBankItem({ kind: 'recon', bank: { kind: 'range', sheetId: 's', row: -1, column: 0, rows: 1, columns: 1 }, ledger: { kind: 'table', tableId: 't' }, ledgerColumns: { date: 0, amount: 1 } })).toBeNull()
  })
})
