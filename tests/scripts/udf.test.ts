import { afterEach, describe, expect, it } from 'vitest'
import { defineScriptFunctions, setScriptFunctionCaller } from '../../src/scripts/udf-engine'
import { UdfHost } from '../../src/scripts/udf-host'
import { parseCustomFunctions } from '../../src/scripts/udf-parse'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker } from './helpers'

const SOURCE = `
/**
 * Adds tax to a price.
 * @customfunction
 * @param {number} price The price before tax.
 * @param {number} [rate] Tax rate; 0.2 when left out.
 * @returns {number} The price with tax.
 */
function addTax(price, rate = 0.2) {
  return price * (1 + rate)
}

/**
 * Totals every number in a range.
 * @customfunction SUMALL
 * @param {number[][]} values A range.
 */
function total(values) {
  return values.flat().filter((v) => typeof v === 'number').reduce((a, b) => a + b, 0)
}

/**
 * Counts up.
 * @customfunction
 * @param {number} n How many.
 * @returns {number[][]} A column.
 */
async function countUp(n) {
  return Array.from({ length: n }, (_, i) => i + 1)
}

/**
 * Rows and columns.
 * @customfunction
 */
function table() {
  return [['a', 1, true], ['b', 2, false]]
}

/**
 * Joins text.
 * @customfunction
 * @param {string} sep Separator.
 * @param {...string} parts Values.
 */
function joinAll(sep, ...parts) {
  return parts.join(sep)
}

/**
 * Always fails.
 * @customfunction
 */
function broken() {
  throw new Error('nope, not today')
}

/** Not a custom function: no tag. */
function helper() { return 1 }
`

let engine: HeadlessEngine | null = null
let host: UdfHost | null = null
afterEach(() => {
  setScriptFunctionCaller(null)
  if (engine) defineScriptFunctions(engine.univerAPI, [])
  engine?.dispose()
  engine = null
  host?.dispose()
  host = null
})

async function setup(source = SOURCE, options: { callTimeoutMs?: number } = {}) {
  engine = createHeadlessEngine()
  const errors: string[] = []
  host = new UdfHost(() => vmWorker(), { ...options, onError: (name, message) => errors.push(`${name}: ${message}`) })
  const loaded = await host.load([{ name: 'Functions', source }], false)
  const h = host
  setScriptFunctionCaller((name, args) => h.call(name, args))
  const defined = defineScriptFunctions(engine.univerAPI, loaded.functions)
  return { engine, host, loaded, defined, errors }
}

describe('@customfunction parsing', () => {
  it('reads names, parameters, optional and rest parameters, and descriptions', () => {
    const { functions, problems } = parseCustomFunctions(SOURCE, 'Functions')
    expect(problems).toEqual([])
    expect(functions.map((f) => f.name)).toEqual(['ADDTAX', 'SUMALL', 'COUNTUP', 'TABLE', 'JOINALL', 'BROKEN'])
    const addTax = functions[0]
    expect(addTax.description).toBe('Adds tax to a price.')
    expect(addTax.params).toEqual([
      { name: 'price', description: 'The price before tax.', optional: false, type: 'number' },
      { name: 'rate', description: 'Tax rate; 0.2 when left out.', optional: true, type: 'number' },
    ])
    expect(functions[1].functionName).toBe('total')
    expect(functions[4].params[1]).toMatchObject({ name: 'parts', optional: true, type: 'any[]' })
  })

  it('refuses names that look like cell addresses', () => {
    const { problems } = parseCustomFunctions('/** @customfunction AB12 */\nfunction f() {}', 'S')
    expect(problems[0].message).toMatch(/cell address/)
  })
})

describe('custom functions in formulas', () => {
  it('registers the functions and calculates scalars, optional arguments and ranges', async () => {
    const { engine: e, defined } = await setup()
    expect(defined.clashes).toEqual([])
    await e.set({ A1: 1, A2: 2, B1: 'x', B2: 4 })
    expect(await e.evaluate('=ADDTAX(100)')).toBe(120)
    expect(await e.evaluate('=ADDTAX(100, 0.1)')).toBeCloseTo(110)
    expect(await e.evaluate('=SUMALL(A1:B2)')).toBe(7)
    expect(await e.evaluate('=JOINALL("-", "a", "b", "c")')).toBe('a-b-c')
    expect(await e.evaluate('=ADDTAX(A2)*2')).toBeCloseTo(4.8)
  })

  it('spills arrays', async () => {
    const { engine: e } = await setup()
    expect(await e.evaluateArray('=COUNTUP(3)')).toEqual([[1], [2], [3]])
    expect(await e.evaluateArray('=TABLE()')).toEqual([['a', 1, true], ['b', 2, false]])
  })

  it('turns a thrown error into #VALUE! and reports its message', async () => {
    const { engine: e, errors, host: h } = await setup()
    expect(await e.evaluate('=BROKEN()')).toBe('#VALUE!')
    expect(errors[0]).toMatch(/^BROKEN: nope, not today/)
    expect(h.lastErrors.get('BROKEN')).toMatch(/nope, not today/)
  })

  it('passes errors in arguments through without calling the function', async () => {
    const { engine: e } = await setup()
    expect(await e.evaluate('=ADDTAX(1/0)')).toBe('#DIV/0!')
  })

  it('checks the number of arguments', async () => {
    const { engine: e } = await setup()
    expect(await e.evaluate('=ADDTAX()')).toBe('#N/A')
  })

  it('recalculates with the new code when the source changes', async () => {
    const { engine: e, host: h } = await setup()
    await e.set({ C1: '=ADDTAX(100)' })
    expect(e.get('C1')).toBe(120)
    const loaded = await h.load([{ name: 'Functions', source: SOURCE.replace('price * (1 + rate)', 'price * (1 + rate) + 1') }], false)
    defineScriptFunctions(e.univerAPI, loaded.functions)
    e.univerAPI.getFormula().executeCalculation()
    await e.set({})
    expect(e.get('C1')).toBe(121)
  })

  it('removes functions that are no longer declared', async () => {
    const { engine: e, host: h } = await setup()
    const loaded = await h.load([{ name: 'Functions', source: '/** @customfunction */ function onlyOne() { return 1 }' }], false)
    defineScriptFunctions(e.univerAPI, loaded.functions)
    expect(await e.evaluate('=ONLYONE()')).toBe(1)
    expect(await e.evaluate('=ADDTAX(1)')).toBe('#NAME?')
  })

  it('does not replace a built-in function', async () => {
    const { engine: e } = await setup()
    const { clashes } = defineScriptFunctions(e.univerAPI, parseCustomFunctions('/** @customfunction */ function sum() { return 0 }', 'S').functions)
    expect(clashes).toEqual(['SUM'])
    expect(await e.evaluate('=SUM(1,2)')).toBe(3)
  })

  it('stops a function that runs too long', async () => {
    const { engine: e, errors } = await setup('/** @customfunction */ async function slow() { await new Promise((r) => setTimeout(r, 10000)); return 1 }', { callTimeoutMs: 100 })
    expect(await e.evaluate('=SLOW()')).toBe('#VALUE!')
    expect(errors[0]).toMatch(/longer than/)
  })

  it('cannot use the workbook or the network', async () => {
    const { engine: e } = await setup('/** @customfunction */ function net() { try { fetch("https://example.com"); return "allowed" } catch (e) { return "blocked" } }')
    expect(await e.evaluate('=NET()')).toBe('blocked')
  })
})

describe('one-line JSDoc', () => {
  it('has no description when the comment is only the tag', async () => {
    const { parseCustomFunctions } = await import('../../src/scripts/udf-parse')
    const [fn] = parseCustomFunctions('/** @customfunction */ function seq(n) { return n }', 'S').functions
    expect(fn.description).toBe('')
  })
})
