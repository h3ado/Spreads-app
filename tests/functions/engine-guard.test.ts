import type { BaseValueObject } from '@univerjs/engine-formula'
import { BaseFunction, ErrorType, Interpreter, NumberValueObject } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { guardExecutor } from '../../src/functions/engine-guard'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine | undefined
afterEach(() => {
  engine?.dispose()
  engine = undefined
  vi.restoreAllMocks()
})

/** A halted engine never finishes the next calculation, so a sentinel formula is the test. */
async function stillCalculates(e: HeadlessEngine): Promise<boolean> {
  try {
    return (await e.evaluate('=20+22')) === 42
  } catch {
    return false
  }
}

describe('engine guard', () => {
  it('reproduces the freeze on the stock engine (documents the bug this guard exists for)', async () => {
    engine = createHeadlessEngine({ extensions: false })
    const unhandled: unknown[] = []
    const onUnhandled = (error: unknown) => unhandled.push(error)
    process.on('unhandledRejection', onUnhandled)
    try {
      expect(await engine.evaluate('=1+1')).toBe(2)
      // No await on a result here: the stock engine never finishes this calculation.
      engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A1').setValue('=SWITCH()')
      await new Promise((resolve) => setTimeout(resolve, 300))
      engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A2').setValue('=1+1')
      await new Promise((resolve) => setTimeout(resolve, 500))
      expect(engine.get('A2')).toBeNull()
      expect(String((unhandled[0] as Error | undefined)?.message)).toMatch(/isError/)
    } finally {
      process.off('unhandledRejection', onUnhandled)
    }
  })

  it('turns =SWITCH() into an error value and keeps calculating', async () => {
    engine = createHeadlessEngine()
    expect(await engine.evaluate('=SWITCH()')).toBe(ErrorType.NA)
    expect(await stillCalculates(engine)).toBe(true)
  })

  it('still evaluates valid SWITCH calls', async () => {
    engine = createHeadlessEngine()
    expect(await engine.evaluate('=SWITCH(2,1,"a",2,"b")')).toBe('b')
    expect(await engine.evaluate('=SWITCH(9,1,"a",2,"b","other")')).toBe('other')
    expect(await engine.evaluate('=SWITCH(9,1,"a",2,"b")')).toBe(ErrorType.NA)
    expect(await engine.evaluate('=SWITCH(1)')).toBe(ErrorType.NA)
    expect(await engine.evaluate('=SWITCH(1,2)')).toBe(ErrorType.NA)
  })

  // The matrix from the bug report: every one must leave an error or a value in its own cell only.
  const MALFORMED = [
    '=LET()', '=LET(x)', '=LET(x,1)', '=LET(1,2,3)', '=SWITCH()', '=SWITCH(1)', '=SWITCH(1,2)',
    '=LAMBDA()', '=LAMBDA(x)', '=LAMBDA(x,x)()', '=MAP()', '=REDUCE()', '=SCAN()', '=BYROW()', '=BYCOL()',
    '=MAKEARRAY()', '=IFS()', '=CHOOSE()', '=IF()',
    // Found by scripts/formula-fuzz.mjs --stock: each of these halts the stock engine.
    '=LET(2,2,2)', '=LET("abc","abc",1)', '=LET(TRUE,TRUE,Z1)', // endless recursion: a "name" that is its own value
    '=DROP(2,Z1)', '=DROP("abc",LAMBDA(x,x))', // DROP indexes a scalar as if it were an array
    '=LOOKUP(2,Z1,2)', '=LOOKUP(2,Z1,"abc")', '=LOOKUP(2,Z1,{1,2;3,4})', // result vector that is not a reference
  ]
  it.each(MALFORMED)('%s does not stop recalculation', async (formula) => {
    engine = createHeadlessEngine()
    await engine.evaluate(formula)
    expect(await stillCalculates(engine)).toBe(true)
  })

  it('lets IFERROR catch a function that throws', async () => {
    engine = createHeadlessEngine()
    expect(await engine.evaluate('=IFERROR(SWITCH(),"caught")')).toBe('caught')
  })

  it('contains an exception thrown anywhere in one formula to that cell', async () => {
    engine = createHeadlessEngine()
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const injector = (engine.univerAPI as unknown as { _injector: { get(token: unknown): Interpreter } })._injector
    const interpreter = injector.get(Interpreter) as unknown as { _execute: (...args: unknown[]) => number }
    const original = interpreter._execute.bind(interpreter)
    let thrown = false
    // Simulates a bug deep in the engine (outside any function) for exactly one formula.
    interpreter._execute = (...args) => {
      if (!thrown) {
        thrown = true
        throw new Error('simulated interpreter failure')
      }
      return original(...args)
    }
    expect(await engine.evaluate('=1+2')).toBe(ErrorType.VALUE)
    expect(await stillCalculates(engine)).toBe(true)
  })

  it('finishes a calculation run that fails outside the interpreter', async () => {
    engine = createHeadlessEngine()
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const injector = (engine.univerAPI as unknown as { _injector: { get(token: unknown): Interpreter } })._injector
    const interpreter = injector.get(Interpreter)
    const guarded = interpreter.execute
    // Replaces the guarded entry point itself, so the failure escapes layers 1 and 2.
    interpreter.execute = () => {
      interpreter.execute = guarded
      throw new Error('simulated run failure')
    }
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A1').setValue('=1+2')
    await new Promise((resolve) => setTimeout(resolve, 300))
    expect(await stillCalculates(engine)).toBe(true)
  })
})

describe('guardExecutor', () => {
  class Throws extends BaseFunction {
    override minParams = 1
    override calculate(..._args: BaseValueObject[]): BaseValueObject {
      throw new Error('boom')
    }
  }
  class OnlyMax extends BaseFunction {
    override maxParams = 1
    override calculate(..._args: BaseValueObject[]): BaseValueObject {
      return NumberValueObject.create(7)
    }
  }

  it('returns #VALUE! when a function throws', () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const fn = guardExecutor(new Throws('THROWS'))
    expect(fn.calculate(NumberValueObject.create(1)).getValue()).toBe(ErrorType.VALUE)
  })

  it('enforces a bound even when only one is declared', () => {
    expect(guardExecutor(new Throws('THROWS')).calculate().getValue()).toBe(ErrorType.NA)
    const fn = guardExecutor(new OnlyMax('ONLYMAX'))
    expect(fn.calculate().getValue()).toBe(7)
    expect(fn.calculate(NumberValueObject.create(1), NumberValueObject.create(2)).getValue()).toBe(ErrorType.NA)
  })

  it('is idempotent', () => {
    const fn = guardExecutor(new OnlyMax('ONLYMAX'))
    const wrapped = fn.calculate
    expect(guardExecutor(fn).calculate).toBe(wrapped)
  })

  it('catches custom callbacks, sync and async', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const sync = guardExecutor(new OnlyMax('SYNC'))
    sync.calculateCustom = () => {
      throw new Error('boom')
    }
    // Assigned after guarding on purpose: the facade assigns before registering, so re-guard a fresh instance.
    const fresh = new OnlyMax('SYNC2')
    fresh.calculateCustom = () => {
      throw new Error('boom')
    }
    expect(guardExecutor(fresh).calculateCustom()).toBe(ErrorType.VALUE)
    const rejecting = new OnlyMax('ASYNC')
    rejecting.calculateCustom = () => Promise.reject(new Error('boom'))
    expect(await guardExecutor(rejecting).calculateCustom()).toBe(ErrorType.VALUE)
  })
})
