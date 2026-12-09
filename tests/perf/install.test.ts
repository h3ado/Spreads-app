import type { Injector } from '@univerjs/presets'
import { AstTreeBuilder } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { AST_CACHE_LIMIT, installParseCache } from '../../src/functions/perf/parse-cache'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const fakeInjector = (builder: unknown) => ({ get: () => builder }) as unknown as Injector

describe('recalculation speed-ups install safely', () => {
  let engine: HeadlessEngine | undefined
  afterEach(() => {
    engine?.dispose()
    engine = undefined
    vi.restoreAllMocks()
  })

  it('raises the syntax-tree cache limit on the calculating engine', async () => {
    engine = createHeadlessEngine()
    await engine.set({ A1: '=1+1' })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const asts = (injector.get(AstTreeBuilder) as unknown as { cacheService: { _asts: { limit: number } } }).cacheService._asts
    expect(asts.limit).toBe(AST_CACHE_LIMIT)
  })

  it('leaves the stock limit when turned off', async () => {
    engine = createHeadlessEngine({ perf: false })
    await engine.set({ A1: '=1+1' })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const asts = (injector.get(AstTreeBuilder) as unknown as { cacheService: { _asts: { limit: number } } }).cacheService._asts
    expect(asts.limit).toBe(5000)
  })

  it('warns once and changes nothing when the engine internals are not as expected', () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    const builder = { cacheService: { _asts: { size: 0 } } }
    expect(installParseCache(fakeInjector(builder))).toBe(true)
    expect(installParseCache(fakeInjector({}))).toBe(true)
    expect(builder.cacheService._asts).toEqual({ size: 0 })
    expect(warn).toHaveBeenCalledTimes(1)
    expect(String(warn.mock.calls[0][0])).toMatch(/parse cache not installed/)
  })
})
