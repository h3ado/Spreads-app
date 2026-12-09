import { afterEach, describe, expect, it, vi } from 'vitest'
import { resetAiFormula, setLocalAiHost } from '../../src/ai/formula'
import { type AiFormulaRequest, FormulaCache, formulaKey, FormulaHost, parseFormulaReply, RefusalError } from '../../src/ai/formula-policy'
import { buildFormulaRequest } from '../../src/ai/request'
import { createHeadlessEngine } from '../parity/engine'

const request = (prompt: string, unitId = 'u1', inputs: string[] = []): AiFormulaRequest => ({ key: formulaKey(prompt, inputs), unitId, prompt, inputs })

function host(overrides: Partial<ConstructorParameters<typeof FormulaHost>[0]> = {}) {
  const call = vi.fn(async (prompt: string) => `answer to ${prompt}`)
  const h = new FormulaHost({ call, hasCredentials: async () => true, isEnabled: () => true, ...overrides })
  return { h, call }
}

describe('=AI() rules', () => {
  it('returns numbers for purely numeric replies', () => {
    expect(parseFormulaReply(' 42 ')).toBe(42)
    expect(parseFormulaReply('-3.5e2')).toBe(-350)
    expect(parseFormulaReply('42 apples')).toBe('42 apples')
    expect(parseFormulaReply('1,000')).toBe('1,000')
  })

  it('caches by prompt and argument values', async () => {
    const { h, call } = host()
    await h.handle(request('a'))
    await h.handle(request('a'))
    await h.handle(request('a', 'u1', ['x']))
    expect(call).toHaveBeenCalledTimes(2)
    expect(formulaKey('a', ['x'])).not.toBe(formulaKey('a', ['y']))
  })

  it('stops at the session cap with one message', async () => {
    const onCapReached = vi.fn()
    const { h, call } = host({ cap: 2, onCapReached })
    await h.handle(request('1'))
    await h.handle(request('2'))
    expect(await h.handle(request('3'))).toMatchObject({ ok: false, reason: 'cap' })
    expect(await h.handle(request('4'))).toMatchObject({ ok: false, reason: 'cap' })
    expect(call).toHaveBeenCalledTimes(2)
    expect(onCapReached).toHaveBeenCalledTimes(1)
    expect(new FormulaHost({ call, hasCredentials: async () => true, isEnabled: () => true }).cap).toBe(200)
  })

  it('returns #N/A without credentials and never calls', async () => {
    const { h, call } = host({ hasCredentials: async () => false })
    expect(await h.handle(request('a'))).toMatchObject({ ok: false, reason: 'no-credentials' })
    expect(call).not.toHaveBeenCalled()
  })

  it('does not run in an opened workbook until the user enables it', async () => {
    const enabled = new Set<string>()
    const onNeedsConsent = vi.fn()
    const { h, call } = host({ isEnabled: (id) => enabled.has(id), onNeedsConsent })
    expect(await h.handle(request('a', 'opened'))).toMatchObject({ ok: false, reason: 'disabled' })
    expect(onNeedsConsent).toHaveBeenCalledWith('opened')
    expect(call).not.toHaveBeenCalled()
    enabled.add('opened')
    expect(await h.handle(request('a', 'opened'))).toEqual({ ok: true, value: 'answer to a' })
  })

  it('does not keep failures, and reports refusals', async () => {
    const call = vi.fn().mockRejectedValueOnce(new Error('boom')).mockRejectedValueOnce(new RefusalError()).mockResolvedValue('7')
    const h = new FormulaHost({ call, hasCredentials: async () => true, isEnabled: () => true })
    expect(await h.handle(request('a'))).toMatchObject({ ok: false, reason: 'failed' })
    expect(await h.handle(request('a'))).toMatchObject({ ok: false, reason: 'refused' })
    expect(await h.handle(request('a'))).toEqual({ ok: true, value: 7 })
  })

  it('the formula-side cache forgets #N/A on request', () => {
    const cache = new FormulaCache()
    cache.settle('k', { ok: false, reason: 'disabled', message: '' })
    cache.settle('j', { ok: true, value: 1 })
    cache.clearBlocked()
    expect(cache.get('k')).toBeUndefined()
    expect(cache.get('j')).toEqual({ state: 'done', value: 1 })
  })

  it('builds a short single-turn request with low effort and no tools', () => {
    const body = buildFormulaRequest('classify', ['great product'])
    expect(body).toMatchObject({ max_tokens: 1024, output_config: { effort: 'low' }, thinking: { type: 'adaptive' } })
    expect(body.tools).toBeUndefined()
    expect(JSON.stringify(body.messages)).toContain('great product')
  })
})

describe('=AI() in the formula engine', () => {
  afterEach(() => resetAiFormula())

  it('shows a placeholder, then the answer after recalculation, without asking twice', async () => {
    const engine = createHeadlessEngine()
    const call = vi.fn(async (_prompt: string, inputs: string[]) => (inputs[0] === 'great' ? 'positive' : '3'))
    const h = new FormulaHost({ call, hasCredentials: async () => true, isEnabled: () => true })
    let stored = 0
    setLocalAiHost((r) => h.handle(r), () => stored++)
    await engine.set({ A1: 'great', A2: 'bad', B1: '=AI("sentiment", A1)', B2: '=AI("score", A2)' })
    expect(engine.get('B1')).toBe('#GETTING_DATA')
    await vi.waitFor(() => expect(stored).toBe(2))
    engine.univerAPI.getFormula().executeCalculation()
    await engine.set({})
    await new Promise((r) => setTimeout(r, 100))
    expect(engine.get('B1')).toBe('positive')
    expect(engine.get('B2')).toBe(3)
    engine.univerAPI.getFormula().executeCalculation()
    await new Promise((r) => setTimeout(r, 100))
    expect(call).toHaveBeenCalledTimes(2)
    engine.dispose()
  })

  it('returns #N/A when nothing can answer', async () => {
    const engine = createHeadlessEngine()
    await engine.set({ B1: '=AI("hello")' })
    expect(engine.get('B1')).toBe('#N/A')
    engine.dispose()
  })
})
