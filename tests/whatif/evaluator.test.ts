import { CommandType, ICommandService, IUndoRedoService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import type { CellRef, CellValue } from '../../src/whatif/refs'
import { at, createRig, type Rig, UNIT } from './helpers'

let rig: Rig

afterEach(() => rig?.dispose())

const evaluate = (overrides: Array<[CellRef, CellValue]>, targets: CellRef[]) => rig.service.evaluator(UNIT).evaluate(new Map(overrides), targets)

describe('evaluator', () => {
  it('answers what a formula would be without changing the workbook', async () => {
    rig = createRig()
    await rig.set({ A1: 10, A2: 5, B1: '=A1*2', C1: '=B1+A2', D1: '=SUM(A1:A2)' })
    expect(await evaluate([[at('A1'), 100]], [at('B1'), at('C1'), at('D1'), at('A2')])).toEqual([200, 205, 105, 5])
    expect(rig.get('A1')).toBe(10)
    expect(rig.get('B1')).toBe(20)
    expect(rig.get('C1')).toBe(25)
  })

  it('overrides several cells at once, and none', async () => {
    rig = createRig()
    await rig.set({ A1: 2, A2: 3, B1: '=A1^A2' })
    expect(await evaluate([[at('A1'), 3], [at('A2'), 4]], [at('B1')])).toEqual([81])
    expect(await evaluate([], [at('B1'), at('A1')])).toEqual([8, 2])
  })

  it('follows formulas across sheets', async () => {
    rig = createRig()
    await rig.set({ A1: 0.1, A2: 200 }, 's2')
    await rig.set({ B1: '=Inputs!A2*(1+Inputs!A1)', B2: '=B1*2' })
    expect(rig.get('B2')).toBeCloseTo(440, 10)
    const values = await evaluate([[at('A1', 's2'), 0.5]], [at('B1'), at('B2')])
    expect(values[0]).toBeCloseTo(300, 10)
    expect(values[1]).toBeCloseTo(600, 10)
    expect(rig.get('A1', 's2')).toBe(0.1)
  })

  it('accepts text, booleans and empty as trial values, and reports errors as text', async () => {
    rig = createRig()
    await rig.set({ A1: 4, B1: '=IF(A1="x","text",IF(A1=TRUE,"yes",10/A1))', C1: '=ISBLANK(A1)' })
    const run = async (value: CellValue) => (await evaluate([[at('A1'), value]], [at('B1'), at('C1')]))
    expect(await run('x')).toEqual(['text', false])
    expect(await run(true)).toEqual(['yes', false])
    expect(await run(0)).toEqual(['#DIV/0!', false])
    expect((await run(null))[1]).toBe(true)
    expect(await run(5)).toEqual([2, false])
  })

  it('holds a trial value in a cell that contains a formula', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1+1', C1: '=B1*10' })
    expect(await evaluate([[at('B1'), 7]], [at('C1'), at('B1')])).toEqual([70, 7])
    // Both the formula cell and its own precedent overridden: the formula cell keeps its trial value.
    expect(await evaluate([[at('B1'), 7], [at('A1'), 50]], [at('C1')])).toEqual([70])
    expect(rig.get('B1')).toBe(2)
    expect(rig.get('C1')).toBe(20)
  })

  it('evaluates a batch of cases in order', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: 1, B1: '=A1*10+A2' })
    const cases = [[1, 1], [2, 5], [undefined, 9], [3, undefined]]
    const progress: number[] = []
    const { values, cancelled } = await rig.service.evaluator(UNIT).evaluateBatch([at('A1'), at('A2')], cases, [at('B1')], {
      onProgress: (done) => progress.push(done),
    })
    expect(cancelled).toBe(false)
    expect(values).toEqual([[11], [25], [19], [31]])
    expect(progress.at(-1)).toBe(4)
  })

  it('stops a batch when asked to', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1+1' })
    let calls = 0
    const { values, cancelled } = await rig.service.evaluator(UNIT).evaluateBatch(
      [at('A1')], Array.from({ length: 5000 }, (_, i) => [i]), [at('B1')], { isCancelled: () => ++calls > 2 },
    )
    expect(cancelled).toBe(true)
    expect(values.length).toBeGreaterThan(0)
    expect(values.length).toBeLessThan(5000)
    values.forEach(([value], i) => expect(value).toBe(i + 1))
  })

  it('reports which cells depend on an input', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: 2, B1: '=A1+1', C1: '=B1*2', D1: '=A2*3', E1: 5 })
    const depends = await rig.service.evaluator(UNIT).dependsOn([at('A1')], [at('B1'), at('C1'), at('D1'), at('E1'), at('A1')])
    expect(depends).toEqual([true, true, false, false, false])
  })

  it('sees edits made between evaluations', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: 10, B1: '=A1+A2' })
    expect(await evaluate([[at('A1'), 5]], [at('B1')])).toEqual([15])
    await rig.set({ A2: 20 })
    expect(await evaluate([[at('A1'), 5]], [at('B1')])).toEqual([25])
    // The formula itself changes: a plan recorded earlier must not be replayed.
    await rig.set({ B1: '=A1*A2', C1: '=B1+1' })
    expect(await evaluate([[at('A1'), 5]], [at('B1'), at('C1')])).toEqual([100, 101])
  })

  it('works through lookups, ranges and volatile-free aggregates', async () => {
    rig = createRig()
    await rig.set({
      A1: 'low', B1: 1, A2: 'mid', B2: 2, A3: 'high', B3: 3,
      D1: 'mid', E1: '=VLOOKUP(D1,A1:B3,2,FALSE)', F1: '=SUMPRODUCT(B1:B3,B1:B3)*E1', G1: '=INDEX(B1:B3,E1)',
    })
    expect(await evaluate([[at('D1'), 'high']], [at('E1'), at('F1'), at('G1')])).toEqual([3, 42, 3])
    expect(await evaluate([[at('B2'), 10]], [at('E1'), at('F1')])).toEqual([10, 1100])
    expect(rig.get('F1')).toBe(28)
  })

  it('handles formulas that spill', async () => {
    rig = createRig()
    await rig.set({ A1: 3, B1: '=SEQUENCE(A1)', D1: '=SUM(B1:B10)' })
    expect(rig.get('D1')).toBe(6)
    expect(await evaluate([[at('A1'), 5]], [at('D1'), at('B1')])).toEqual([15, 1])
    expect(await evaluate([[at('A1'), 2]], [at('D1')])).toEqual([3])
    expect(rig.get('D1')).toBe(6)
    expect(rig.get('B3')).toBe(3)
  })

  it('leaves the workbook, the undo stack and the command log untouched after 1,000 evaluations', async () => {
    rig = createRig()
    await rig.set({ A1: 1000, A2: 0.05, A3: 12, B1: '=A1*(1+A2)^A3', B2: '=PMT(A2/12,A3*12,-A1)', B3: '=B1-B2*A3' })
    await rig.set({ A1: 2000 })
    const undo = rig.injector.get(IUndoRedoService)
    const commands = rig.injector.get(ICommandService)
    const before = JSON.stringify(rig.engine.snapshot())
    const topBefore = undo.pitchTopUndoElement()
    expect(topBefore).toBeTruthy()
    const mutations: string[] = []
    const listener = commands.onCommandExecuted((command) => { if (command.type === CommandType.MUTATION) mutations.push(command.id) })

    const { values } = await rig.service.evaluator(UNIT).evaluateBatch(
      [at('A1'), at('A2')],
      Array.from({ length: 1000 }, (_, i) => [1000 + i, 0.01 + i / 10000]),
      [at('B1'), at('B2'), at('B3')],
    )
    listener.dispose()

    expect(values).toHaveLength(1000)
    expect(values[999][0]).toBeCloseTo(1999 * (1 + 0.1099) ** 12, 6)
    expect(JSON.stringify(rig.engine.snapshot())).toBe(before)
    expect(undo.pitchTopUndoElement()).toBe(topBefore)
    expect(mutations).toEqual([])
    expect(rig.get('B1')).toBeCloseTo(2000 * 1.05 ** 12, 8)
    // And the engine still calculates real edits correctly afterwards.
    await rig.set({ A3: 1 })
    expect(rig.get('B1')).toBeCloseTo(2100, 8)
    await rig.engine.univerAPI.undo()
    await rig.engine.set({})
    expect(rig.get('B1')).toBeCloseTo(2000 * 1.05 ** 12, 8)
  })

  it('measures evaluations per second on a small model', async () => {
    rig = createRig()
    await rig.set({ A1: 300000, A2: 0.05, A3: 30, B1: '=PMT(A2/12,A3*12,-A1)', B2: '=B1*A3*12', B3: '=B2-A1', B4: '=B3/A1' })
    const evaluator = rig.service.evaluator(UNIT)
    await evaluator.evaluate(new Map([[at('A2'), 0.04]]), [at('B4')])
    const count = 2000
    const started = performance.now()
    const { values } = await evaluator.evaluateBatch([at('A2')], Array.from({ length: count }, (_, i) => [0.01 + i / 100000]), [at('B4')])
    const perSecond = count / ((performance.now() - started) / 1000)
    console.info(`[what-if] small model: ${Math.round(perSecond)} evaluations per second`)
    expect(values).toHaveLength(count)
    expect(perSecond).toBeGreaterThan(200)
  })

  // Slow to set up (the engine takes ~10 s to build 50,000 chained formulas): run with WHATIF_BENCH=1.
  it.runIf(process.env.WHATIF_BENCH)('measures evaluations per second on a 50,000-formula model', async () => {
    rig = createRig({ id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 50010, columnCount: 20 } } })
    const cells: Record<string, CellValue> = { A1: 1, C1: 5, D1: '=C1*2', E1: '=D1+A50000' }
    for (let i = 2; i <= 50000; i++) cells[`A${i}`] = `=A${i - 1}+1`
    await rig.set(cells)
    const evaluator = rig.service.evaluator(UNIT)
    const time = async (label: string, input: CellRef, target: CellRef, count: number) => {
      const first = performance.now()
      await evaluator.evaluate(new Map([[input, 1]]), [target])
      const firstMs = performance.now() - first
      const started = performance.now()
      await evaluator.evaluateBatch([input], Array.from({ length: count }, (_, i) => [i]), [target])
      const perSecond = count / ((performance.now() - started) / 1000)
      console.info(`[what-if] 50,000 formulas, ${label}: first evaluation ${Math.round(firstMs)} ms, then ${perSecond.toFixed(1)} evaluations per second`)
    }
    await time('input feeding 2 formulas', at('C1'), at('E1'), 2000)
    await time('input feeding all 50,000', at('A1'), at('A50000'), 5)
  }, 300_000)
})
