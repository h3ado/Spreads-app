import { afterEach, describe, expect, it } from 'vitest'
import { goalSeekProblem, goalSeekStatus } from '../../src/whatif/goalseek'
import { WhatIfError } from '../../src/whatif/service'
import { at, createRig, type Rig } from './helpers'

let rig: Rig

afterEach(() => rig?.dispose())

const seek = (setCell: string, toValue: number, changingCell: string) => rig.service.goalSeek({ setCell: at(setCell), toValue, changingCell: at(changingCell) })

describe('goal seek on the formula engine', () => {
  it('solves the interest rate that gives a target loan payment', async () => {
    rig = createRig()
    await rig.set({ B1: 300000, B2: 360, B3: 0.05, B5: '=PMT(B3/12,B2,-B1)' })
    expect(rig.get('B5')).toBeCloseTo(1610.46, 2)
    const result = await seek('B5', 1500, 'B3')
    expect(result.found).toBe(true)
    expect(result.precise).toBe(true)
    expect(result.result).toBeCloseTo(1500, 6)
    // Independent check: the payment formula at the found rate.
    const r = result.value / 12
    expect(300000 * r / (1 - (1 + r) ** -360)).toBeCloseTo(1500, 6)
    expect(result.value).toBeCloseTo(0.0438, 3)
    expect(goalSeekStatus('B5', result)).toBe('Goal Seeking with Cell B5 found a solution.')
    // Nothing was written: keeping the answer is a separate, explicit step.
    expect(rig.get('B3')).toBe(0.05)
    expect(rig.get('B5')).toBeCloseTo(1610.46, 2)
  })

  it('keeps the answer as one undoable edit', async () => {
    rig = createRig()
    await rig.set({ B1: 300000, B2: 360, B3: 0.05, B5: '=PMT(B3/12,B2,-B1)' })
    const result = await seek('B5', 1500, 'B3')
    expect(rig.service.applyGoalSeek(at('B3'), result.value)).toBe(true)
    await rig.engine.set({})
    expect(rig.get('B3')).toBe(result.value)
    expect(rig.get('B5')).toBeCloseTo(1500, 6)
    await rig.engine.univerAPI.undo()
    await rig.engine.set({})
    expect(rig.get('B3')).toBe(0.05)
    expect(rig.get('B5')).toBeCloseTo(1610.46, 2)
  })

  it('finds break-even units', async () => {
    rig = createRig()
    // price, variable cost, fixed cost, units -> profit
    await rig.set({ B1: 25, B2: 10, B3: 45000, B4: 100, B6: '=B4*(B1-B2)-B3' })
    const result = await seek('B6', 0, 'B4')
    expect(result.found).toBe(true)
    expect(result.value).toBeCloseTo(3000, 6)
    expect(result.result).toBeCloseTo(0, 6)
  })

  it('finds the discount rate that makes NPV zero', async () => {
    rig = createRig()
    await rig.set({ A1: -1000, A2: 300, A3: 420, A4: 680, B1: 0.1, B2: '=A1+NPV(B1,A2:A4)', B3: '=IRR(A1:A4)' })
    const result = await seek('B2', 0, 'B1')
    expect(result.found).toBe(true)
    expect(result.value).toBeCloseTo(rig.get('B3') as number, 7)
    expect(result.result).toBeCloseTo(0, 6)
  })

  it('finds the root nearest the starting value when there are two', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1^2-5*A1' })
    // x^2 - 5x = 6 at x = -1 and x = 6.
    expect((await seek('B1', 6, 'A1')).value).toBeCloseTo(-1, 7)
    await rig.set({ A1: 4 })
    expect((await seek('B1', 6, 'A1')).value).toBeCloseTo(6, 7)
  })

  it('gets across a discontinuity', async () => {
    rig = createRig()
    // Commission jumps when sales pass 10,000.
    await rig.set({ A1: 1000, B1: '=IF(A1<10000,A1*0.05,A1*0.08+500)' })
    const result = await seek('B1', 2100, 'A1')
    expect(result.found).toBe(true)
    expect(result.value).toBeCloseTo(20000, 5)
    // A commission of 600 falls in the jump (499.99.. to 1300): no input produces it.
    const gap = await seek('B1', 600, 'A1')
    expect(gap.found).toBe(false)
    expect(gap.value).toBeCloseTo(10000, 3)
  })

  it('steers around formula errors', async () => {
    rig = createRig()
    await rig.set({ A1: -4, B1: '=SQRT(A1)+LN(A1)' })
    const result = await seek('B1', 5, 'A1')
    expect(result.found).toBe(true)
    expect(Math.sqrt(result.value) + Math.log(result.value)).toBeCloseTo(5, 7)
  })

  it('reports the closest value when the target cannot be reached', async () => {
    rig = createRig()
    await rig.set({ A1: 3, B1: '=10-(A1-2)^2' })
    const result = await seek('B1', 50, 'A1')
    expect(result.found).toBe(false)
    expect(result.value).toBeCloseTo(2, 4)
    expect(result.result).toBeCloseTo(10, 6)
    expect(result.target).toBe(50)
    expect(goalSeekStatus('B1', result)).toBe('Goal Seeking with Cell B1 may not have found a solution.')
    expect(rig.get('A1')).toBe(3)
  })

  it('solves through other sheets', async () => {
    rig = createRig()
    await rig.set({ A1: 0.2 }, 's2')
    await rig.set({ A1: 500, B1: '=A1*(1-Inputs!A1)' })
    const result = await rig.service.goalSeek({ setCell: at('B1'), toValue: 300, changingCell: at('A1', 's2') })
    expect(result.found).toBe(true)
    expect(result.value).toBeCloseTo(0.4, 8)
  })

  it('reports each trial to the caller and can be cancelled', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=EXP(A1)' })
    const trials: number[] = []
    const result = await rig.service.goalSeek({ setCell: at('B1'), toValue: 100, changingCell: at('A1') }, { onStep: (step) => { trials.push(step.value) } })
    expect(trials.length).toBe(result.iterations)
    expect(result.value).toBeCloseTo(Math.log(100), 8)
    const cancelled = rig.service.goalSeek({ setCell: at('B1'), toValue: 1e6, changingCell: at('A1') }, {
      onStep: (step) => { if (step.iteration === 3) throw new Error('cancelled by user') },
    })
    await expect(cancelled).rejects.toThrow('cancelled by user')
    expect(rig.get('A1')).toBe(1)
  })

  it('refuses requests that cannot work, with a reason', async () => {
    rig = createRig()
    await rig.set({ A1: 2, A2: 'text', A3: 7, B1: '=A1*3', B2: '=B1+1', C1: 5 })
    const reason = async (setCell: string, changingCell: string) => {
      try {
        await seek(setCell, 10, changingCell)
        return null
      } catch (error) {
        expect(error).toBeInstanceOf(WhatIfError)
        return (error as Error).message
      }
    }
    expect(await reason('C1', 'A1')).toBe('Set cell: C1 must contain a formula.')
    expect(await reason('B2', 'B1')).toBe('By changing cell: B1 must contain a value, not a formula.')
    expect(await reason('B1', 'A2')).toBe('By changing cell: A2 must contain a number.')
    expect(await reason('B1', 'A3')).toBe('B1 does not depend on A3, so changing it cannot reach the target.')
    expect(await reason('B2', 'A1')).toBeNull()
    // An empty changing cell is allowed, as in Excel: the search starts from zero.
    await rig.set({ D1: '=D2*4+2' })
    expect((await seek('D1', 22, 'D2')).value).toBeCloseTo(5, 8)
  })
})

describe('goalSeekProblem', () => {
  const ok = { setCellHasFormula: true, changingCellHasFormula: false, changingCellValue: 1, depends: true, setCellName: 'B5', changingCellName: 'B3' }
  it('accepts a well-formed request', () => {
    expect(goalSeekProblem(ok)).toBeNull()
    expect(goalSeekProblem({ ...ok, changingCellValue: null })).toBeNull()
  })
  it('names the cell at fault', () => {
    expect(goalSeekProblem({ ...ok, setCellHasFormula: false })).toContain('B5 must contain a formula')
    expect(goalSeekProblem({ ...ok, changingCellHasFormula: true })).toContain('B3 must contain a value')
    expect(goalSeekProblem({ ...ok, changingCellValue: true })).toContain('B3 must contain a number')
    expect(goalSeekProblem({ ...ok, depends: false })).toContain('B5 does not depend on B3')
  })
})
