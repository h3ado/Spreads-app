/**
 * Solver on a real workbook: the formula engine runs headless and every trial
 * point goes through the scratch evaluator, as in the app. Covers the
 * product-mix LP with its three reports, keeping a solution as one undo step,
 * GRG on sheet formulas, integer models, Excel's messages, the stored model,
 * and Save/Load Model.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { emptyModel, type SolverModel } from '../../src/analysis/solver/model'
import { SolverStatus } from '../../src/analysis/solver/problem'
import { SOLVER_RESOURCE } from '../../src/analysis/store'
import { AnalysisError } from '../../src/analysis/workbook'
import { type AnalysisRig, createAnalysisRig } from './helpers'

let rig: AnalysisRig
afterEach(() => rig?.dispose())

/** Excel's Solver sample "Product Mix", with linear profits. */
async function productMixSheet() {
  rig = createAnalysisRig()
  await rig.set({
    B1: 'TV set', C1: 'Stereo', D1: 'Speaker', E1: 'Inventory', F1: 'Number Used',
    A2: 'Number to Build', B2: 100, C2: 100, D2: 100,
    A3: 'Chassis', B3: 1, C3: 1, D3: 0, E3: 450, F3: '=SUMPRODUCT($B$2:$D$2,B3:D3)',
    A4: 'Picture Tube', B4: 1, C4: 0, D4: 0, E4: 250, F4: '=SUMPRODUCT($B$2:$D$2,B4:D4)',
    A5: 'Speaker Cone', B5: 2, C5: 2, D5: 1, E5: 800, F5: '=SUMPRODUCT($B$2:$D$2,B5:D5)',
    A6: 'Power Supply', B6: 1, C6: 1, D6: 0, E6: 450, F6: '=SUMPRODUCT($B$2:$D$2,B6:D6)',
    A7: 'Electronics', B7: 2, C7: 1, D7: 1, E7: 600, F7: '=SUMPRODUCT($B$2:$D$2,B7:D7)',
    A8: 'Profit per Unit', B8: 75, C8: 50, D8: 35,
    A9: 'Total Profit', F9: '=SUMPRODUCT(B2:D2,B8:D8)',
  })
}

const productMixModel = (): SolverModel => ({
  ...emptyModel(),
  objective: '$F$9',
  goal: 'max',
  variables: '$B$2:$D$2',
  constraints: [{ left: '$F$3:$F$7', relation: '<=', right: '$E$3:$E$7' }],
  method: 'simplex',
})

const findRow = (rows: unknown[][], text: string) => rows.find((row) => row.includes(text))

describe('Solver on a workbook', () => {
  it('solves the product mix with Simplex LP without touching the sheet until kept', async () => {
    await productMixSheet()
    expect(rig.get('F9')).toBe(16000)
    const outcome = await rig.solver.solve(productMixModel())
    expect(outcome.result.status).toBe(SolverStatus.Optimal)
    expect(outcome.message).toBe('Solver found a solution.  All Constraints and optimality conditions are satisfied.')
    expect(outcome.detail).toMatch(/global optimal solution/)
    expect(outcome.result.x.map((v) => Math.round(v * 1e9) / 1e9)).toEqual([200, 200, 0])
    expect(outcome.final.get('s1!8,5')).toBeCloseTo(25000, 6)
    // Trial values never reached the workbook.
    expect(rig.get('B2')).toBe(100)
    expect(rig.get('F9')).toBe(16000)
    expect(outcome.reports).toEqual(['answer', 'sensitivity', 'limits'])
  })

  it('keeps the solution as one undo step, together with the model', async () => {
    await productMixSheet()
    const outcome = await rig.solver.solve(productMixModel())
    expect(rig.solver.keep(outcome)).toBe(true)
    await rig.engine.set({})
    expect([rig.get('B2'), rig.get('C2'), rig.get('D2')]).toEqual([200, 200, 0])
    expect(rig.get('F9')).toBe(25000)
    expect(rig.solver.model('s1').objective).toBe('$F$9')
    await rig.engine.univerAPI.undo()
    await rig.engine.set({})
    expect([rig.get('B2'), rig.get('C2'), rig.get('D2')]).toEqual([100, 100, 100])
    expect(rig.get('F9')).toBe(16000)
    expect(rig.solver.model('s1').objective).toBe('')
    await rig.engine.univerAPI.redo()
    await rig.engine.set({})
    expect(rig.get('B2')).toBe(200)
  })

  it('writes the Answer, Sensitivity and Limits reports in Excel\'s layout', async () => {
    await productMixSheet()
    const outcome = await rig.solver.solve(productMixModel())
    const ids = await rig.solver.reports(outcome, ['answer', 'sensitivity', 'limits'])
    expect(ids).toHaveLength(3)
    const sheets = rig.engine.univerAPI.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName())
    // In front of the model's sheet, as Excel places them.
    expect(sheets).toEqual(['Answer Report 1', 'Sensitivity Report 1', 'Limits Report 1', 'Model'])

    const answer = rig.sheetValues('Answer Report 1')
    expect(answer[0][0]).toBe('Microsoft Excel 16.0 Answer Report')
    expect(answer[1][0]).toBe('Worksheet: [Book1]Model')
    expect(String(answer[2][0])).toMatch(/^Report Created: \d+\/\d+\/\d{4} \d+:\d\d:\d\d [AP]M$/)
    expect(answer[3][0]).toBe('Result: Solver found a solution.  All Constraints and optimality conditions are satisfied.')
    expect(answer[5][1]).toBe('Engine: Simplex LP')
    expect(findRow(answer, 'Objective Cell (Max)')).toBeTruthy()
    expect(findRow(answer, '$F$9')!.slice(1, 5)).toEqual(['$F$9', 'Total Profit Number Used', 16000, 25000])
    expect(findRow(answer, '$D$2')!.slice(1, 6)).toEqual(['$D$2', 'Number to Build Speaker', 100, 0, 'Contin'])
    expect(findRow(answer, '$F$3')!.slice(1, 7)).toEqual(['$F$3', 'Chassis Number Used', 400, '$F$3<=$E$3', 'Not Binding', 50])
    expect(findRow(answer, '$F$5')!.slice(1, 7)).toEqual(['$F$5', 'Speaker Cone Number Used', 800, '$F$5<=$E$5', 'Binding', 0])

    const sensitivity = rig.sheetValues('Sensitivity Report 1')
    expect(sensitivity[0][0]).toBe('Microsoft Excel 16.0 Sensitivity Report')
    const header = sensitivity.findIndex((row) => row[1] === 'Cell' && row[5] === 'Coefficient')
    expect(sensitivity[header - 1].slice(1, 8)).toEqual([null, null, 'Final', 'Reduced', 'Objective', 'Allowable', 'Allowable'])
    expect(sensitivity[header].slice(1, 8)).toEqual(['Cell', 'Name', 'Value', 'Cost', 'Coefficient', 'Increase', 'Decrease'])
    const speakers = findRow(sensitivity, '$D$2')!
    expect(speakers[3]).toBe(0)
    expect(speakers[4]).toBeCloseTo(-2.5, 9)
    expect(speakers[5]).toBe(35)
    expect(speakers[6]).toBeCloseTo(2.5, 9)
    expect(speakers[7]).toBe(1e30)
    const tv = findRow(sensitivity, '$B$2')!
    expect([tv[6], tv[7]].map((v) => Math.round((v as number) * 1e6) / 1e6)).toEqual([25, 5])
    const cones = findRow(sensitivity, '$F$5')!
    expect(cones.slice(1, 4)).toEqual(['$F$5', 'Speaker Cone Number Used', 800])
    expect([cones[4], cones[5], cones[6], cones[7]].map((v) => Math.round((v as number) * 1e6) / 1e6)).toEqual([12.5, 800, 100, 100])
    const chassis = findRow(sensitivity, '$F$3')!
    expect([chassis[4], chassis[5], chassis[6], chassis[7]]).toEqual([0, 450, 1e30, 50])

    const limits = rig.sheetValues('Limits Report 1')
    expect(limits[0][0]).toBe('Microsoft Excel 16.0 Limits Report')
    expect(findRow(limits, '$F$9')!.slice(1, 4)).toEqual(['$F$9', 'Total Profit Number Used', 25000])
    const tvLimits = findRow(limits, '$B$2')!
    expect(tvLimits.slice(3, 8).map((v) => Math.round((v as number) * 1e6) / 1e6)).toEqual([200, 0, 10000, 200, 25000])
  })

  it('refuses a nonlinear model with Excel\'s linearity message', async () => {
    rig = createAnalysisRig()
    await rig.set({ A1: 2, A2: 3, A3: '=A1*A2', A4: '=A1+A2' })
    const outcome = await rig.solver.solve({ ...emptyModel(), objective: 'A3', variables: 'A1:A2', constraints: [{ left: 'A4', relation: '<=', right: '10' }], method: 'simplex' })
    expect(outcome.result.status).toBe(SolverStatus.NotLinear)
    expect(outcome.message).toBe('The linearity conditions required by this LP Solver are not satisfied.')
    expect(outcome.reports).toEqual([])
  })

  it('reports infeasible and unbounded models', async () => {
    rig = createAnalysisRig()
    await rig.set({ A1: 1, A2: 1, A3: '=A1+A2' })
    const base = { ...emptyModel(), objective: 'A3', variables: 'A1:A2', method: 'simplex' as const }
    const infeasible = await rig.solver.solve({ ...base, constraints: [{ left: 'A3', relation: '<=', right: '1' }, { left: 'A3', relation: '>=', right: '2' }] })
    expect(infeasible.message).toBe('Solver could not find a feasible solution.')
    const unbounded = await rig.solver.solve(base)
    expect(unbounded.message).toBe('The Objective Cell values do not converge.')
  })

  it('solves a binary knapsack on the sheet', async () => {
    rig = createAnalysisRig()
    await rig.set({
      A1: 10, B1: 13, C1: 7, D1: 8, E1: 9, // values
      A2: 5, B2: 6, C2: 3, D2: 4, E2: 4, // weights
      A3: 0, B3: 0, C3: 0, D3: 0, E3: 0, // take?
      F1: '=SUMPRODUCT(A1:E1,A3:E3)', F2: '=SUMPRODUCT(A2:E2,A3:E3)', G2: 12,
    })
    const outcome = await rig.solver.solve({
      ...emptyModel(), objective: 'F1', variables: 'A3:E3', method: 'simplex',
      constraints: [{ left: 'F2', relation: '<=', right: 'G2' }, { left: 'A3:E3', relation: 'bin', right: '' }],
      options: { ...emptyModel().options, integerOptimality: 0 },
    })
    expect(outcome.result.status).toBe(SolverStatus.Optimal)
    expect(outcome.final.get('s1!0,5')).toBe(26)
    // No sensitivity or limits for integer models, as in Excel.
    expect(outcome.reports).toEqual(['answer'])
    rig.solver.keep(outcome)
    await rig.engine.set({})
    expect(['A3', 'B3', 'C3', 'D3', 'E3'].map((a) => rig.get(a)).every((v) => v === 0 || v === 1)).toBe(true)
    const [answer] = await rig.solver.reports(outcome, ['answer'])
    expect(answer).toBeTruthy()
    const rows = rig.sheetValues('Answer Report 1')
    expect(findRow(rows, '$A$3')!.slice(5, 6)).toEqual(['Binary'])
    expect(findRow(rows, '$A$3=Binary')).toBeTruthy()
  })

  it('minimises the Rosenbrock function written as a formula, with GRG Nonlinear', async () => {
    rig = createAnalysisRig()
    await rig.set({ A1: 'x', B1: -1.2, A2: 'y', B2: 1, A3: 'f', B3: '=(1-B1)^2+100*(B2-B1^2)^2' })
    const outcome = await rig.solver.solve({ ...emptyModel(), objective: 'B3', goal: 'min', variables: 'B1:B2', nonNegative: false, method: 'grg' })
    expect(outcome.result.status).toBe(SolverStatus.Optimal)
    expect(outcome.result.x[0]).toBeCloseTo(1, 4)
    expect(outcome.result.x[1]).toBeCloseTo(1, 4)
    expect(outcome.reports).toEqual(['answer', 'sensitivity', 'limits'])
    const ids = await rig.solver.reports(outcome, ['sensitivity'])
    expect(ids).toHaveLength(1)
    const rows = rig.sheetValues('Sensitivity Report 1')
    expect(rows.some((row) => row.includes('Gradient'))).toBe(true)
    expect(rows.some((row) => row.includes('Multiplier'))).toBe(true)
  })

  it('solves a constrained portfolio with GRG and reports Lagrange multipliers', async () => {
    rig = createAnalysisRig()
    await rig.set({
      A1: 0.04, B1: 0.006, C1: 0.0024,
      A2: 0.006, B2: 0.09, C2: 0.0108,
      A3: 0.0024, B3: 0.0108, C3: 0.0144,
      A5: 0.1, B5: 0.15, C5: 0.06,
      A7: 0.333, B7: 0.333, C7: 0.334,
      E1: 'Variance', F1: '=MMULT(A7:C7,MMULT(A1:C3,TRANSPOSE(A7:C7)))',
      E2: 'Return', F2: '=SUMPRODUCT(A5:C5,A7:C7)',
      E3: 'Total', F3: '=SUM(A7:C7)',
    })
    const outcome = await rig.solver.solve({
      ...emptyModel(), objective: 'F1', goal: 'min', variables: 'A7:C7', method: 'grg',
      constraints: [{ left: 'F3', relation: '=', right: '1' }, { left: 'F2', relation: '>=', right: '0.09' }],
    })
    expect([SolverStatus.Optimal, SolverStatus.Converged]).toContain(outcome.result.status)
    ;[0.34029850746268653, 0.18208955223880594, 0.4776119402985075].forEach((w, i) => expect(outcome.result.x[i]).toBeCloseTo(w, 3))
    expect(outcome.final.get('s1!0,5') as number).toBeCloseTo(0.01430328358208955, 6)
  })

  it('refuses AllDifferent with Simplex LP and checks the model like Excel\'s dialog', async () => {
    rig = createAnalysisRig()
    await rig.set({ A1: 1, A2: 2, A3: '=A1+A2', B1: '=A1' })
    const base = { ...emptyModel(), objective: 'A3', variables: 'A1:A2', method: 'simplex' as const }
    await expect(rig.solver.solve({ ...base, constraints: [{ left: 'A1:A2', relation: 'dif', right: '' }] })).rejects.toThrow(/cannot be used with alldifferent/)
    await expect(rig.solver.solve({ ...base, objective: 'A1' })).rejects.toThrow('Objective Cell must contain a formula.')
    await expect(rig.solver.solve({ ...base, objective: 'A3:A4' })).rejects.toThrow('Objective Cell must be a single cell on the active sheet.')
    await expect(rig.solver.solve({ ...base, variables: 'A1:B1' })).rejects.toThrow(/must not contain formulas/)
    await expect(rig.solver.solve({ ...base, constraints: [{ left: 'A3', relation: 'int', right: '' }] })).rejects.toThrow(AnalysisError)
  })

  it('stores the model per sheet in the workbook snapshot, undoably', async () => {
    rig = createAnalysisRig()
    await rig.set({ A1: 1, A2: '=A1*2' })
    const model = { ...emptyModel(), objective: '$A$2', variables: '$A$1', goal: 'min' as const }
    expect(rig.solver.saveModel(model, 's1')).toBe(true)
    expect(rig.solver.model('s1')).toEqual(model)
    const snapshot = rig.engine.univerAPI.getActiveWorkbook()!.save()
    const resource = snapshot.resources?.find((r) => r.name === SOLVER_RESOURCE)
    expect(JSON.parse(resource!.data)).toEqual({ version: 1, models: { s1: model } })
    await rig.engine.univerAPI.undo()
    expect(rig.solver.model('s1').objective).toBe('')
  })

  it('Save Model writes cells that Load Model reads back', async () => {
    await productMixSheet()
    const model = { ...productMixModel(), constraints: [...productMixModel().constraints, { left: '$B$2:$D$2', relation: 'int' as const, right: '' }] }
    const range = rig.solver.saveModelToRange(model, 'H1')
    await rig.engine.set({})
    expect(range).toBe('$H$1:$H$24')
    expect(rig.get('H1')).toBe(16000)
    expect(rig.get('H2')).toBe(3)
    expect(rig.get('H3')).toBe(true)
    const loaded = rig.solver.loadModelFromRange('H1')
    expect(loaded.objective).toBe('$F$9')
    expect(loaded.variables).toBe('$B$2:$D$2')
    expect(loaded.method).toBe('simplex')
    expect(loaded.constraints).toEqual([{ left: '$F$3:$F$7', relation: '<=', right: '$E$3:$E$7' }, { left: '$B$2:$D$2', relation: 'int', right: '' }])
    expect(loaded.options).toEqual(model.options)
  })
})
