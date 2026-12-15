import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { checkBuiltSheets } from '../../src/ai/actions'
import { dataRegion, gatherFormulaContext } from '../../src/ai/actions/context'
import { checkFormula, supportedFunctionNames } from '../../src/ai/tools/functions'
import { runReadTool, type ToolContext } from '../../src/ai/tools/read'
import { schemaOf, toolsFor, TOOLS } from '../../src/ai/tools/schemas'
import { buildSheetProblems, fixFormulaProblems, semanticProblems, validateInput } from '../../src/ai/tools/validate'
import { applyChanges, prepareChange, previewChange, settle } from '../../src/ai/tools/write'
import { ToolError } from '../../src/ai/tools/workbook'
import { createHeadlessEngine, type CellValue, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine
let ctx: ToolContext
const UNIT = 'ai-actions'

function injector(): Injector {
  return (engine.univerAPI as unknown as { _injector: Injector })._injector
}

async function put(sheetName: string, cells: Record<string, CellValue>) {
  const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheetName)!
  for (const [address, value] of Object.entries(cells)) sheet.getRange(address).setValue(value ?? '')
  await engine.set({})
}

function value(sheetName: string, address: string): unknown {
  const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName(sheetName)!
  return sheet.getRange(address).getValue()
}

beforeEach(() => {
  engine = createHeadlessEngine({
    workbook: {
      id: UNIT,
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: { id: 's1', name: 'Inputs', rowCount: 200, columnCount: 26 },
        s2: { id: 's2', name: 'Model', rowCount: 200, columnCount: 26 },
      },
    },
  })
  ctx = { univerAPI: engine.univerAPI }
  injector().get(IUniverInstanceService).focusUnit(UNIT)
})
afterEach(() => engine.dispose())

const read = async (name: Parameters<typeof runReadTool>[1], input: Record<string, unknown> = {}) => JSON.parse(await runReadTool(ctx, name, input))

describe('supported functions', () => {
  it('come from the engine, without unsupported or internal names', () => {
    const names = supportedFunctionNames(injector())
    for (const name of ['SUM', 'XLOOKUP', 'SUMIFS', 'LET', 'LAMBDA', 'FILTER', 'NPV', 'AI', 'STOCKHISTORY']) expect(names.has(name)).toBe(true)
    for (const name of ['CUBEMEMBER', 'RTD', 'PLUS', 'ANCHORARRAY', '__XLINK']) expect(names.has(name)).toBe(false)
  })

  it('a formula check finds unknown functions and syntax errors, and allows LET/LAMBDA names and defined names', () => {
    const names = supportedFunctionNames(injector())
    expect(checkFormula('=SUMIFS(C:C,A:A,"West",B:B,"Q2")', names).ok).toBe(true)
    expect(checkFormula('=SUMX(C:C)', names)).toMatchObject({ ok: false, unknown: ['SUMX'] })
    expect(checkFormula('=CUBEMEMBER("x")', names).unknown).toEqual(['CUBEMEMBER'])
    expect(checkFormula('=LET(f,LAMBDA(x,x*2),f(3))', names).ok).toBe(true)
    expect(checkFormula('=Tax(100)', names, ['Tax']).ok).toBe(true)
    expect(checkFormula('=SUM(A1', names).syntax).toBeTruthy()
  })
})

describe('validation of the new tools', () => {
  const section = (range: string, role: string, values: unknown[][]) => ({ range, role, values })

  it('build_sheet: refuses typed numbers in calculations, bad ranges, overlaps and bad names', () => {
    expect(buildSheetProblems({ sheet: 'Model', sections: [section('B2:B3', 'input', [[1], [2]]), section('C2', 'calculation', [['=B2*2']])] })).toEqual([])
    const problems = buildSheetProblems({
      sheet: 'Bad/Name',
      sections: [
        section('C2:C3', 'calculation', [['=B2*2'], [0.05]]),
        section('Model!A1', 'label', [['x']]),
        section('C3:D3', 'output', [['=1', '=2']]),
        section('E1:E2', 'input', [[1]]),
      ],
      names: [{ name: 'A1', cell: 'B2' }, { name: 'Rate', cell: 'Model!B2' }],
      column_widths: [{ column: 'B', width: 5 }],
      freeze: { rows: 1, columns: 99 },
    })
    const text = problems.join('\n')
    expect(text).toContain('sheet must be a sheet name')
    expect(text).toContain('C3 holds the constant 0.05')
    expect(text).toContain('sections[1].range')
    expect(text).toContain('overlaps sections[0]')
    expect(text).toContain('values is 1×1 but E1:E2 is 2×1')
    expect(text).toContain('names[0].name "A1" is not a valid defined name')
    expect(text).toContain('names[1].cell')
    expect(text).toContain('width must be a whole number')
    expect(text).toContain('freeze.columns')
  })

  it('build_sheet: caps the size of one call', () => {
    const rows = Array.from({ length: 101 }, () => Array.from({ length: 100 }, () => 1))
    expect(buildSheetProblems({ sheet: 'Big', sections: [section('A1:CV101', 'input', rows)] }).join()).toContain('At most 10000 cells')
  })

  it('fix_formula, freeze_panes, set_column_widths and apply_cell_style inputs', () => {
    expect(fixFormulaProblems({ cell: 'Model!C7', formula: '=A1/B1', explanation: 'Divide by the right cell.' })).toEqual([])
    expect(fixFormulaProblems({ cell: 'C7:C8', formula: 'A1', explanation: '', clear: 'A1:Z100' })).toHaveLength(4)
    expect(semanticProblems('freeze_panes', { rows: -1, columns: 2 })).toHaveLength(1)
    expect(semanticProblems('set_column_widths', { columns: [] })).toHaveLength(1)
    expect(semanticProblems('apply_cell_style', { range: 'A1', style: 'input' }, ['Input', 'Output'])).toEqual([])
    expect(semanticProblems('apply_cell_style', { range: 'A1', style: 'Sparkly' }, ['Input', 'Output'])[0]).toContain('Input, Output')
  })

  it('schemas accept well-formed inputs, and action subsets keep the bytes of the full list', () => {
    expect(validateInput({ sheet: 'M', sections: [{ range: 'A1', role: 'input', values: [[1]] }], freeze: { rows: 1, columns: 1 } }, schemaOf('build_sheet')!)).toEqual([])
    expect(validateInput({ sheet: 'M', sections: [{ range: 'A1', role: 'magic', values: [[1]] }] }, schemaOf('build_sheet')!)[0]).toContain('must be one of')
    const subset = toolsFor(['read_range', 'build_sheet'])
    expect(subset.map((t) => t.name)).toEqual(['build_sheet', 'read_range'])
    expect(JSON.stringify(subset[0])).toBe(JSON.stringify(TOOLS.find((t) => t.name === 'build_sheet')))
    expect(toolsFor(['build_sheet', 'read_range'])).toBe(subset)
  })
})

describe('summarize_model', () => {
  it('finds inputs, outputs, cross-sheet flows, names and errors on a known fixture', async () => {
    await put('Inputs', { A1: 'Assumptions', A2: 'Units', B2: 1000, A3: 'Price', B3: 25, A4: 'Cost per unit', B4: 15, A5: 'Tax rate', B5: 0.25, A7: 'Unused', B7: 99 })
    await put('Model', {
      A1: 'P&L', A2: 'Revenue', B2: '=Inputs!B2*Inputs!B3', A3: 'Costs', B3: '=Inputs!B2*Inputs!B4',
      A4: 'Profit', B4: '=B2-B3', A5: 'Tax', B5: '=B4*Inputs!B5', A6: 'Net income', B6: '=B4-B5', A8: 'Margin check', B8: '=B4/C1',
    })
    await applyChanges(ctx, [prepareChange(ctx, 'n1', 'define_name', { name: 'TaxRate', refers_to: 'Inputs!$B$5' })])
    const result = await read('summarize_model')
    expect(result.inputs.count).toBe(4)
    expect(result.inputs.blocks).toEqual([expect.objectContaining({ range: 'Inputs!B2:B5', count: 4, cells: [['B2', 'Units', 1000], ['B3', 'Price', 25], ['B4', 'Cost per unit', 15], ['B5', 'Tax rate', 0.25]] })])
    // B6 (net income) and B8 are read by nothing; B2..B5 are intermediate.
    expect(result.outputs.cells.map((o: { cells: string }) => o.cells)).toEqual(['Model!B6', 'Model!B8'])
    expect(result.outputs.cells[0]).toMatchObject({ label: 'Net income', formula: '=B4-B5', value: 7500 })
    expect(result.flows).toEqual([expect.objectContaining({ from: 'Inputs', to: 'Model', references: 5 })])
    expect(result.names).toEqual([{ name: 'TaxRate', refers_to: '=Inputs!$B$5' }])
    expect(result.errors).toEqual({ count: 1, cells: [['Model!B8', '#DIV/0!', '=B4/C1']] })
    expect(result.sheets).toEqual([
      { name: 'Inputs', used_range: 'A1:B7', formulas: 0, inputs: 4, outputs: 0 },
      { name: 'Model', used_range: 'A1:B8', formulas: 6, inputs: 0, outputs: 2 },
    ])
    // Scoped to one sheet.
    const scoped = await read('summarize_model', { sheet: 'Inputs' })
    expect(scoped.outputs.count).toBe(0)
    expect(scoped.inputs.count).toBe(4)
  })
})

describe('build_sheet', () => {
  const build = {
    sheet: 'Plan',
    sections: [
      { range: 'A1', role: 'title', values: [['Sales plan']] },
      { range: 'A3:A5', role: 'label', values: [['Units'], ['Price'], ['Growth']] },
      { range: 'B3:B5', role: 'input', values: [[100], [20], [0.1]], number_format: '#,##0.00' },
      { range: 'A7:A8', role: 'label', values: [['Revenue Y1'], ['Revenue Y2']] },
      { range: 'B7:B8', role: 'output', values: [['=B3*B4'], ['=B7*(1+GrowthRate)']], number_format: '#,##0' },
      { range: 'C7', role: 'calculation', values: [['=Inputs!B2*2']] },
    ],
    names: [{ name: 'GrowthRate', cell: 'B5', comment: 'Annual growth' }],
    column_widths: [{ column: 'A', width: 160 }, { column: 'B:C', width: 90 }],
    freeze: { rows: 2, columns: 1 },
  }

  it('creates the sheet with formulas, input colours, formats, names, widths and frozen panes as one undo step', async () => {
    await put('Inputs', { B2: 7 })
    const change = prepareChange(ctx, 'b1', 'build_sheet', build)
    expect(change.summary).toBe('Create sheet "Plan": 3 formulas, 3 inputs, 1 name')
    expect(change.lines).toContain('Name GrowthRate = Plan!$B$5')
    const [outcome] = await applyChanges(ctx, [change])
    expect(outcome.message).toBe('Applied.')
    await settle(engine.univerAPI)
    const workbook = engine.univerAPI.getActiveWorkbook()!
    const sheet = workbook.getSheetByName('Plan')!
    expect(workbook.getActiveSheet().getSheetName()).toBe('Inputs')
    expect(value('Plan', 'B7')).toBe(2000)
    expect(value('Plan', 'B8')).toBe(2200)
    expect(value('Plan', 'C7')).toBe(14)
    // Calculations are formulas, not typed numbers.
    for (const address of ['B7', 'B8', 'C7']) expect(sheet.getRange(address).getFormula()).toMatch(/^=/)
    const model = sheet.getSheet()
    expect(model.getCellStyle(2, 1)?.cl?.rgb).toBe('#0000FF')
    expect(model.getCellStyle(2, 1)?.n?.pattern).toBe('#,##0.00')
    expect(model.getCellStyle(6, 1)?.bl).toBe(1)
    expect(model.getCellStyle(6, 2)?.cl?.rgb).toBe('#008000')
    expect(model.getColumnWidth(0)).toBe(160)
    expect(model.getColumnWidth(2)).toBe(90)
    expect(model.getFreeze()).toMatchObject({ xSplit: 1, ySplit: 2 })
    expect(workbook.getDefinedName('GrowthRate')?.getFormulaOrRefString()).toBe('=Plan!$B$5')
    // One undo removes the whole build.
    await engine.univerAPI.undo()
    await engine.set({})
    expect(workbook.getSheetByName('Plan')).toBeNull()
    expect(workbook.getDefinedName('GrowthRate')).toBeNull()
  })

  it('refuses functions the engine does not calculate, and names that are function names', () => {
    expect(() => prepareChange(ctx, 'b2', 'build_sheet', { sheet: 'X', sections: [{ range: 'A1', role: 'calculation', values: [['=SUMX(1,2)']] }] })).toThrow(/SUMX/)
    expect(() => prepareChange(ctx, 'b3', 'build_sheet', { sheet: 'X', sections: [{ range: 'A1', role: 'input', values: [[1]] }], names: [{ name: 'Growth', cell: 'A1' }] })).toThrow(/GROWTH function/)
  })

  it('builds formulas that refer to a sheet created by another build in the same proposal', async () => {
    const model = prepareChange(ctx, 'm', 'build_sheet', { sheet: 'Calc', sections: [{ range: 'A1', role: 'output', values: [['=Assumptions!A1*3']] }] })
    const inputs = prepareChange(ctx, 'i', 'build_sheet', { sheet: 'Assumptions', sections: [{ range: 'A1', role: 'input', values: [[5]] }] })
    await applyChanges(ctx, [model, inputs])
    await settle(engine.univerAPI)
    expect(value('Calc', 'A1')).toBe(15)
  })
})

describe('fix_formula preview', () => {
  it('#DIV/0!: the new value and the dependents\' new values, before anything is written', async () => {
    await put('Model', { A1: 100, B1: 0, B2: 4, C1: '=A1/B1', D1: '=C1*2', E1: '=D1+1' })
    expect(value('Model', 'C1')).toBe('#DIV/0!')
    const change = prepareChange(ctx, 'f1', 'fix_formula', { cell: 'Model!C1', formula: '=A1/B2', explanation: 'Divide by B2, the count.' })
    await previewChange(ctx, change)
    expect(change.values).toEqual([
      { address: 'C1', before: '#DIV/0!', after: '25', kind: 'cell' },
      { address: 'D1', before: '#DIV/0!', after: '50', kind: 'dependent' },
      { address: 'E1', before: '#DIV/0!', after: '51', kind: 'dependent' },
    ])
    // Nothing was written.
    expect(engine.univerAPI.getActiveWorkbook()!.getSheetByName('Model')!.getRange('C1').getFormula()).toBe('=A1/B1')
    expect(value('Model', 'D1')).toBe('#DIV/0!')
    await applyChanges(ctx, [change])
    await settle(engine.univerAPI)
    expect(value('Model', 'E1')).toBe(51)
  })

  it('#N/A from XLOOKUP with a missing key', async () => {
    await put('Model', { A1: 'North', B1: 10, A2: 'South', B2: 20, D1: 'West', E1: '=XLOOKUP(D1,A1:A2,B1:B2)' })
    expect(value('Model', 'E1')).toBe('#N/A')
    const change = prepareChange(ctx, 'f2', 'fix_formula', { cell: 'Model!E1', formula: '=XLOOKUP(D1,A1:A2,B1:B2,0)', explanation: 'West is not in the list; show 0.' })
    await previewChange(ctx, change)
    expect(change.values?.[0]).toEqual({ address: 'E1', before: '#N/A', after: '0', kind: 'cell' })
  })

  it('#SPILL!: the spill area\'s values, with the blocking cell emptied', async () => {
    await put('Model', { A1: 1, A2: 2, A3: 3, C1: '=A1:A3*10', C2: 'blocker' })
    expect(value('Model', 'C1')).toBe('#SPILL!')
    const change = prepareChange(ctx, 'f3', 'fix_formula', { cell: 'Model!C1', formula: '=A1:A3*10', clear: 'C2', explanation: 'C2 blocks the spill; empty it.' })
    expect(change.cells).toContainEqual({ address: 'C2', before: 'blocker', after: '' })
    await previewChange(ctx, change)
    expect(change.values).toEqual([
      { address: 'C1', before: '#SPILL!', after: '10', kind: 'cell' },
      { address: 'C2', before: 'blocker', after: '20', kind: 'spill' },
      { address: 'C3', before: '', after: '30', kind: 'spill' },
    ])
    await applyChanges(ctx, [change])
    await settle(engine.univerAPI)
    expect(['C1', 'C2', 'C3'].map((a) => value('Model', a))).toEqual([10, 20, 30])
  })

  it('refuses a fix with an unknown function', () => {
    expect(() => prepareChange(ctx, 'f4', 'fix_formula', { cell: 'C1', formula: '=DIVIDE(A1,B1)', explanation: 'x' })).toThrow(ToolError)
  })
})

describe('layout tools', () => {
  it('set_column_widths, freeze_panes and apply_cell_style apply as one undo step', async () => {
    await put('Model', { A1: 'Header', A2: 5 })
    const changes = [
      prepareChange(ctx, 'w', 'set_column_widths', { sheet: 'Model', columns: [{ column: 'A:B', width: 150 }] }),
      prepareChange(ctx, 'f', 'freeze_panes', { sheet: 'Model', rows: 1, columns: 0 }),
      prepareChange(ctx, 's', 'apply_cell_style', { range: 'Model!A2', style: 'input' }),
    ]
    expect(changes[2].summary).toBe('Apply the "Input" cell style to Model!A2:A2')
    const outcomes = await applyChanges(ctx, changes)
    expect(outcomes.every((o) => o.ok)).toBe(true)
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName('Model')!.getSheet()
    expect(sheet.getColumnWidth(1)).toBe(150)
    expect(sheet.getFreeze()).toMatchObject({ ySplit: 1, xSplit: 0 })
    expect(sheet.getCellStyle(1, 0)?.bg?.rgb).toBeTruthy()
    engine.univerAPI.undo()
    await engine.set({})
    expect(sheet.getColumnWidth(1)).not.toBe(150)
    expect(sheet.getFreeze()?.ySplit ?? 0).toBe(0)
  })
})

describe('model check after a build', () => {
  it('reports hard-coded numbers in the built sheets', async () => {
    const change = prepareChange(ctx, 'b', 'build_sheet', {
      sheet: 'Calc',
      sections: [
        { range: 'A1:A2', role: 'input', values: [[100], [4]] },
        { range: 'B1:B2', role: 'calculation', values: [['=A1*1.07'], ['=A1/A2']] },
      ],
    })
    await applyChanges(ctx, [change])
    await settle(engine.univerAPI)
    const report = await checkBuiltSheets(ctx, [change])
    expect(report!.ok).toBe(false)
    const check = report!.result.model_check as { issues: number; findings: Array<{ cell: string; rule: string }> }
    expect(check.findings).toContainEqual(expect.objectContaining({ cell: 'Calc!B1', rule: 'Hard-coded number in formula' }))
    expect(report!.label).toMatch(/^Model check: \d+ issues? \(/)
  })
})

describe('formula context', () => {
  it('describes the data block next to the target, not other blocks on the sheet', async () => {
    await put('Model', {
      A1: 'Other', B1: 'Block', A2: 1, B2: 2,
      A12: 'Region', B12: 'Quarter', C12: 'Sales', A13: 'West', B13: 'Q1', C13: 100, A14: 'East', B14: 'Q2', C14: 70,
    })
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetByName('Model')!
    expect(dataRegion(sheet, 11, 4)).toEqual({ startRow: 11, endRow: 13, startColumn: 0, endColumn: 2 })
    const context = JSON.parse(gatherFormulaContext(ctx, { sheet, row: 11, column: 4 }).replace(/<\/?sheet_context>/g, ''))
    expect(context.header_row).toBe(12)
    expect(context.columns).toEqual([
      { column: 'A', header: 'Region', data: 'A13:A14', type: 'string', first_values: ['West', 'East'] },
      { column: 'B', header: 'Quarter', data: 'B13:B14', type: 'string', first_values: ['Q1', 'Q2'] },
      { column: 'C', header: 'Sales', data: 'C13:C14', type: 'number', first_values: [100, 70] },
    ])
  })
})
