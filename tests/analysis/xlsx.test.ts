/**
 * Solver models in .xlsx: written as the hidden sheet-level solver_* names
 * Excel's Solver add-in reads, and read back from them (including names as an
 * Excel-authored file has them, with no app resource at all).
 */
import { describe, expect, it } from 'vitest'
import { emptyModel, modelToNames, namesToModel, type SolverModel } from '../../src/analysis/solver/model'
import { exportWorkbook, hasOpenpyxl, importBytes, openpyxl, readParts } from '../io/helpers'

const model: SolverModel = {
  ...emptyModel(),
  objective: '$F$9',
  goal: 'min',
  variables: '$B$2:$D$2,$B$12',
  constraints: [
    { left: '$F$3:$F$7', relation: '<=', right: '$E$3:$E$7' },
    { left: '$B$2', relation: '>=', right: '10' },
    { left: '$B$2:$D$2', relation: 'int', right: '' },
    { left: '$B$12', relation: 'bin', right: '' },
  ],
  nonNegative: true,
  method: 'simplex',
  options: { ...emptyModel().options, precision: 0.0001, integerOptimality: 5, maxTime: 100, multistart: true, population: 50, seed: 7 },
}

const workbook = (resources: Array<{ name: string; data: string }>) => ({
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: { id: 's1', name: 'Notes', cellData: { 0: { 0: { v: 'x' } } } },
    s2: { id: 's2', name: 'Product Mix', cellData: { 0: { 0: { v: 1 } } } },
  },
  resources,
})

describe('Solver models in .xlsx', () => {
  it('map to and from Excel\'s names', () => {
    const names = modelToNames(model, 'Product Mix')
    const get = (name: string) => names.find((n) => n.name === name)?.formula
    expect(get('solver_opt')).toBe("'Product Mix'!$F$9")
    expect(get('solver_adj')).toBe("'Product Mix'!$B$2:$D$2,'Product Mix'!$B$12")
    expect(get('solver_typ')).toBe('2')
    expect(get('solver_num')).toBe('4')
    expect([get('solver_lhs1'), get('solver_rel1'), get('solver_rhs1')]).toEqual(["'Product Mix'!$F$3:$F$7", '1', "'Product Mix'!$E$3:$E$7"])
    expect([get('solver_rel2'), get('solver_rhs2')]).toEqual(['3', '10'])
    expect([get('solver_rel3'), get('solver_rhs3')]).toEqual(['4', '"integer"'])
    expect([get('solver_rel4'), get('solver_rhs4')]).toEqual(['5', '"binary"'])
    expect(get('solver_eng')).toBe('2')
    expect(get('solver_tol')).toBe('0.05')
    expect(get('solver_tim')).toBe('100')
    expect(get('solver_itr')).toBe('2147483647')
    const back = namesToModel(Object.fromEntries(names.map((n) => [n.name.replace('solver_', ''), n.formula])), 'Product Mix')
    expect(back).toEqual(model)
  })

  it('export as hidden sheet-level names and import back into the Solver resource', async () => {
    const bytes = await exportWorkbook(workbook([{ name: 'SHEET_SOLVER_PLUGIN', data: JSON.stringify({ version: 1, models: { s2: model } }) }]))
    const xml = await (await readParts(bytes)).text('xl/workbook.xml')
    expect(xml).toContain('<definedName name="solver_adj" localSheetId="1" hidden="1">\'Product Mix\'!$B$2:$D$2,\'Product Mix\'!$B$12</definedName>')
    expect(xml).toContain('<definedName name="solver_opt" localSheetId="1" hidden="1">\'Product Mix\'!$F$9</definedName>')
    expect(xml).toContain('<definedName name="solver_rhs3" localSheetId="1" hidden="1">"integer"</definedName>')
    const imported = await importBytes('again.xlsx', bytes)
    const state = imported.resource<{ models: Record<string, SolverModel> }>('SHEET_SOLVER_PLUGIN')
    const sheetId = imported.sheet('Product Mix').id!
    expect(state?.models[sheetId]).toEqual(model)
    // The solver_ names do not also appear as ordinary names.
    const names = Object.values(imported.resource<Record<string, { name: string }>>('SHEET_DEFINED_NAME_PLUGIN') ?? {})
    expect(names.some((n) => n.name.startsWith('solver_'))).toBe(false)
  })

  it('reads a model from names as Excel writes them', async () => {
    // What an Excel-authored file holds: sheet-level hidden names and nothing else.
    const excelNames: Record<string, { id: string; name: string; formulaOrRefString: string; localSheetId: string; hidden: boolean }> = {}
    const add = (name: string, formula: string) => { excelNames[name] = { id: name, name, formulaOrRefString: formula, localSheetId: 's1', hidden: true } }
    add('solver_adj', 'Notes!$B$4:$C$4')
    add('solver_opt', 'Notes!$D$6')
    add('solver_typ', '=1')
    add('solver_val', '=0')
    add('solver_num', '=2')
    add('solver_lhs1', 'Notes!$D$8:$D$9')
    add('solver_rel1', '=1')
    add('solver_rhs1', 'Notes!$F$8:$F$9')
    add('solver_lhs2', 'Notes!$B$4:$C$4')
    add('solver_rel2', '=4')
    add('solver_rhs2', '="integer"')
    add('solver_eng', '=1')
    add('solver_neg', '=1')
    add('solver_pre', '=0.000001')
    add('solver_msl', '=2')
    const bytes = await exportWorkbook(workbook([{ name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify(excelNames) }]))
    const imported = await importBytes('excel.xlsx', bytes)
    const state = imported.resource<{ models: Record<string, SolverModel> }>('SHEET_SOLVER_PLUGIN')
    const loaded = state?.models[imported.sheet('Notes').id!]
    expect(loaded).toMatchObject({
      objective: '$D$6', goal: 'max', variables: '$B$4:$C$4', method: 'grg', nonNegative: true,
      constraints: [{ left: '$D$8:$D$9', relation: '<=', right: '$F$8:$F$9' }, { left: '$B$4:$C$4', relation: 'int', right: '' }],
    })
    expect(imported.report.items.some((item) => item.part === 'Solver')).toBe(true)
  })

  it.skipIf(!hasOpenpyxl)('are hidden sheet-level names to openpyxl', async () => {
    const bytes = await exportWorkbook(workbook([{ name: 'SHEET_SOLVER_PLUGIN', data: JSON.stringify({ version: 1, models: { s2: model } }) }]))
    const result = openpyxl<Record<string, string>>(bytes, [
      'wb = openpyxl.load_workbook(path)',
      'names = wb["Product Mix"].defined_names',
      'print(json.dumps({n: d.attr_text for n, d in names.items() if n.startswith("solver_")} | {"hidden": str(names["solver_opt"].hidden)}))',
    ].join('\n'))
    expect(result.solver_opt).toBe("'Product Mix'!$F$9")
    expect(result.solver_eng).toBe('2')
    expect(result.hidden).toBe('True')
  })
})
