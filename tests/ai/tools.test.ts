import { IUniverInstanceService, type Injector } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { formatRange, parseA1 } from '../../src/ai/a1'
import { MAX_READ_CELLS, runReadTool, type ToolContext } from '../../src/ai/tools/read'
import { isReadTool, isWriteTool, READ_TOOLS, schemaOf, TOOLS, WRITE_TOOLS } from '../../src/ai/tools/schemas'
import { validateInput } from '../../src/ai/tools/validate'
import { applyChanges, prepareChange, resultingValues, settle } from '../../src/ai/tools/write'
import { ToolError } from '../../src/ai/tools/workbook'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

describe('A1 references', () => {
  it('parses cells, ranges, quoted sheets and whole columns', () => {
    expect(parseA1('B2')).toEqual({ sheet: null, startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 })
    expect(parseA1("'My sheet'!C3:A1")).toEqual({ sheet: 'My sheet', startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 })
    expect(parseA1('Model!$A$1:$F$40')?.endRow).toBe(39)
    expect(parseA1('B:B')?.startRow).toBe(0)
    expect(parseA1('3:5')?.startColumn).toBe(0)
    expect(parseA1('nonsense')).toBeNull()
    expect(parseA1('A1:B2:C3')).toBeNull()
  })
  it('formats with quoting', () => {
    expect(formatRange({ sheet: 'My sheet', startRow: 0, endRow: 1, startColumn: 26, endColumn: 27 })).toBe("'My sheet'!AA1:AB2")
    expect(formatRange({ sheet: 'Model', startRow: 4, endRow: 4, startColumn: 2, endColumn: 2 })).toBe('Model!C5')
  })
})

describe('tool definitions', () => {
  it('are sorted, byte-stable and stream inputs eagerly', () => {
    const names = TOOLS.map((t) => t.name)
    expect(names).toEqual([...names].sort())
    expect(new Set(names)).toEqual(new Set([...READ_TOOLS, ...WRITE_TOOLS]))
    expect(TOOLS.every((t) => t.eager_input_streaming === true)).toBe(true)
    expect(JSON.stringify(TOOLS)).toBe(JSON.stringify(TOOLS))
    expect(Object.isFrozen(TOOLS)).toBe(true)
    expect(names.every((n) => isReadTool(n) !== isWriteTool(n))).toBe(true)
  })
  it('strict schemas close every object and stay inside the documented limits', () => {
    const strict = TOOLS.filter((t) => t.strict)
    expect(strict.length).toBeLessThanOrEqual(20)
    let optional = 0
    const walk = (schema: Record<string, any>) => {
      if (schema.type === 'object') {
        expect(schema.additionalProperties).toBe(false)
        optional += Object.keys(schema.properties ?? {}).filter((k) => !(schema.required ?? []).includes(k)).length
        Object.values(schema.properties ?? {}).forEach((child) => walk(child as Record<string, any>))
      }
      if (schema.items) walk(schema.items)
    }
    strict.forEach((t) => walk(t.input_schema as Record<string, any>))
    expect(optional).toBeLessThanOrEqual(24)
  })
  it('never offers code, network or file tools', () => {
    expect(TOOLS.some((t) => /fetch|url|http|file|exec|eval_js|script|code/.test(t.name))).toBe(false)
  })
})

describe('input validation (eager-streamed inputs)', () => {
  it('accepts a valid input', () => {
    expect(validateInput({ range: 'A1:B2', values: [[1, '=A1*2']] }, schemaOf('write_range')!)).toEqual([])
  })
  it('rejects a truncated input missing a required field', () => {
    // What a tolerant parser makes of {"range":"A1:B2","valu
    expect(validateInput({ range: 'A1:B2' }, schemaOf('write_range')!)).toContain('input.values is required')
  })
  it('rejects wrong types, unknown fields and enum values', () => {
    expect(validateInput({ range: 'A1', values: 'oops' }, schemaOf('write_range')!).length).toBeGreaterThan(0)
    expect(validateInput({ range: 'A1', values: [[{}]] }, schemaOf('write_range')!).length).toBeGreaterThan(0)
    expect(validateInput({ range: 'A1', colour: 'red' }, schemaOf('format_range')!)).toContain('input.colour is not allowed')
    expect(validateInput({ chart_type: 'pie3d', source_range: 'A1:B3' }, schemaOf('create_chart')!).length).toBe(1)
    expect(validateInput({ before_row: 2.5, count: 1 }, schemaOf('insert_rows')!).length).toBe(1)
  })
})

// ------------------------------------------------------------------ against the real engine

let engine: HeadlessEngine
let ctx: ToolContext

beforeEach(async () => {
  engine = createHeadlessEngine({
    workbook: {
      id: 'ai-tools',
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: { id: 's1', name: 'Model', rowCount: 3000, columnCount: 30 },
        s2: { id: 's2', name: 'Notes', rowCount: 100, columnCount: 10 },
      },
    },
  })
  ctx = { univerAPI: engine.univerAPI }
  // Undo acts on the focused workbook; the grid focuses it in the app, nothing does here.
  ;(engine.univerAPI as unknown as { _injector: Injector })._injector.get(IUniverInstanceService).focusUnit('ai-tools')
  await engine.set({ A1: 'Item', B1: 'Amount', A2: 'Rent', B2: 1200, A3: 'Food', B3: 300, B4: '=SUM(B2:B3)' })
})
afterEach(() => engine.dispose())

const read = async (name: Parameters<typeof runReadTool>[1], input: Record<string, unknown> = {}) => JSON.parse(await runReadTool(ctx, name, input))

describe('read tools', () => {
  it('list_sheets gives names and used ranges', async () => {
    const result = await read('list_sheets')
    expect(result.sheets).toEqual([{ name: 'Model', used_range: 'A1:B4', active: true }, { name: 'Notes', used_range: null }])
  })

  it('read_range gives values, formulas and calculated results', async () => {
    const result = await read('read_range', { range: 'Model!A1:B4' })
    expect(result.range).toBe('Model!A1:B4')
    expect(result.cells).toContainEqual(['B2', 1200])
    expect(result.cells).toContainEqual(['B4', 1500, '=SUM(B2:B3)'])
  })

  it('read_range caps the cells and says what to read next', async () => {
    const values: Record<string, number> = {}
    for (let r = 1; r <= 1200; r++) values[`C${r}`] = r
    for (let r = 1; r <= 1200; r++) values[`D${r}`] = r
    await engine.set(values)
    const result = await read('read_range', { range: 'C1:D1200' })
    expect(result.cells.length).toBe(MAX_READ_CELLS)
    expect(result.truncated).toBe(true)
    expect(result.next).toBe('Model!C1001:D1200')
  })

  it('read_range on a whole column stops at the data', async () => {
    const result = await read('read_range', { range: 'B:B' })
    expect(result.range).toBe('Model!B1:B4')
    expect(result.truncated).toBeUndefined()
  })

  it('find searches values and formulas', async () => {
    expect((await read('find', { query: 'food' })).matches).toEqual([['Model!A3', 'Food']])
    expect((await read('find', { query: 'sum(', look_in: 'formulas' })).matches[0][0]).toBe('Model!B4')
  })

  it('list_names lists defined names', async () => {
    const change = prepareChange(ctx, 't1', 'define_name', { name: 'Total', refers_to: 'Model!$B$4' })
    await applyChanges(ctx, [change])
    const result = await read('list_names')
    expect(result.names).toEqual([{ name: 'Total', refers_to: '=Model!$B$4', scope: 'Workbook' }])
  })

  it('describe_selection reads around the selection', async () => {
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('B4').activate()
    const result = await read('describe_selection')
    expect(result.sheet).toBe('Model')
    expect(result.active_cell).toBe('B4')
    expect(result.neighbourhood.cells).toContainEqual(['B4', 1500, '=SUM(B2:B3)'])
  })

  it('tools that need app features say so instead of failing silently', async () => {
    await expect(runReadTool(ctx, 'trace_precedents', { cell: 'B4' })).rejects.toBeInstanceOf(ToolError)
  })

  it('bad references are tool errors', async () => {
    await expect(runReadTool(ctx, 'read_range', { range: 'Nope!A1' })).rejects.toThrow('There is no sheet named "Nope"')
  })
})

describe('write tools', () => {
  it('describe a write in plain words with before and after', () => {
    const change = prepareChange(ctx, 't1', 'write_range', { range: 'Model!C2:C3', values: [['=B2*2'], ['=B3*2']] })
    expect(change.summary).toBe('Write 2 formulas to Model!C2:C3')
    expect(change.cells).toEqual([{ address: 'C2', before: '', after: '=B2*2' }, { address: 'C3', before: '', after: '=B3*2' }])
    expect(change.targets[0]).toMatchObject({ sheetId: 's1', startRow: 1, endRow: 2, startColumn: 2, endColumn: 2 })
  })

  it('refuse a shape mismatch, and grow from a single cell', () => {
    expect(() => prepareChange(ctx, 't1', 'write_range', { range: 'C1:C3', values: [[1]] })).toThrow(ToolError)
    expect(prepareChange(ctx, 't1', 'write_range', { range: 'E1', values: [[1, 2], [3, 4]] }).summary).toBe('Write 4 values to Model!E1:F2')
  })

  it('apply several changes as ONE undo step, with recalculated results', async () => {
    const changes = [
      prepareChange(ctx, 't1', 'write_range', { range: 'C2:C3', values: [['=B2*2'], ['=B3*2']] }),
      prepareChange(ctx, 't2', 'write_range', { range: 'B2', values: [[1000]] }),
      prepareChange(ctx, 't3', 'format_range', { range: 'C2:C3', bold: true, fill_color: '#ffeeaa' }),
      prepareChange(ctx, 't4', 'insert_rows', { before_row: 1, count: 2 }),
      prepareChange(ctx, 't5', 'rename_sheet', { sheet: 'Notes', new_name: 'Scratch' }),
      prepareChange(ctx, 't6', 'add_sheet', { name: 'Summary' }),
    ]
    const outcomes = await applyChanges(ctx, changes)
    expect(outcomes.every((o) => o.ok)).toBe(true)
    await settle(engine.univerAPI)
    expect(engine.get('C4')).toBe(2000)
    expect(engine.get('B6')).toBe(1300)
    const workbook = engine.univerAPI.getActiveWorkbook()!
    expect(workbook.getSheets().map((s) => s.getSheetName())).toEqual(['Model', 'Scratch', 'Summary'])

    await engine.univerAPI.undo()
    await settle(engine.univerAPI)
    expect(workbook.getSheets().map((s) => s.getSheetName())).toEqual(['Model', 'Notes'])
    expect(engine.get('B2')).toBe(1200)
    expect(engine.get('C2')).toBeNull()
    expect(engine.get('B4')).toBe(1500)
  })

  it('report the values a write left behind', async () => {
    const change = prepareChange(ctx, 't1', 'write_range', { range: 'C2:C3', values: [['=B2*2'], ['=B3*2']] })
    await applyChanges(ctx, [change])
    await settle(engine.univerAPI)
    expect(resultingValues(ctx, change)).toEqual({ values: [['C2', 2400], ['C3', 600]] })
  })

  it('clear cells with null', async () => {
    const change = prepareChange(ctx, 't1', 'write_range', { range: 'A3:B3', values: [[null, '']] })
    expect(change.summary).toBe('Clear 2 cells in Model!A3:B3')
    await applyChanges(ctx, [change])
    await settle(engine.univerAPI)
    expect(engine.get('A3')).toBeNull()
    expect(engine.get('B4')).toBe(1200)
  })

  it('a failing change is reported and does not stop the others', async () => {
    const changes = [
      prepareChange(ctx, 't1', 'sort_range', { range: 'A1:B3', has_header: true, keys: [{ column: 'B', ascending: true }] }),
      prepareChange(ctx, 't2', 'write_range', { range: 'D1', values: [['ok']] }),
    ]
    const outcomes = await applyChanges(ctx, changes)
    // The headless engine has no sort plugin; the app does.
    expect(outcomes[0]).toMatchObject({ ok: false })
    expect(outcomes[1]).toMatchObject({ ok: true })
    expect(engine.get('D1')).toBe('ok')
  })

  it('check names, sheet names and deletes before proposing them', () => {
    expect(() => prepareChange(ctx, 't', 'define_name', { name: 'A1', refers_to: '=1' })).toThrow(ToolError)
    expect(() => prepareChange(ctx, 't', 'add_sheet', { name: 'model' })).toThrow('already exists')
    expect(prepareChange(ctx, 't', 'delete_rows', { start_row: 2, count: 2 }).lines).toEqual(['Removes 4 non-empty cells.'])
    expect(prepareChange(ctx, 't', 'delete_columns', { start_column: 'B', count: 1 }).summary).toBe('Delete 1 column (B:B) in Model')
  })
})
