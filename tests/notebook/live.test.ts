import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { decodeFile, encodeFile } from '../../src/io/index'
import { NotebookLive } from '../../src/notebook/live'
import { type Block, newBlock, newNotebook, NOTEBOOK_RESOURCE } from '../../src/notebook/model'
import { cellView, readTable, resolveRef } from '../../src/notebook/resolve'
import { SET_NOTEBOOK_MUTATION, NotebookStore } from '../../src/notebook/store'
import { setTableLayout } from '../../src/tables/layout'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const UNIT = 'book'
let engine: HeadlessEngine | null = null
let live: NotebookLive | null = null

afterEach(() => {
  live?.dispose()
  engine?.dispose()
  live = null
  engine = null
  setTableLayout({ tables: [], sheets: {} })
})

function open(workbook?: Partial<IWorkbookData>) {
  engine = createHeadlessEngine({ workbook: workbook ?? { id: UNIT, sheetOrder: ['s1', 's2'], sheets: { s1: { id: 's1', name: 'Sales', rowCount: 200, columnCount: 20 }, s2: { id: 's2', name: 'Other', rowCount: 50, columnCount: 10 } } } as Partial<IWorkbookData> })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit(UNIT)
  const store = new NotebookStore(injector)
  return { engine, store, injector }
}

const block = <T extends Block['type']>(type: T, patch: Partial<Block> = {}) => newBlock(type, patch) as Extract<Block, { type: T }>
const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

describe('notebook store', () => {
  it('changes notebooks only through mutations, as undoable steps', async () => {
    const { store, engine } = open()
    const executed: string[] = []
    engine.univerAPI.addEvent(engine.univerAPI.Event.CommandExecuted, ({ id, params }) => {
      if (id === SET_NOTEBOOK_MUTATION) executed.push((params as { unitId: string }).unitId)
    })
    const nb = newNotebook('Report', [block('text', { text: 'Hi' } as Partial<Block>)])
    expect(store.set(UNIT, nb.id, nb)).toBe(true)
    expect(store.set(UNIT, nb.id, nb)).toBe(false)
    store.set(UNIT, nb.id, { ...nb, title: 'Report v2' })
    expect(executed).toEqual([UNIT, UNIT])
    expect(store.get(UNIT).notebooks.map((n) => n.title)).toEqual(['Report v2'])

    const unitUndo = async () => engine.univerAPI.executeCommand('univer.command.undo')
    {
      await unitUndo()
      expect(store.get(UNIT).notebooks.map((n) => n.title)).toEqual(['Report'])
      await unitUndo()
      expect(store.get(UNIT).notebooks).toEqual([])
      await engine.univerAPI.executeCommand('univer.command.redo')
      expect(store.get(UNIT).notebooks.map((n) => n.title)).toEqual(['Report'])
      // Delete, then undo puts it back in place.
      const other = newNotebook('Second')
      store.set(UNIT, other.id, other)
      store.set(UNIT, nb.id, null)
      expect(store.get(UNIT).notebooks.map((n) => n.title)).toEqual(['Second'])
      await unitUndo()
      expect(store.get(UNIT).notebooks.map((n) => n.title)).toEqual(['Report', 'Second'])
    }
  })

  it('round-trips through a .sheet file', async () => {
    const { store, engine: first } = open()
    const nb = newNotebook('Saved', [block('text', { text: '# Q1\n{{=Sales!A1}}' } as Partial<Block>), block('range', { ref: 'Sales!A1:B3', title: 'Data', maxRows: 7 } as Partial<Block>), block('divider')])
    store.set(UNIT, nb.id, nb)
    const snapshot = first.snapshot()
    expect(snapshot.resources?.find((r) => r.name === NOTEBOOK_RESOURCE)?.data).toContain('"title":"Saved"')
    const bytes = await encodeFile('sheet', snapshot)
    const back = await decodeFile('saved.sheet', bytes)
    first.dispose()
    engine = null
    const again = open(back)
    expect(again.store.get(UNIT).notebooks).toEqual([nb])
  })
})

describe('live notebook values', () => {
  it('evaluates formula blocks and inline references with the real engine, and follows edits', async () => {
    const { store, engine } = open()
    await engine.set({ A1: 10, A2: 20, A3: '=A1+A2' })
    const sheet = engine.univerAPI.getActiveWorkbook()!
    sheet.insertDefinedName('Revenue', 'Sales!$A$3')
    const text = block('text', { text: 'Double: {{=A1*2}}, revenue {{Revenue}}, share {{=A1/A3 | 0.0%}}, bad {{=1/0}}' } as Partial<Block>)
    const total = block('formula', { formula: '=SUM(Sales!A1:A2)', label: 'Total', format: '$#,##0.00' } as Partial<Block>)
    const other = block('formula', { formula: '=Other!B1', label: 'Other' } as Partial<Block>)
    const nb = newNotebook('Live', [text, total, other])
    store.set(UNIT, nb.id, nb)
    live = new NotebookLive(engine.univerAPI, store, { delay: 30 })
    await live.watch(UNIT, nb.id)
    expect(live.result(text.id)).toEqual({ kind: 'text', values: [
      { text: '20', kind: 'number' }, { text: '30', kind: 'number' }, { text: '33.3%', kind: 'number' }, { text: '#DIV/0!', kind: 'error' },
    ] })
    expect(live.result(total.id)).toEqual({ kind: 'value', value: { text: '$30.00', kind: 'number' } })
    expect(live.result(other.id)).toEqual({ kind: 'value', value: { text: '', kind: 'empty' } })

    // Only the blocks whose values change notify.
    const seen: string[] = []
    live.subscribeBlock(text.id, () => seen.push('text'))
    live.subscribeBlock(total.id, () => seen.push('total'))
    live.subscribeBlock(other.id, () => seen.push('other'))
    await engine.set({ A1: 15 })
    await wait(150)
    expect(live.result(text.id)).toMatchObject({ values: [{ text: '30' }, { text: '35' }, { text: '42.9%' }, { text: '#DIV/0!' }] })
    expect(live.result(total.id)).toEqual({ kind: 'value', value: { text: '$35.00', kind: 'number' } })
    expect(seen.sort()).toEqual(['text', 'total'])

    // Nothing was written to the workbook by evaluating.
    expect(engine.get('A4')).toBe(null)
  })

  it('reads ranges, tables and structured references with their colours made safe', async () => {
    const { store, engine } = open()
    await engine.set({ A1: 'Region', B1: 'Sales', A2: 'East', B2: 100, A3: 'West', B3: 250.5, A4: 'North', B4: '=B2+B3' })
    const ws = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    ws.getRange('A2').setFontColor('red;background:url(https://evil.example/x)')
    ws.getRange('B2').setBackgroundColor('#ffeeaa')
    ws.getRange('A3').setFontColor('#336699')
    setTableLayout({ tables: [{ unitId: UNIT, sheetId: 's1', id: 't1', name: 'Table1', sheetName: 'Sales', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, columns: ['Region', 'Sales'], hasHeader: true, totalsRowCount: 0 }], sheets: { [UNIT]: { s1: 'Sales', s2: 'Other' } } })
    const workbook = engine.univerAPI.getActiveWorkbook()!.getWorkbook()
    const ctx = { workbook }
    expect(resolveRef('Table1', ctx)).toMatchObject({ sheetName: 'Sales', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, table: true })
    expect(resolveRef('Table1[Sales]', ctx)).toMatchObject({ range: { startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 } })
    expect(resolveRef('Other!A1:B2', ctx)).toMatchObject({ sheetName: 'Other' })
    expect(resolveRef('Nope!A1', ctx)).toEqual({ error: 'There is no sheet named in Nope!A1.' })
    expect(resolveRef('Missing', ctx)).toHaveProperty('error')

    const range = block('range', { ref: 'Table1', maxRows: 2 } as Partial<Block>)
    const nb = newNotebook('Tables', [range])
    store.set(UNIT, nb.id, nb)
    live = new NotebookLive(engine.univerAPI, store, { delay: 30 })
    await live.watch(UNIT, nb.id)
    const result = live.result(range.id)
    expect(result?.kind).toBe('table')
    if (result?.kind !== 'table') return
    expect(result.table).toMatchObject({ source: 'Sales!A1:B4', header: true, totalRows: 4, columns: 2 })
    // The header plus two rows (maxRows), then Show more.
    expect(result.table.rows.map((row) => row.map((cell) => cell.text))).toEqual([['Region', 'Sales'], ['East', '100'], ['West', '250.5']])
    expect(result.table.rows[1][0].color).toBeUndefined()
    expect(result.table.rows[1][1]).toMatchObject({ fill: '#ffeeaa', color: '#000000', kind: 'number' })
    expect(result.table.rows[2][0].color).toBe('#336699')
    live.showMore(range.id, 50)
    await wait(80)
    const more = live.result(range.id)
    expect(more?.kind === 'table' && more.table.rows.at(-1)?.map((c) => c.text)).toEqual(['North', '350.5'])
  })

  it('reads the cells a pivot or query wrote, and explains missing ones', async () => {
    const { store, engine } = open()
    await engine.set({ D1: 'Row', E1: 'Sum', D2: 'A', E2: 5 })
    const pivot = block('pivot', { pivotId: 'p1' } as Partial<Block>)
    const gone = block('pivot', { pivotId: 'p2' } as Partial<Block>)
    const query = block('query', { queryId: 'q1' } as Partial<Block>)
    const nb = newNotebook('Data', [pivot, gone, query])
    store.set(UNIT, nb.id, nb)
    live = new NotebookLive(engine.univerAPI, store, {
      delay: 30,
      sources: {
        pivots: () => [{ id: 'p1', name: 'P', target: { sheetId: 's1', sheetName: 'Sales', table: true, range: { startRow: 0, endRow: 1, startColumn: 3, endColumn: 4 } } }],
        queries: () => [{ id: 'q1', name: 'Q', target: null, note: 'This query loads into a data table, not a sheet.' }],
      },
    })
    await live.watch(UNIT, nb.id)
    expect(live.result(pivot.id)).toMatchObject({ kind: 'table', table: { header: true, rows: [[{ text: 'Row' }, { text: 'Sum' }], [{ text: 'A' }, { text: '5' }]] } })
    expect(live.result(gone.id)).toEqual({ kind: 'error', message: 'The pivot table was deleted.' })
    expect(live.result(query.id)).toEqual({ kind: 'error', message: 'This query loads into a data table, not a sheet.' })
  })

  it('makes a chart spec for a chart of a range, changing only when its cells change', async () => {
    const { store, engine } = open()
    await engine.set({ A1: 'K', B1: 'V', A2: 'x', B2: 1, A3: 'y', B3: 2 })
    const chart = block('chart', { ref: 'A1:B3', chartType: 'bar', title: 'Bars' } as Partial<Block>)
    const nb = newNotebook('Charts', [chart])
    store.set(UNIT, nb.id, nb)
    live = new NotebookLive(engine.univerAPI, store, { delay: 30 })
    await live.watch(UNIT, nb.id)
    const first = live.result(chart.id)
    expect(first).toMatchObject({ kind: 'chart', source: 'Sales', spec: { id: `notebook-${chart.id}`, type: 'bar', title: 'Bars', source: { sheetId: 's1', range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } } } })
    await engine.set({ D9: 1 })
    await wait(80)
    expect(live.result(chart.id)).toBe(first)
    await engine.set({ B2: 5 })
    await wait(80)
    expect(live.result(chart.id)).not.toBe(first)
  })
})

describe('cell colours', () => {
  it('keeps only plain colour syntax', () => {
    expect(cellView('x', 'text', { cl: { rgb: 'red;background:url(//evil)' }, bg: { rgb: 'expression(alert(1))' } } as never)).toEqual({ text: 'x', kind: 'text' })
    expect(cellView('x', 'text', { cl: { rgb: '"><script>' } } as never)).toEqual({ text: 'x', kind: 'text' })
    expect(cellView('1', 'number', { cl: { rgb: 'rgb(1, 2, 3)' }, bg: { rgb: '#fff' }, bl: 1, ht: 3 } as never)).toEqual({ text: '1', kind: 'number', color: 'rgb(1, 2, 3)', fill: '#fff', bold: true, align: 'right' })
  })

  it('reads at most the rows asked for', () => {
    const { engine } = open()
    const workbook = engine.univerAPI.getActiveWorkbook()!.getWorkbook()
    const table = readTable(workbook, { sheetId: 's1', sheetName: 'Sales', table: false, range: { startRow: 0, endRow: 99, startColumn: 0, endColumn: 2 } }, 10)
    expect('rows' in table && table.rows.length).toBe(10)
    expect('rows' in table && table.totalRows).toBe(100)
  })
})
