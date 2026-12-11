import { afterEach, describe, expect, it } from 'vitest'
import type { MapNode, ModelMap } from '../../src/audit/map/model'
import { blockLabel, cellLabel } from '../../src/audit/map/labels'
import { TABLE_ROW, traceReportCells } from '../../src/audit/map/report'
import { chainKind, TRACE_DEFAULTS, traceShares, type TraceRow } from '../../src/audit/map/trace-tree'
import { at, createRig, rangeText, type Rig, twoSheets, UNIT } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

/**
 * A small model over two sheets:
 *
 *   Sheet1                                           My Data
 *     A2 Growth    B2 5%                               A2 Cost ratio  B2 0.6
 *     A3 Tax rate  B3 25%                              A5 Total net   C5 =SUM(Sheet1!B10:D10)
 *     A5 Year      B5 2025   C5 2026   D5 2027
 *     A6 Revenue   B6 100    C6 =B6*(1+$B$2) …
 *     A7 Costs     B7 ='My Data'!$B$2*B6 …
 *     A8 Profit    B8 =B6-B7 …
 *     A9 Tax       B9 =B8*$B$3 …
 *     A10 Net      B10 =B8-B9 …
 */
async function model(): Promise<Rig> {
  const r = createRig(twoSheets())
  await r.set({ A2: 'Cost ratio', B2: 0.6, A5: 'Total net', C5: '=SUM(Sheet1!B10:D10)' }, 's2')
  const cells: Record<string, string | number> = {
    A1: 'Assumptions', A2: 'Growth', B2: 0.05, A3: 'Tax rate', B3: 0.25,
    A5: 'Year', B5: 2025, C5: 2026, D5: 2027,
    A6: 'Revenue', B6: 100, A7: 'Costs', A8: 'Profit', A9: 'Tax', A10: 'Net',
  }
  for (const [i, column] of ['B', 'C', 'D'].entries()) {
    const previous = String.fromCharCode(column.charCodeAt(0) - 1)
    if (i > 0) cells[`${column}6`] = `=${previous}6*(1+$B$2)`
    cells[`${column}7`] = `='My Data'!$B$2*${column}6`
    cells[`${column}8`] = `=${column}6-${column}7`
    cells[`${column}9`] = `=${column}8*$B$3`
    cells[`${column}10`] = `=${column}8-${column}9`
  }
  await r.set(cells)
  return r
}

const find = (map: ModelMap, sheetId: string, address: string) => map.nodes.find((node) => node.sheetId === sheetId && node.address === address)
const edge = (map: ModelMap, from: MapNode | undefined, to: MapNode | undefined) => map.edges.find((e) => e.from === from?.id && e.to === to?.id)

describe('model map', () => {
  it('groups cells into input, calculation and output blocks, labelled from their headers', async () => {
    rig = await model()
    const map = await rig.audit.modelMap({ unitId: UNIT })
    const summary = map.nodes.map((node) => `${node.sheetId}!${node.address} ${node.role} ${node.cells} "${node.label}"`).sort()
    expect(summary).toEqual([
      's1!B2:B3 input 2 "Growth … Tax rate"',
      's1!B6 input 1 "Revenue · 2025"',
      // C6:D6 and B7:D10 touch, so they are one block; nothing on Sheet1 is an output because My Data reads row 10.
      's1!B6:D10 calc 14 "Revenue … Net · 2025 … 2027"',
      's2!B2 input 1 "Cost ratio"',
      's2!C5 output 1 "Total net"',
    ])
    // The calculation block is selected as the two rectangles it covers, not its bounding box.
    expect(find(map, 's1', 'B6:D10')!.ranges.map(rangeText).sort()).toEqual(['B7:D10', 'C6:D6'])
    expect(find(map, 's1', 'B6:D10')!.examples.length).toBeGreaterThanOrEqual(3)
    expect(map.stats).toMatchObject({ formulas: 15, inputs: 4, blocks: 5, nodes: 5, edges: 4, folded: 0 })
  })

  it('aggregates dependencies between blocks across sheets, counting formulas', async () => {
    rig = await model()
    const map = await rig.audit.modelMap({ unitId: UNIT })
    const calc = find(map, 's1', 'B6:D10')
    // C6 and D6 read the growth rate, B9:D9 the tax rate.
    expect(edge(map, find(map, 's1', 'B2:B3'), calc)?.count).toBe(5)
    // C6, B7 and B8 read the first year's revenue.
    expect(edge(map, find(map, 's1', 'B6'), calc)?.count).toBe(3)
    expect(edge(map, find(map, 's2', 'B2'), calc)?.count).toBe(3)
    expect(edge(map, calc, find(map, 's2', 'C5'))?.count).toBe(1)
    // Inputs on the left, outputs on the right, one swimlane per sheet.
    expect(map.nodes.filter((n) => n.role === 'input').every((n) => n.rank === 0)).toBe(true)
    expect(calc!.rank).toBe(1)
    expect(find(map, 's2', 'C5')!.rank).toBe(2)
    expect(map.lanes.map((lane) => lane.name)).toEqual(['Sheet1', 'My Data'])
    expect(find(map, 's2', 'C5')!.x).toBeGreaterThan(calc!.x)
    expect(find(map, 's2', 'C5')!.y).toBeGreaterThanOrEqual(map.lanes[1].y)
    expect(map.edges.some((e) => e.back)).toBe(false)
  })

  it('folds crowded sheets into "more" nodes and keeps edges between what is left', async () => {
    rig = createRig()
    const cells: Record<string, string | number> = {}
    // 30 separate input/output pairs (an empty column and row between each).
    for (let i = 0; i < 30; i++) {
      cells[`A${i * 2 + 1}`] = i + 1
      cells[`C${i * 2 + 1}`] = `=A${i * 2 + 1}*2`
    }
    await rig.set(cells)
    const full = await rig.audit.modelMap({ unitId: UNIT, maxNodesPerSheet: 100 })
    expect(full.nodes).toHaveLength(60)
    const map = await rig.audit.modelMap({ unitId: UNIT, maxNodesPerSheet: 10 })
    expect(map.nodes.length).toBeLessThanOrEqual(10)
    const folded = map.nodes.filter((node) => node.folded)
    expect(folded.map((node) => node.role).sort()).toEqual(['input', 'output'])
    expect(folded.reduce((n, node) => n + node.folded, 0)).toBe(map.stats.folded)
    expect(map.stats.blocks).toBe(60)
    // Every one of the 30 formulas is still counted somewhere.
    expect(map.edges.reduce((n, e) => n + e.count, 0)).toBe(30)
    const more = folded.find((node) => node.role === 'output')!
    expect(more.label).toMatch(/^\d+ more output blocks$/)
    expect(edge(map, folded.find((node) => node.role === 'input'), more)!.count).toBeGreaterThan(0)
  })

  it('marks loops as back edges', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1+D1', D1: '=B1*2', F1: '=D1' })
    const map = await rig.audit.modelMap({ unitId: UNIT })
    // B1 and D1 read each other: two calculation blocks in a loop, one edge drawn backwards.
    expect(map.nodes.filter((n) => n.role === 'calc')).toHaveLength(2)
    expect(map.edges.filter((e) => e.back)).toHaveLength(1)
  })

  it('labels cells from row labels and year headers', () => {
    const grid: Record<string, string | number> = { '0,1': 2025, '0,2': 2026, '1,0': 'Revenue', '2,0': 'Costs', '1,1': 5 }
    const text = (row: number, column: number) => grid[`${row},${column}`] ?? null
    expect(cellLabel(text, 1, 2)).toBe('Revenue · 2026')
    expect(cellLabel(text, 2, 1)).toBe('Costs · 2025')
    expect(blockLabel(text, { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 })).toBe('Revenue … Costs · 2025 … 2026')
    // Numbers are not row labels: the 5 in B2 does not name C2.
    expect(cellLabel(text, 1, 2)).not.toContain('5 ')
    expect(cellLabel(() => null, 3, 3)).toBeNull()
  })
})

describe('trace this number', () => {
  it('lists everything that feeds a cell as a tree, across sheets, with labels', async () => {
    rig = await model()
    const tree = await rig.audit.traceTree({ unitId: UNIT, cell: at('C5', 's2') })
    const lines = tree.rows.map((row) => `${'  '.repeat(row.level)}${rangeText(row.range)}${row.label ? ` [${row.label}]` : ''}${row.repeatOf !== undefined ? ` (see ${row.repeatOf})` : ''}`)
    expect(lines.slice(0, 6)).toEqual([
      'My Data!C5 [Total net]',
      '  B10:D10 [Net · 2025]',
      '    B10 [Net · 2025]',
      '      B8 [Profit · 2025]',
      '        B6 [Revenue · 2025]',
      '        B7 [Costs · 2025]',
    ])
    expect(tree.rows[0]).toMatchObject({ level: 0, parent: -1, formula: '=SUM(Sheet1!B10:D10)', kind: 'cell' })
    expect(tree.rows[1]).toMatchObject({ kind: 'range', parent: 0 })
    // B8 is read by both B9 and B10: listed in full once, then pointed at.
    const b8 = tree.rows.findIndex((row) => rangeText(row.range) === 'B8')
    expect(tree.rows.filter((row) => rangeText(row.range) === 'B8' && row.repeatOf === b8).length).toBeGreaterThan(0)
    expect(lines).toContain('          My Data!B2 [Cost ratio]')
    expect(tree.loops).toBe(0)
    expect(tree.truncated).toEqual({ depth: false, rows: false, ranges: false })
  })

  it('marks loops and stops at the depth and size caps', async () => {
    rig = createRig()
    const chain: Record<string, string | number> = { A1: '=B1+1', B1: '=A1*2', D1: 1 }
    for (let r = 2; r <= 30; r++) chain[`D${r}`] = `=D${r - 1}+1`
    await rig.set(chain)
    const loop = await rig.audit.traceTree({ unitId: UNIT, cell: at('A1') })
    expect(loop.rows.map((row) => `${row.level}:${rangeText(row.range)}${row.cycle ? ' cycle' : ''}`)).toEqual(['0:A1', '1:B1', '2:A1 cycle'])
    expect(loop.loops).toBe(1)

    const deep = await rig.audit.traceTree({ unitId: UNIT, cell: at('D30'), maxDepth: 5 })
    expect(deep.rows).toHaveLength(6)
    expect(deep.rows[5]).toMatchObject({ level: 5, depthCut: true })
    expect(deep.truncated.depth).toBe(true)
    const small = await rig.audit.traceTree({ unitId: UNIT, cell: at('D30'), maxRows: 10 })
    expect(small.rows).toHaveLength(10)
    expect(small.truncated.rows).toBe(true)
  })

  it('lists at most so many cells of a range and counts the rest', async () => {
    rig = createRig()
    const cells: Record<string, string | number> = { C1: '=SUM(A1:A40)' }
    for (let r = 1; r <= 40; r++) cells[`A${r}`] = r
    await rig.set(cells)
    const tree = await rig.audit.traceTree({ unitId: UNIT, cell: at('C1'), maxCellsPerRange: 10 })
    expect(tree.rows).toHaveLength(12)
    expect(tree.rows[1]).toMatchObject({ kind: 'range', more: 30 })
    expect(tree.truncated.ranges).toBe(true)
  })

  it('lays the tree out as a report sheet with links back to each cell', async () => {
    rig = await model()
    const tree = await rig.audit.traceTree({ unitId: UNIT, cell: at('C5', 's2') })
    const names: Record<string, string> = { s1: 'Sheet1', s2: 'My Data' }
    const cells = traceReportCells({ tree, title: 'My Data!C5', sheetName: (id) => names[id], values: tree.rows.map((_, i) => (i === 0 ? 123.5 : null)), shares: tree.rows.map(() => null), caps: TRACE_DEFAULTS, when: 'now' })
    expect(cells[0][0].v).toBe('Trace of My Data!C5')
    expect(cells[TABLE_ROW - 1][1].v).toBe('Cell')
    const root = cells[TABLE_ROW]
    expect(root[0].v).toBe(0)
    expect(root[1].v).toBe("'My Data'!C5")
    expect(root[3].v).toBe('=SUM(Sheet1!B10:D10)')
    expect(root[4]).toMatchObject({ v: 123.5, t: 2 })
    const link = (root[1].p!.body!.customRanges![0] as unknown as { properties: { url: string } }).properties.url
    expect(link).toBe('#gid=s2&range=C5')
    // The range row is indented one level, links to the whole range and says it is a range.
    const range = cells[TABLE_ROW + 1]
    expect(range[1].v).toBe('   Sheet1!B10:D10')
    expect((range[1].p!.body!.customRanges![0] as unknown as { properties: { url: string } }).properties.url).toBe('#gid=s1&range=B10:D10')
    expect(String(range[6].v)).toContain('range')
    // A repeated cell points at the row where it is listed in full.
    const repeated = tree.rows.findIndex((row) => row.repeatOf !== undefined)
    expect(String(cells[TABLE_ROW + repeated][6].v)).toMatch(/^see row \d+/)
  })

  it('works out shares for plain sums and products only', () => {
    expect(chainKind('=A1+B1+C1')).toEqual({ kind: 'sum', references: 3 })
    expect(chainKind('=SUM(A1:A3,C2)')).toEqual({ kind: 'sum', references: 2 })
    expect(chainKind('=(A1*B1)*Sheet2!C1')).toEqual({ kind: 'product', references: 3 })
    expect(chainKind('=PRODUCT(B2:B4)')).toEqual({ kind: 'product', references: 1 })
    for (const formula of ['=A1-B1', '=A1+B1*C1', '=SUM(A1,2)', '=A1+A1', '=IF(A1,B1,C1)', '=A1/B1', null]) expect(chainKind(formula), String(formula)).toBeNull()

    const row = (parent: number, formula: string | null = null, kind: 'cell' | 'range' = 'cell'): TraceRow => ({ level: parent + 1, range: { sheetId: 's', startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, kind, formula, label: null, parent })
    // E3 = E1 + E2 with 10 and 30: 25% and 75%.
    const sum = [row(-1, '=E1+E2'), row(0), row(0)]
    expect(traceShares(sum, (i) => [40, 10, 30][i])).toEqual([null, 0.25, 0.75])
    // A product of 4 and 8 = 32: shares of the logarithm, 40% and 60%.
    const product = [row(-1, '=A1*B1'), row(0), row(0)]
    const shares = traceShares(product, (i) => [32, 4, 8][i])
    expect(shares[1]).toBeCloseTo(0.4, 12)
    expect(shares[2]).toBeCloseTo(0.6, 12)
    // Factors on both sides of 1 would give shares outside 0–100%: none.
    expect(traceShares(product, (i) => [60, 100, 0.6][i])).toEqual([null, null, null])
    // No shares when a value is missing or the total is zero.
    expect(traceShares(sum, (i) => [40, null, 30][i])).toEqual([null, null, null])
    expect(traceShares(sum, (i) => [0, 10, -10][i])).toEqual([null, null, null])
  })
})

/**
 * 50,000 formulas over 10 sheets (5,000 per sheet: a small model per row), to measure building
 * the map: the reference graph, then roles, blocks, edges, folding and layout. Opt-in like the
 * other big benchmarks (AUDIT_BENCH=1). The numbers are logged.
 */
it.runIf(process.env.AUDIT_BENCH)('builds the model map of a 50,000-formula workbook', async () => {
  const sheetIds = Array.from({ length: 10 }, (_, i) => `s${i + 1}`)
  rig = createRig({
    id: UNIT,
    sheetOrder: sheetIds,
    sheets: Object.fromEntries(sheetIds.map((id, i) => [id, { id, name: `Sheet${i + 1}`, rowCount: 1_200, columnCount: 12 }])),
  })
  const sheet = (id: string) => rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!
  for (const [index, id] of sheetIds.entries()) {
    // 1,000 model rows in groups of ten with a blank row between groups: 100 sections per sheet,
    // so about 400 blocks per sheet before folding.
    const values: unknown[][] = []
    const previous = index ? `Sheet${index}!` : ''
    for (let i = 0; i < 1_000; i++) {
      const r = values.length + 1
      values.push([i + 1, (i + 1) * 2, `=A${r}+B${r}`, `=C${r}*$J$1`, `=D${r}+${index ? `${previous}E${r}` : '0'}`, `=SUM(A${r}:E${r})`, `=IF(F${r}>100,C${r},D${r})`])
      if (i % 10 === 9) values.push([null, null, null, null, null, null, null])
    }
    sheet(id).getRange('J1').setValue(1.5)
    sheet(id).getRange('I1').setValue('Rate')
    sheet(id).getRange(0, 0, values.length, 7).setValues(values as never)
  }
  await rig.engine.set({})
  let started = performance.now()
  const map = await rig.audit.modelMap({ unitId: UNIT })
  const firstMs = performance.now() - started
  expect(map.stats.formulas).toBe(50_000)
  started = performance.now()
  const again = await rig.audit.modelMap({ unitId: UNIT })
  const againMs = performance.now() - started
  console.log(`[map bench] 50,000 formulas: first ${firstMs.toFixed(0)} ms (graph ${map.stats.ms.graph} ms), again ${againMs.toFixed(0)} ms; phases ${JSON.stringify(again.stats.ms)}; ${map.stats.blocks} blocks -> ${map.nodes.length} nodes (${map.stats.folded} folded), ${map.edges.length} edges`)
  expect(map.stats.blocks).toBeGreaterThan(2_000)
  expect(map.nodes.length).toBeLessThanOrEqual(240)
  expect(againMs).toBeLessThan(10_000)
}, 600_000)
