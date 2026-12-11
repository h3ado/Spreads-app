/**
 * Property test: random concurrent edits from three clients, delivered in random
 * order with random disconnects, always end with every replica and the server's
 * own document (snapshot + log, loaded fresh) identical.
 *
 * COLLAB_RUNS=n changes the number of runs (default 200); COLLAB_SEED=s replays one seed.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { createEngine, type Engine, mulberry32, short, Sim, type SimClient } from './sim'

const RUNS = Number(process.env.COLLAB_RUNS ?? 200)
const FIRST_SEED = Number(process.env.COLLAB_SEED ?? 1)
/** COLLAB_NOHASH=1: no hash reports, so a transform bug shows up as a failure instead of a reload. */
const NO_HASH = process.env.COLLAB_NOHASH === '1'

const ROW = 1 // RANGE_TYPE.ROW
const COLUMN = 2 // RANGE_TYPE.COLUMN

function pick<T>(rand: () => number, items: readonly T[]): T {
  return items[Math.floor(rand() * items.length)]
}
const int = (rand: () => number, min: number, max: number) => min + Math.floor(rand() * (max - min + 1))

/** One random edit through a real Univer command, on whatever this replica currently has. */
async function randomEdit(client: SimClient, rand: () => number): Promise<string> {
  const workbook = client.replica.workbook()
  if (!workbook) return 'none'
  const unitId = client.unitId
  const sheets = workbook.getSheets()
  const sheet = pick(rand, sheets)
  const subUnitId = sheet.getSheetId()
  const rows = Math.min(sheet.getRowCount(), 30)
  const columns = Math.min(sheet.getColumnCount(), 10)
  const cellRange = () => {
    const startRow = int(rand, 0, rows - 3)
    const startColumn = int(rand, 0, columns - 3)
    return { startRow, endRow: startRow + int(rand, 0, 2), startColumn, endColumn: startColumn + int(rand, 0, 2) }
  }
  const kind = pick(rand, ['values', 'values', 'values', 'values', 'style', 'style', 'clear', 'insertRow', 'removeRow', 'insertCol', 'removeCol', 'moveRows', 'merge', 'unmerge', 'rowHeight', 'undo', 'undo', 'formula', 'addSheet', 'removeSheet', 'renameSheet', 'orderSheet'] as const)
  switch (kind) {
    case 'values': {
      const range = cellRange()
      const value = Array.from({ length: range.endRow - range.startRow + 1 }, () => Array.from({ length: range.endColumn - range.startColumn + 1 }, () => ({ v: rand() < 0.5 ? int(rand, 0, 99) : `t${int(rand, 0, 9)}` })))
      await client.run('sheet.command.set-range-values', { unitId, subUnitId, range, value })
      return kind
    }
    case 'formula': {
      const range = cellRange()
      await client.run('sheet.command.set-range-values', { unitId, subUnitId, range: { ...range, endRow: range.startRow, endColumn: range.startColumn }, value: { f: `=SUM(A1:B${int(rand, 1, 9)})` } })
      return kind
    }
    case 'style': {
      const range = cellRange()
      const style = pick(rand, [{ type: 'bl', value: 1 }, { type: 'it', value: 1 }, { type: 'bg', value: { rgb: pick(rand, ['#ff0000', '#00ff00']) } }, { type: 'fs', value: int(rand, 9, 14) }])
      await client.run('sheet.command.set-style', { unitId, subUnitId, range, style })
      return kind
    }
    case 'clear': {
      const range = cellRange()
      const value = Array.from({ length: range.endRow - range.startRow + 1 }, () => Array.from({ length: range.endColumn - range.startColumn + 1 }, () => null))
      await client.run('sheet.command.set-range-values', { unitId, subUnitId, range, value })
      return kind
    }
    case 'insertRow': {
      const at = int(rand, 0, rows - 1)
      const count = int(rand, 1, 2)
      await client.run('sheet.command.insert-row', { unitId, subUnitId, direction: 0, range: { startRow: at, endRow: at + count - 1, startColumn: 0, endColumn: sheet.getColumnCount() - 1, rangeType: ROW } })
      return kind
    }
    case 'removeRow': {
      if (sheet.getRowCount() < 12) return 'skip'
      const at = int(rand, 0, rows - 3)
      await client.run('sheet.command.remove-row', { unitId, subUnitId, range: { startRow: at, endRow: at + int(rand, 0, 1), startColumn: 0, endColumn: sheet.getColumnCount() - 1, rangeType: ROW } })
      return kind
    }
    case 'insertCol': {
      const at = int(rand, 0, columns - 1)
      await client.run('sheet.command.insert-col', { unitId, subUnitId, direction: 2, range: { startColumn: at, endColumn: at, startRow: 0, endRow: sheet.getRowCount() - 1, rangeType: COLUMN } })
      return kind
    }
    case 'removeCol': {
      if (sheet.getColumnCount() < 6) return 'skip'
      const at = int(rand, 0, columns - 2)
      await client.run('sheet.command.remove-col', { unitId, subUnitId, range: { startColumn: at, endColumn: at, startRow: 0, endRow: sheet.getRowCount() - 1, rangeType: COLUMN } })
      return kind
    }
    case 'moveRows': {
      const from = int(rand, 0, rows - 4)
      let to = int(rand, 0, rows - 1)
      if (to >= from && to <= from + 1) to = from + 3
      const full = { startColumn: 0, endColumn: sheet.getColumnCount() - 1, rangeType: ROW }
      await client.run('sheet.command.move-rows', { unitId, subUnitId, range: { ...full, startRow: from, endRow: from }, fromRange: { ...full, startRow: from, endRow: from }, toRange: { ...full, startRow: to, endRow: to } })
      return kind
    }
    case 'merge': {
      const range = cellRange()
      if (range.startRow === range.endRow && range.startColumn === range.endColumn) range.endColumn++
      await client.run('sheet.command.add-worksheet-merge', { unitId, subUnitId, selections: [range] })
      return kind
    }
    case 'unmerge': {
      await client.run('sheet.command.remove-worksheet-merge', { unitId, subUnitId, ranges: [cellRange()] })
      return kind
    }
    case 'rowHeight': {
      const at = int(rand, 0, rows - 2)
      await client.run('sheet.command.set-row-height', { unitId, subUnitId, ranges: [{ startRow: at, endRow: at + int(rand, 0, 1), startColumn: 0, endColumn: 0, rangeType: ROW }], value: int(rand, 20, 40) })
      return kind
    }
    case 'undo': {
      await client.run('univer.command.undo', {})
      return kind
    }
    case 'addSheet': {
      if (sheets.length >= 4) return 'skip'
      const id = `sh${Math.floor(rand() * 1e9).toString(36)}`
      await client.run('sheet.command.insert-sheet', { unitId, index: int(rand, 0, sheets.length), sheet: { id, name: pick(rand, ['Extra', 'Data', `S${id.slice(2, 5)}`]), rowCount: 40, columnCount: 12 } })
      return kind
    }
    case 'removeSheet': {
      if (sheets.length < 2) return 'skip'
      await client.run('sheet.command.remove-sheet', { unitId, subUnitId })
      return kind
    }
    case 'renameSheet': {
      await client.run('sheet.command.set-worksheet-name', { unitId, subUnitId, name: `N${int(rand, 0, 50)}-${client.index}` })
      return kind
    }
    case 'orderSheet': {
      if (sheets.length < 2) return 'skip'
      await client.run('sheet.command.set-worksheet-order', { unitId, subUnitId, order: int(rand, 0, sheets.length - 1) })
      return kind
    }
  }
}

async function runOnce(engines: Engine[], reference: Engine, seed: number) {
  const rand = mulberry32(seed)
  const sim = new Sim(engines, { compactEvery: 25 })
  const stats = { edits: 0, resyncs: 0, kinds: new Map<string, number>(), reasons: [] as string[] }
  try {
    for (const client of sim.clients) client.connect()
    sim.settle()
    const steps = int(rand, 20, 45)
    for (let step = 0; step < steps; step++) {
      const client = pick(rand, sim.clients)
      const roll = rand()
      if (roll < 0.45) {
        const kind = await randomEdit(client, rand)
        stats.kinds.set(kind, (stats.kinds.get(kind) ?? 0) + 1)
        stats.edits++
      } else if (roll < 0.62) client.deliverToServer()
      else if (roll < 0.9) client.deliverToClient()
      else if (roll < 0.95) {
        if (client.online) client.disconnect()
        else client.connect()
      } else if (roll < 0.98) {
        if (!NO_HASH) client.client.reportHash()
      }
      else {
        for (const c of sim.clients) c.deliverToServer()
      }
    }
    for (const client of sim.clients) if (!client.online) client.connect()
    sim.settle()
    // Hash reports compare replicas on the server; any mismatch makes everyone reload.
    if (!NO_HASH) for (const client of sim.clients) client.client.reportHash()
    sim.settle()
    const expected = sim.reference(reference)
    const replicas = sim.clients.map((client) => client.comparable())
    stats.resyncs = sim.clients.reduce((sum, client) => sum + client.client.resyncCount, 0)
    stats.reasons = sim.clients.flatMap((client) => client.client.resyncs)
    for (const [index, text] of replicas.entries()) {
      if (text !== expected) {
        const why = sim.clients.map((client) => `client ${client.index}: ${client.client.lastResync || 'no resync'}`).join('\n')
        if (process.env.COLLAB_TRACE === '1') {
          for (const client of sim.clients) process.stderr.write(`--- client ${client.index}\n${client.trace.join('\n')}\n`)
          process.stderr.write(`--- server log\n${sim.store.log(sim.docId).map((e) => `${e.rev} ${e.clientId}: ${short(e.muts as never)}`).join('\n')}\n`)
        }
        throw new Error(`seed ${seed}: replica ${index} differs from the server document\n${why}\nexpected ${expected.slice(0, 2000)}\nactual   ${text.slice(0, 2000)}`)
      }
    }
    for (const client of sim.clients) {
      expect(client.client.inflight).toBeNull()
      expect(client.client.pending).toHaveLength(0)
    }
    return stats
  } finally {
    sim.dispose()
  }
}

describe('convergence of concurrent edits', () => {
  let engines: Engine[] = []
  let reference: Engine
  beforeAll(() => {
    engines = [createEngine(), createEngine(), createEngine()]
    reference = createEngine()
  })
  afterAll(() => {
    for (const engine of engines) engine.dispose()
    reference.dispose()
  })

  it(`${RUNS} random runs with 3 clients converge to the server's document`, async () => {
    let edits = 0
    let resyncs = 0
    const kinds = new Map<string, number>()
    const reasons = new Map<string, number>()
    for (let i = 0; i < RUNS; i++) {
      const stats = await runOnce(engines, reference, FIRST_SEED + i)
      edits += stats.edits
      resyncs += stats.resyncs
      for (const [kind, n] of stats.kinds) kinds.set(kind, (kinds.get(kind) ?? 0) + n)
      for (const reason of stats.reasons) {
        const key = reason.slice(0, 160)
        reasons.set(key, (reasons.get(key) ?? 0) + 1)
      }
    }
    // Most conflicts are transformed; the resync fallback is the exception (sheet reorders, moves vs inserts).
    expect(edits).toBeGreaterThan(RUNS * 5)
    expect(resyncs).toBeLessThan(edits / 4)
    if (process.env.COLLAB_STATS) process.stderr.write(JSON.stringify({ runs: RUNS, edits, resyncs, kinds: Object.fromEntries(kinds), reasons: Object.fromEntries(reasons) }, null, 1) + "\n")
  }, 600_000)
})
