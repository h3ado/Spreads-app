import { afterEach, expect, it } from 'vitest'
import { at, createRig, type Rig, UNIT } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

/**
 * 50,000 formulas: 10,000 rows of a small model (two inputs, five formulas per row, each row
 * also reading the row above and a shared assumption cell). The numbers are logged so a
 * regression shows up in the test output; the limits are generous because CI machines vary.
 */
// Opt-in (AUDIT_BENCH=1): building 50,000 formulas takes ~25 s and, under the load of the
// full parallel suite, can exceed the headless engine's recalculation wait and fail for
// reasons unrelated to the graph. Correctness on small graphs is covered by the other audit tests.
it.runIf(process.env.AUDIT_BENCH)('indexes 50,000 formulas in a few seconds and answers queries in milliseconds', async () => {
  rig = createRig({ id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 10_010, columnCount: 12 } } })
  const rows = 10_000
  const values: unknown[][] = []
  for (let r = 1; r <= rows; r++) {
    const above = r === 1 ? '0' : `E${r - 1}`
    values.push([r, r * 2, `=A${r}+B${r}`, `=C${r}*$J$1`, `=D${r}+${above}`, `=SUM(A${r}:E${r})`, `=IF(F${r}>100,C${r},D${r})`])
  }
  const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
  sheet.getRange('J1').setValue(1.5)
  sheet.getRange(0, 0, rows, 7).setValues(values as never)
  await rig.engine.set({})

  let started = performance.now()
  const stats = await rig.audit.stats({ unitId: UNIT })
  const build = performance.now() - started
  expect(stats.formulas).toBe(50_000)

  started = performance.now()
  const direct = await rig.audit.trace({ unitId: UNIT, cells: [at('G5000')], direction: 'precedents', levels: 1 })
  const directMs = performance.now() - started
  expect(direct.edges).toHaveLength(3)

  // J1 feeds every row: 10,000 direct dependents, and everything downstream of them.
  started = performance.now()
  const fanOut = await rig.audit.trace({ unitId: UNIT, cells: [at('J1')], direction: 'dependents', levels: 1 })
  const fanOutMs = performance.now() - started
  expect(fanOut.edges).toHaveLength(10_000)

  started = performance.now()
  const down = await rig.audit.trace({ unitId: UNIT, cells: [at('A1')], direction: 'dependents' })
  const downMs = performance.now() - started
  // The running total in column E chains every later row to row 1.
  expect(new Set(down.edges.map((e) => `${e.to.row},${e.to.column}`)).size).toBeGreaterThan(30_000)

  started = performance.now()
  const up = await rig.audit.trace({ unitId: UNIT, cells: [at('G10000')], direction: 'precedents' })
  const upMs = performance.now() - started
  expect(up.edges.length).toBeGreaterThan(30_000)

  // After an edit the index is rebuilt, but only the formulas whose text changed are resolved again.
  await rig.set({ A5: 123 })
  const afterValue = await rig.audit.stats({ unitId: UNIT })
  expect(afterValue.resolved).toBe(0)
  await rig.set({ H5: '=A5*2' })
  const afterFormula = await rig.audit.stats({ unitId: UNIT })
  expect(afterFormula.formulas).toBe(50_001)
  expect(afterFormula.resolved).toBe(1)
  expect(await rig.dependents('A5')).toEqual(['C5', 'F5', 'H5'])
  // Inserting a row moves references, so everything is resolved again.
  rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet().insertRowBefore(0)
  await rig.engine.set({})
  const afterInsert = await rig.audit.stats({ unitId: UNIT })
  expect(afterInsert.resolved).toBe(50_001)
  expect(await rig.dependents('A6')).toEqual(['C6', 'F6', 'H6'])

  console.info(`[audit graph] 50,000 formulas: index ${build.toFixed(0)} ms; re-index after a value edit ${afterValue.buildMs.toFixed(0)} ms, `
    + `after a formula edit ${afterFormula.buildMs.toFixed(0)} ms, after a row insert ${afterInsert.buildMs.toFixed(0)} ms; direct precedents ${directMs.toFixed(2)} ms; `
    + `10,000 direct dependents ${fanOutMs.toFixed(1)} ms; all dependents of A1 (${down.edges.length} arrows) ${downMs.toFixed(0)} ms; `
    + `all precedents of G10000 (${up.edges.length} arrows) ${upMs.toFixed(0)} ms`)
  expect(build).toBeLessThan(15_000)
  expect(directMs).toBeLessThan(50)
  expect(downMs).toBeLessThan(5_000)
  expect(upMs).toBeLessThan(5_000)
}, 120_000)
