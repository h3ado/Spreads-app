import { writeFileSync } from 'node:fs'
import { Session } from 'node:inspector/promises'
import path from 'node:path'
import { it } from 'vitest'
import { createHeadlessEngine } from '../parity/engine'
import { chain, distinctFormulas, lookups, sharedFormulas } from './workbooks'

/**
 * CPU profile of one recalculation (docs/recalc-performance.md).
 *
 *   RECALC_PROFILE=a RECALC_PROFILE_OUT=/some/dir npx vitest run tests/perf/profile.test.ts --silent=false
 *
 * RECALC_BENCH_STOCK=1 / RECALC_BENCH_FAST=off profile without the speed-ups, as in bench.test.ts.
 * RECALC_PROFILE picks the workbook (a, b, c, d as in bench.test.ts) and RECALC_PROFILE_PHASE
 * what to profile: `edit` (one input edit feeding one formula, default), `full` or `load`.
 * Writes a .cpuprofile (open in Chrome DevTools) and prints the top functions by self time
 * and by inclusive time.
 */

interface ProfileNode {
  id: number
  callFrame: { functionName: string; url: string; lineNumber: number }
  hitCount?: number
  children?: number[]
}

function summarise(profile: { nodes: ProfileNode[]; samples?: number[]; timeDeltas?: number[] }): string {
  const byId = new Map(profile.nodes.map((n) => [n.id, n]))
  const parent = new Map<number, number>()
  for (const n of profile.nodes) for (const c of n.children ?? []) parent.set(c, n.id)
  const self = new Map<string, number>()
  const total = new Map<string, number>()
  const label = (n: ProfileNode) => `${n.callFrame.functionName || '(anon)'} ${path.basename(n.callFrame.url)}:${n.callFrame.lineNumber + 1}`
  const samples = profile.samples ?? []
  const deltas = profile.timeDeltas ?? []
  for (let i = 0; i < samples.length; i++) {
    const ms = (deltas[i] ?? 0) / 1000
    let node = byId.get(samples[i])
    if (!node) continue
    self.set(label(node), (self.get(label(node)) ?? 0) + ms)
    const seen = new Set<string>()
    while (node) {
      const l = label(node)
      if (!seen.has(l)) {
        seen.add(l)
        total.set(l, (total.get(l) ?? 0) + ms)
      }
      const p = parent.get(node.id)
      node = p === undefined ? undefined : byId.get(p)
    }
  }
  const top = (m: Map<string, number>, n: number) => [...m].sort((a, b) => b[1] - a[1]).slice(0, n).map(([k, v]) => `${v.toFixed(0).padStart(7)} ms  ${k}`).join('\n')
  return `--- self ---\n${top(self, 30)}\n--- inclusive ---\n${top(total, 60)}`
}

it.runIf(process.env.RECALC_PROFILE)('profiles one recalculation', async () => {
  const which = process.env.RECALC_PROFILE ?? 'a'
  const phase = process.env.RECALC_PROFILE_PHASE ?? 'edit'
  const workbook = { a: () => distinctFormulas(45_455), b: () => sharedFormulas(50_000), c: () => lookups(50_000, 5_000), d: () => chain(10_000) }[which]!()
  const session = new Session()
  session.connect()
  await session.post('Profiler.enable')
  await session.post('Profiler.setSamplingInterval', { interval: 200 })
  if (phase === 'load') await session.post('Profiler.start')
  const engine = createHeadlessEngine({ workbook, perf: !process.env.RECALC_BENCH_STOCK, fast: process.env.RECALC_BENCH_FAST !== 'off' })
  const formula = engine.univerAPI.getFormula()
  await formula.onCalculationResultApplied(600_000)
  const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
  // Warm up once so the profile shows a steady-state edit.
  sheet.getRange('B101').setValue(3)
  await formula.onCalculationResultApplied(600_000)
  if (phase !== 'load') await session.post('Profiler.start')
  const started = performance.now()
  if (phase === 'full') formula.executeCalculation()
  else if (phase === 'edit') sheet.getRange('B102').setValue(5)
  await formula.onCalculationResultApplied(600_000)
  const elapsed = performance.now() - started
  const { profile } = await session.post('Profiler.stop')
  const out = process.env.RECALC_PROFILE_OUT
  if (out) writeFileSync(path.join(out, `recalc-${which}-${phase}.cpuprofile`), JSON.stringify(profile))
  console.info(`[profile] ${which} ${phase}: ${elapsed.toFixed(0)} ms\n${summarise(profile as never)}`)
  engine.dispose()
}, 900_000)
