/**
 * The same fuzz as scripts/formula-fuzz.mjs, run inside the real app (UI thread plus
 * formula Web Worker) to confirm the Node result where it matters.
 *
 * With the dev server running (`npm run dev`), in the browser console:
 *
 *   const fuzz = await import('/scripts/formula-fuzz-browser.mjs')
 *   fuzz.start()            // resumes where it left off; fuzz.start({ reset: true }) starts over
 *   fuzz.status()           // { done, total, halts: [...] }
 *
 * A halt is detected by entering a sentinel formula after each batch and checking that
 * it calculates. When one is found the page reloads (a halted engine never recovers);
 * progress lives in sessionStorage, so call start() again after the reload to continue
 * past the batch that halted. Halting batches are then narrowed with fuzz.bisect(id).
 */
import { formulasFor, MALFORMED } from './lib/fuzz-cases.mjs'

const CATEGORIES = [
  'array', 'compatibility', 'cube', 'database', 'date', 'engineering', 'financial', 'information',
  'logical', 'lookup', 'math', 'meta', 'statistical', 'text', 'web',
]
const KEY = 'formula-fuzz'
const SENTINEL = 'W1'
const SENTINEL_TIMEOUT_MS = 20_000

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))
const load = () => JSON.parse(sessionStorage.getItem(KEY) ?? '{"next":0,"halts":[],"formulas":0}')
const save = (state) => sessionStorage.setItem(KEY, JSON.stringify(state))

async function declaredNames() {
  const names = []
  for (const category of CATEGORIES) {
    const url = `/node_modules/@univerjs/engine-formula/lib/types/functions/${category}/function-names.d.ts?raw`
    const source = (await import(/* @vite-ignore */ url)).default
    for (const match of source.matchAll(/^\s+[A-Z0-9_]+ = "([^"]+)"/gm)) names.push(match[1])
  }
  return names
}

async function batches() {
  // Univer's declared names plus the functions this repo registers.
  const { customFunctions } = await import('/src/functions/index.ts')
  const names = [...new Set([...(await declaredNames()), ...customFunctions.map(([, name]) => String(name))])]
  const jobs = names.map((name) => ({ id: name, formulas: formulasFor(name) }))
  for (let i = 0; i < MALFORMED.length; i += 50) jobs.push({ id: `(malformed ${i / 50 + 1})`, formulas: MALFORMED.slice(i, i + 50) })
  return jobs
}

function sheet() {
  return window.__sheet.getActiveWorkbook().getActiveSheet()
}

/** Enters `formulas` in column A, then a sentinel; resolves true when the sentinel calculated. */
async function survives(formulas, token) {
  const ws = sheet()
  ws.getRange('X1:Y3').setValues([[1, 2], [3, 4], [5, 6]])
  ws.getRange(0, 0, formulas.length, 1).setValues(formulas.map((formula) => [formula]))
  await sleep(50)
  ws.getRange(SENTINEL).setValue(`=${token}+1`)
  const deadline = Date.now() + SENTINEL_TIMEOUT_MS
  while (Date.now() < deadline) {
    if (ws.getRange(SENTINEL).getDisplayValue() === String(token + 1)) return true
    await sleep(25)
  }
  return false
}

let running = false

export async function start({ reset = false } = {}) {
  if (reset) sessionStorage.removeItem(KEY)
  if (running) return 'already running'
  running = true
  const jobs = await batches()
  const state = load()
  state.total = jobs.length
  while (state.next < jobs.length) {
    const job = jobs[state.next]
    const ok = await survives(job.formulas, state.next)
    state.next++
    state.formulas += job.formulas.length
    if (!ok) {
      state.halts.push(job.id)
      save(state)
      // A halted engine does not recover; reload and let the caller resume after this batch.
      location.reload()
      return 'halted'
    }
    save(state)
  }
  state.finished = true
  save(state)
  running = false
  return 'finished'
}

export function status() {
  const state = load()
  return { done: state.next, total: state.total ?? null, formulas: state.formulas, halts: state.halts, finished: Boolean(state.finished), running }
}

/** Finds one formula in a halting batch, reloading as it goes. Call repeatedly until it returns a formula. */
export async function bisect(id) {
  const job = (await batches()).find((candidate) => candidate.id === id)
  if (!job) throw new Error(`No batch named ${id}`)
  const key = `${KEY}-bisect-${id}`
  const state = JSON.parse(sessionStorage.getItem(key) ?? JSON.stringify({ lo: 0, hi: job.formulas.length }))
  if (state.hi - state.lo <= 1) return job.formulas[state.lo]
  const mid = (state.lo + state.hi) >> 1
  const ok = await survives(job.formulas.slice(state.lo, mid), 1)
  sessionStorage.setItem(key, JSON.stringify(ok ? { lo: mid, hi: state.hi } : { lo: state.lo, hi: mid }))
  if (!ok) location.reload()
  return null
}
