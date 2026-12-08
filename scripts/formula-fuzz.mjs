/**
 * Fuzzes the formula engine for inputs that stop recalculation.
 *
 *   node scripts/formula-fuzz.mjs                 every function Univer declares or this repo adds, 0-3 arguments
 *   node scripts/formula-fuzz.mjs --names SWITCH,LET
 *   node scripts/formula-fuzz.mjs --stock         first list what halts the unguarded engine, and confirm it
 *   node scripts/formula-fuzz.mjs --heavy         also probe formulas that may exhaust time or memory
 *   node scripts/formula-fuzz.mjs --out report.json
 *
 * Each function is called with every combination of 0 to 3 arguments drawn from:
 * a number, text, TRUE, an empty cell, a range, an error, an array constant (and,
 * for up to two arguments, a LAMBDA). A list of malformed formulas runs as well.
 *
 * The engine runs in a child process. By default it is the engine as shipped, with
 * this repo's guard installed: after each batch a sentinel formula proves it still
 * calculates, and the guard reports every exception it absorbed. With `--stock` the
 * same formulas first run on the unguarded engine with a recorder, which lists every
 * input that throws (an exception during calculation is what halts the app), and one
 * example of each is then re-run on the untouched engine to confirm the halt.
 * If the child goes silent (an endless loop), the parent kills it and moves on.
 */
import { fork } from 'node:child_process'
import { writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { formulasFor, HEAVY, MALFORMED } from './lib/fuzz-cases.mjs'
import { declaredUniverFunctions } from './lib/univer-names.mjs'

const SILENCE_LIMIT_MS = 120_000

// ---------------------------------------------------------------------------
// Child: owns the engine
// ---------------------------------------------------------------------------

async function child() {
  const { createTsLoader } = await import('./lib/load-ts.mjs')
  const loader = await createTsLoader()
  const { createHeadlessEngine } = await loader.load('tests/parity/engine.ts')
  const { onGuardedError } = await loader.load('src/functions/engine-guard.ts')
  const { ErrorType, ErrorValueObject, IFormulaRuntimeService, Interpreter } = await import('@univerjs/engine-formula')

  // An exception the guard missed surfaces here; record it instead of dying so the batch is attributed.
  let escaped = []
  process.on('unhandledRejection', (error) => escaped.push(String(error?.stack ?? error).split('\n').slice(0, 3).join(' | ')))
  process.on('uncaughtException', (error) => escaped.push(String(error?.stack ?? error).split('\n').slice(0, 3).join(' | ')))
  const warn = console.warn
  console.warn = (...args) => (String(args[0]).startsWith('[formula guard]') ? undefined : warn(...args))

  /**
   * mode 'guarded': this repo's guard installed (what ships).
   * mode 'detect':  stock engine, with a recorder around the interpreter that notes every exception
   *                 and lets the run continue, so one pass lists every input that throws.
   * mode 'stock':   stock engine untouched, one formula per calculation, to confirm a real halt.
   */
  const run = async ({ id, formulas, mode }) => {
    const engine = createHeadlessEngine({ extensions: mode === 'guarded' })
    const sheet = engine.univerAPI.getActiveWorkbook().getActiveSheet()
    const injector = engine.univerAPI._injector
    const runtime = injector.get(IFormulaRuntimeService)
    const absorbed = []
    escaped = []
    const record = (where, error) => {
      absorbed.push({ where, formula: formulas[runtime.currentRow] ?? null, message: String(error?.message ?? error) })
    }
    const stop = onGuardedError(record)
    if (mode === 'detect') {
      const interpreter = injector.get(Interpreter)
      const execute = interpreter.execute.bind(interpreter)
      const executeAsync = interpreter.executeAsync.bind(interpreter)
      const where = (error) => /at (\w+)\.calculate/.exec(String(error?.stack))?.[1]?.toUpperCase() ?? 'formula'
      interpreter.execute = (nodeData) => {
        try {
          return execute(nodeData)
        } catch (error) {
          record(where(error), error)
          return ErrorValueObject.create(ErrorType.VALUE)
        }
      }
      interpreter.executeAsync = async (nodeData) => {
        try {
          return await executeAsync(nodeData)
        } catch (error) {
          record(where(error), error)
          return ErrorValueObject.create(ErrorType.VALUE)
        }
      }
    }
    let halted = null
    try {
      sheet.getRange('X1:Y3').setValues([[1, 2], [3, 4], [5, 6]])
      if (mode === 'stock') {
        // Stock mode: one formula per calculation, each on a fresh engine once one has halted.
        for (let i = 0; i < formulas.length; i++) {
          sheet.getRange(i, 0).setValue(formulas[i])
          await new Promise((resolve) => setTimeout(resolve, 150))
          sheet.getRange(i, 2).setValue('=20+22')
          await new Promise((resolve) => setTimeout(resolve, 250))
          if (sheet.getRange(i, 2).getValue() !== 42) {
            halted = formulas[i]
            break
          }
        }
      } else {
        sheet.getRange(0, 0, formulas.length, 1).setValues(formulas.map((formula) => [formula]))
        await engine.set({ C1: '=20+22' })
        if (engine.get('C1') !== 42) halted = '(batch)'
        // A second edit proves the engine accepts further work after the batch.
        await engine.set({ C2: '=C1+1' })
        if (engine.get('C2') !== 43) halted = '(batch)'
      }
    } catch (error) {
      halted = halted ?? `(batch) ${error.message}`
    }
    stop()
    try {
      engine.dispose()
    } catch {
      // A halted engine may not dispose cleanly; the next batch gets a new one anyway.
    }
    process.send({ id, count: formulas.length, absorbed, escaped, halted })
  }

  let queue = Promise.resolve()
  process.on('message', (job) => {
    if (job === 'exit') return queue.then(() => loader.close()).then(() => process.exit(0))
    queue = queue.then(() => run(job))
  })
  process.send('ready')
}

// ---------------------------------------------------------------------------
// Parent: schedules batches and survives a hung child
// ---------------------------------------------------------------------------

function startChild() {
  const proc = fork(fileURLToPath(import.meta.url), ['--child'], { stdio: ['ignore', 'inherit', 'inherit', 'ipc'] })
  const ready = new Promise((resolve) => proc.once('message', resolve))
  return { proc, ready }
}

async function runJobs(jobs, mode) {
  const stock = mode === 'stock'
  const results = []
  let worker = startChild()
  await worker.ready
  for (const job of jobs) {
    const result = await new Promise((resolve) => {
      const timer = setTimeout(() => resolve({ id: job.id, count: job.formulas.length, absorbed: [], escaped: [], hung: true }), SILENCE_LIMIT_MS)
      worker.proc.once('message', (message) => {
        clearTimeout(timer)
        resolve(message)
      })
      worker.proc.send({ ...job, mode })
    })
    results.push(result)
    // Stock mode halts by design, and a halted engine can leave timers behind: start clean each time.
    if (result.hung || stock) {
      worker.proc.kill('SIGKILL')
      worker = startChild()
      await worker.ready
    }
  }
  worker.proc.send('exit')
  return results
}

/** Functions this repo registers, some of which Univer does not declare at all. */
async function customFunctionNames() {
  const { createTsLoader } = await import('./lib/load-ts.mjs')
  const loader = await createTsLoader()
  const { customFunctions } = await loader.load('src/functions/index.ts')
  await loader.close()
  return customFunctions.map(([, name]) => String(name))
}

async function main() {
  const args = process.argv.slice(2)
  const option = (flag) => (args.includes(flag) ? args[args.indexOf(flag) + 1] : undefined)
  const stock = args.includes('--stock')
  const only = option('--names')?.split(',')
  const names = only ?? [...new Set([...declaredUniverFunctions().map((f) => f.name), ...(await customFunctionNames())])]
  const started = Date.now()

  const jobs = names.map((name) => ({ id: name, formulas: formulasFor(name) }))
  if (!only) for (let i = 0; i < MALFORMED.length; i += 50) jobs.push({ id: `(malformed ${i / 50 + 1})`, formulas: MALFORMED.slice(i, i + 50) })
  if (args.includes('--heavy')) for (const formula of HEAVY) jobs.push({ id: `(heavy) ${formula}`, formulas: [formula] })

  const summarise = (results) => {
    // One representative per (function, message): the full list repeats the same defect hundreds of times.
    const distinct = new Map()
    for (const r of results) {
      for (const a of r.absorbed) {
        const key = `${a.where}\u0000${a.message}`
        const entry = distinct.get(key) ?? { where: a.where, message: a.message, count: 0, examples: [] }
        entry.count++
        if (a.formula && entry.examples.length < 3 && !entry.examples.includes(a.formula)) entry.examples.push(a.formula)
        distinct.set(key, entry)
      }
    }
    return {
      total: results.reduce((sum, r) => sum + r.count, 0),
      halts: results.filter((r) => r.halted || r.hung).map((r) => ({ batch: r.id, reason: r.hung ? 'no response (endless loop or out of memory)' : r.halted })),
      escaped: results.filter((r) => r.escaped.length).map((r) => ({ batch: r.id, error: r.escaped[0] })),
      calls: results.reduce((sum, r) => sum + r.absorbed.length, 0),
      distinct: [...distinct.values()],
    }
  }
  const print = (title, summary) => {
    console.log(`\n${title}: ${summary.total} formulas`)
    console.log(`  batches where the engine stopped calculating: ${summary.halts.length}`)
    for (const h of summary.halts) console.log(`    HALT ${h.batch}: ${h.reason}`)
    console.log(`  exceptions that escaped: ${summary.escaped.length}`)
    for (const e of summary.escaped) console.log(`    ESCAPED in ${e.batch}: ${e.error}`)
    console.log(`  exceptions caught: ${summary.calls} calls, ${summary.distinct.length} distinct`)
    for (const d of summary.distinct) console.log(`    ${d.where}: ${d.message} (x${d.count}) e.g. ${d.examples.join('   ')}`)
  }

  // 1. Stock engine with a recorder: every formula here that throws would halt the app without the guard.
  let stockSummary = null
  let confirmed = []
  if (stock) {
    stockSummary = summarise(await runJobs(jobs, 'detect'))
    print('Stock engine (exceptions recorded, each one halts recalculation in the app)', stockSummary)
    const examples = [...new Set(stockSummary.distinct.map((d) => d.examples[0]).filter(Boolean))]
    console.log(`\nConfirming ${examples.length} representative formulas against the untouched stock engine...`)
    const stockResults = await runJobs(examples.map((formula) => ({ id: formula, formulas: [formula] })), 'stock')
    confirmed = stockResults.map((r) => ({ formula: r.id, haltsStockEngine: Boolean(r.halted || r.hung) }))
    for (const c of confirmed) console.log(`  ${c.haltsStockEngine ? 'HALTS ' : 'ok    '} ${c.formula}`)
  }

  // 2. The engine as shipped, guard installed: nothing may halt and nothing may escape.
  const guarded = summarise(await runJobs(jobs, 'guarded'))
  print('Guarded engine (as shipped)', guarded)
  console.log(`\n${names.length} functions, ${((Date.now() - started) / 1000).toFixed(0)} s.`)

  const out = option('--out')
  if (out) {
    writeFileSync(out, JSON.stringify({ functions: names.length, stock: stockSummary, confirmed, guarded }, null, 2))
    console.log(`\nWrote ${out}`)
  }
  process.exit(guarded.halts.length || guarded.escaped.length ? 1 : 0)
}

if (process.argv.includes('--child')) await child()
else if (import.meta.url === `file://${process.argv[1]}` || fileURLToPath(import.meta.url) === process.argv[1]) await main()
