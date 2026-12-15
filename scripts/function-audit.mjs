/**
 * Function coverage audit: Microsoft Excel's function list against what this app calculates.
 *
 *   node scripts/function-audit.mjs            print the report and write docs/function-coverage.md
 *   node scripts/function-audit.mjs --check    exit 1 if an Excel function is neither implemented nor
 *                                              listed as unsupported on purpose
 *
 * "Implemented" is measured, not read from a list: each name is called on the real
 * engine with no arguments, and `#NAME?` means the engine does not know it. This runs
 * twice, on the stock Univer engine and with this repo's functions, to show the difference.
 */
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { createTsLoader, repoRoot } from './lib/load-ts.mjs'
import { declaredUniverFunctions, engineVersion } from './lib/univer-names.mjs'

const REPORT_PATH = join(repoRoot, 'docs/function-coverage.md')
const KNOWN_DIFFERENCES_PATH = join(repoRoot, 'tests/parity/known-differences.json')

/** Names that need arguments to show they work: a bare call is a syntax matter, not a missing function. */
// SWITCH is here because a bare =SWITCH() halts the stock engine (the bug engine-guard.ts exists for).
const PROBES = { LAMBDA: '=LAMBDA(x,x+1)(1)', LET: '=LET(x,1,x+1)', SWITCH: '=SWITCH(1,1,2)' }
/** Univer's internal operator names; never typed by users and not functions in Excel's list. */
const INTERNAL = new Set(['COMPARE', 'DIVIDED', 'MINUS', 'MULTIPLY', 'PLUS', 'UNION', 'CUBE'])

const loader = await createTsLoader()
const { createHeadlessEngine } = await loader.load('tests/parity/engine.ts')
const { CAVEATS, EXCEL_FUNCTIONS, NOT_SUPPORTED } = await loader.load('src/functions/excel-functions.ts')
const parityCases = Object.values((await loader.load('tests/parity/suite.ts')).GROUPS).flat().length
const { customFunctions, customFunctionDescriptions } = await loader.load('src/functions/index.ts')
const { FunctionType, IFunctionService } = await import('@univerjs/engine-formula')

async function measure(names, extensions) {
  const engine = createHeadlessEngine({ extensions })
  const registered = new Set(engine.univerAPI._injector.get(IFunctionService).getExecutors().keys())
  const results = await engine.evaluateAll(names.map((name) => PROBES[name] ?? `=${name}()`))
  engine.dispose()
  const implemented = new Set(names.filter((name, i) => results[i] !== '#NAME?'))
  return { implemented, registered }
}

const declared = declaredUniverFunctions().filter((f) => !INTERNAL.has(f.name))
const declaredNames = new Set(declared.map((f) => f.name))
const excel = EXCEL_FUNCTIONS
const excelNames = new Set(excel.map((f) => f.name))
const custom = new Set(customFunctions.map(([, name]) => String(name)))
const described = new Set(customFunctionDescriptions.map((d) => d.functionName))

// Probe every name either side knows, so nothing is assumed from a declaration.
const allNames = [...new Set([...declaredNames, ...excelNames, ...custom])].filter((name) => !name.startsWith('.'))
const stock = await measure(allNames, false)
const shipped = await measure(allNames, true)
await loader.close()

const listed = excel.filter((f) => f.listed)
const supplement = excel.filter((f) => !f.listed)
const sortNames = (names) => [...names].sort((a, b) => a.localeCompare(b))

const state = (f) => ({
  ...f,
  declared: declaredNames.has(f.name),
  stock: stock.implemented.has(f.name),
  shipped: shipped.implemented.has(f.name),
  reason: NOT_SUPPORTED[f.name],
})
const rows = excel.map(state)
const count = (list, test) => list.filter(test).length

const missingEntirely = rows.filter((r) => !r.declared && !r.stock)
const declaredUnimplemented = rows.filter((r) => r.declared && !r.stock)
const addedHere = rows.filter((r) => !r.stock && r.shipped)
const replacedHere = sortNames([...custom].filter((name) => stock.implemented.has(name)))
const extraHere = sortNames([...custom].filter((name) => !excelNames.has(name) && !stock.implemented.has(name)))
const unsupported = rows.filter((r) => !r.shipped)
const unexplained = unsupported.filter((r) => !r.reason)
const staleReasons = Object.keys(NOT_SUPPORTED).filter((name) => shipped.implemented.has(name) || !excelNames.has(name))
const nonExcel = sortNames(declared.filter((f) => !excelNames.has(f.name)).map((f) => f.name))
const nonExcelImplemented = nonExcel.filter((name) => shipped.implemented.has(name))
const undescribed = sortNames([...custom].filter((name) => !described.has(name) && !stock.implemented.has(name)))

const byCategory = new Map()
for (const r of rows.filter((row) => row.listed)) {
  const entry = byCategory.get(r.category) ?? { total: 0, stock: 0, shipped: 0 }
  entry.total++
  if (r.stock) entry.stock++
  if (r.shipped) entry.shipped++
  byCategory.set(r.category, entry)
}

const pct = (n, total) => `${((100 * n) / total).toFixed(1)}%`
const list = (names) => (names.length ? names.map((n) => `\`${n}\``).join(', ') : '(none)')

let knownDifferences = []
if (existsSync(KNOWN_DIFFERENCES_PATH)) knownDifferences = JSON.parse(readFileSync(KNOWN_DIFFERENCES_PATH, 'utf8'))

const lines = []
const out = (text = '') => lines.push(text)

out('# Function coverage')
out()
out('Generated by `node scripts/function-audit.mjs`. Do not edit by hand; edit the data it reads')
out('(`src/functions/excel-functions.ts`, `src/functions/index.ts`, `tests/parity/known-differences.json`) and run it again.')
out()
out(`Engine: Univer \`@univerjs/engine-formula\` ${engineVersion()}. "Implemented" is measured by calling each function on the`)
out('real engine with no arguments: `#NAME?` means the engine does not know the name. It says a function exists,')
out('not that every result matches Excel; that is what the parity suite (`tests/parity/`) and the last section are for.')
out()
out('## Summary')
out()
out('| | Count |')
out('|---|---:|')
out(`| Excel functions on Microsoft's alphabetical list | ${listed.length} |`)
out(`| ... implemented by stock Univer | ${count(rows, (r) => r.listed && r.stock)} (${pct(count(rows, (r) => r.listed && r.stock), listed.length)}) |`)
out(`| ... implemented in this app (Univer + \`src/functions\`) | ${count(rows, (r) => r.listed && r.shipped)} (${pct(count(rows, (r) => r.listed && r.shipped), listed.length)}) |`)
out(`| ... not supported, on purpose | ${count(rows, (r) => r.listed && !r.shipped && r.reason)} |`)
out(`| ... not supported, no reason recorded (must be 0) | ${count(unexplained, (r) => r.listed)} |`)
out(`| Function names Univer declares (excluding ${INTERNAL.size} internal operator names) | ${declared.length} |`)
out(`| ... of which are Excel functions | ${count(declared, (f) => excelNames.has(f.name))} |`)
out(`| ... of which are not in Excel (Google Sheets style and Univer's own) | ${nonExcel.length} |`)
out(`| Excel functions missing from Univer entirely (not even declared) | ${missingEntirely.length} |`)
out(`| Excel functions Univer declares but does not implement | ${declaredUnimplemented.length} |`)
out(`| Excel functions added by this repo | ${addedHere.length} |`)
out(`| Univer functions replaced by this repo (corrected behaviour) | ${replacedHere.length} |`)
out()
out(`Outside Microsoft's page, ${supplement.length} more Excel functions are tracked from general knowledge (unverified): ${list(supplement.map((f) => f.name))}.`)
out(`Of those, ${count(rows, (r) => !r.listed && r.shipped)} are implemented here.`)
out()
out('### By category')
out()
out('| Category | Excel | Stock Univer | This app |')
out('|---|---:|---:|---:|')
for (const [category, entry] of [...byCategory].sort((a, b) => a[0].localeCompare(b[0]))) {
  out(`| ${category} | ${entry.total} | ${entry.stock} | ${entry.shipped} |`)
}
out()
out('## Excel functions missing from Univer entirely')
out()
out('Not declared by Univer and unknown to its engine.')
out()
out('| Function | Category | Since | Status here |')
out('|---|---|---|---|')
for (const r of missingEntirely) out(`| \`${r.name}\` | ${r.category} | ${r.since} | ${r.shipped ? 'implemented in `src/functions`' : 'not supported'} |`)
out()
out('## Excel functions Univer declares but does not implement')
out()
out('Univer lists the name (so it autocompletes) but the stock engine returns `#NAME?`.')
out()
out('| Function | Category | Since | Status here |')
out('|---|---|---|---|')
for (const r of declaredUnimplemented) out(`| \`${r.name}\` | ${r.category} | ${r.since} | ${r.shipped ? 'implemented in `src/functions`' : 'not supported'} |`)
out()
out('## What this repo adds')
out()
out(`Implemented here because Univer lacks them (${addedHere.length}): ${list(addedHere.map((r) => r.name))}.`)
out()
out(`Registered over Univer's own implementation to correct its results (${replacedHere.length}): ${list(replacedHere)}.`)
if (extraHere.length) {
  out()
  out(`Not Excel functions, added for this app (${extraHere.length}); listed under "App functions" below.`)
}
out()
out('Independently of individual functions, `src/functions/engine-guard.ts` keeps an exception in any formula from')
out('stopping recalculation for the whole workbook (see the comment at the top of that file).')
out()
out('## App functions')
out()
out('Functions this app adds that Excel does not have. They are not counted against Microsoft\'s list above. Names starting')
out('with `__` are internal (formulas are rewritten to them) and never typed. Excel does not know any of them; how each')
out('is written to `.xlsx` is in `src/io/xlsx/whatif.ts` (`formulaFilter`) and the feature\'s own part writer.')
out()
out('| Function | Category | Summary |')
out('|---|---|---|')
const descriptionOf = new Map(customFunctionDescriptions.map((d) => [d.functionName, d]))
for (const name of extraHere) {
  const d = descriptionOf.get(name)
  const category = name.startsWith('__') ? 'Internal' : d ? FunctionType[d.functionType] : ''
  out(`| \`${name}\` | ${category} | ${(d?.abstract ?? '').replaceAll('|', '\\|')} |`)
}
out()
out('## Not supported, on purpose')
out()
out('| Function | Category | Reason |')
out('|---|---|---|')
for (const r of unsupported.filter((row) => row.reason)) out(`| \`${r.name}\` | ${r.category} | ${r.reason} |`)
if (unexplained.length) {
  out()
  out(`**Unexplained gaps (${unexplained.length}):** ${list(unexplained.map((r) => r.name))}. Implement them or add a reason to \`NOT_SUPPORTED\`.`)
}
out()
out('## Univer functions that are not in Excel')
out()
out(`Kept as they are; they do not collide with Excel names. ${nonExcelImplemented.length} of ${nonExcel.length} are implemented.`)
out()
out(list(nonExcel))
out()
out('## Known differences from Excel')
out()
if (knownDifferences.length) {
  out('Found by the parity suite (`tests/parity/`), which keeps each of these as an expected failure so it stays visible.')
  out()
  out('| Formula | Excel | This app | Note |')
  out('|---|---|---|---|')
  const cell = (value) => String(typeof value === 'string' ? value : JSON.stringify(value)).replaceAll('|', '\\|')
  for (const d of knownDifferences) out(`| \`${cell(d.formula)}\` | ${cell(d.excel)} | ${cell(d.actual)} | ${cell(d.note ?? '')} |`)
} else {
  out('None recorded yet.')
}
out()
out(`The parity suite has ${parityCases} cases with Excel's documented or closed-form results; ${parityCases - knownDifferences.length} match`)
out('(relative tolerance 1e-9, or 1e-7 for the iterative IRR, XIRR, RATE, YIELD, ODDFYIELD and ODDLYIELD). `node scripts/parity-diff.mjs --stock` shows')
out('what stock Univer gets wrong without the corrections in `src/functions`.')
out()
out('## Implemented, with caveats')
out()
out('These work, but could not be compared with Excel itself, or deliberately behave differently.')
out()
out('| Function | Caveat |')
out('|---|---|')
for (const [name, caveat] of Object.entries(CAVEATS)) out(`| \`${name}\` | ${caveat.replaceAll('|', '\\|')} |`)
out()

const report = lines.join('\n')
if (!process.argv.includes('--check')) writeFileSync(REPORT_PATH, report)

console.log(report.split('\n## Excel functions missing')[0])
console.log(`Missing entirely (${missingEntirely.length}): ${missingEntirely.map((r) => r.name).join(' ')}`)
console.log(`Declared, not implemented (${declaredUnimplemented.length}): ${declaredUnimplemented.map((r) => r.name).join(' ')}`)
console.log(`Added here (${addedHere.length}): ${addedHere.map((r) => r.name).join(' ')}`)
console.log(`Replaced here (${replacedHere.length}): ${replacedHere.join(' ')}`)
console.log(`Unsupported with a reason (${unsupported.length - unexplained.length}); without (${unexplained.length}): ${unexplained.map((r) => r.name).join(' ')}`)
if (staleReasons.length) console.log(`NOT_SUPPORTED entries that are implemented or not Excel functions: ${staleReasons.join(' ')}`)
if (undescribed.length) console.log(`Added functions without autocomplete help: ${undescribed.join(' ')}`)
if (!process.argv.includes('--check')) console.log(`\nWrote ${REPORT_PATH}`)

process.exit(process.argv.includes('--check') && (unexplained.length || staleReasons.length || undescribed.length) ? 1 : 0)
