/**
 * Evaluates formulas on the real engine from the command line, with this repo's
 * functions and guard installed. Prints everything a formula spills.
 *
 *   node scripts/eval-formula.mjs '=SUM(1,2)' '=SEQUENCE(2,3)'
 *   node scripts/eval-formula.mjs --stock '=SWITCH(1,1,"a")'     stock engine, no extensions
 *   node scripts/eval-formula.mjs --set A1=5 --set A2=7 '=A1*A2'
 */
import { createTsLoader } from './lib/load-ts.mjs'

const args = process.argv.slice(2)
const stock = args.includes('--stock')
const cells = {}
const formulas = []
for (let i = 0; i < args.length; i++) {
  if (args[i] === '--stock') continue
  if (args[i] === '--set') {
    const [address, ...value] = args[++i].split('=')
    const text = value.join('=')
    cells[address] = text !== '' && !Number.isNaN(Number(text)) ? Number(text) : text
  } else formulas.push(args[i])
}

const loader = await createTsLoader()
const { createHeadlessEngine } = await loader.load('tests/parity/engine.ts')
const engine = createHeadlessEngine({ extensions: !stock })
if (Object.keys(cells).length) await engine.set(cells)
for (const formula of formulas) {
  try {
    console.log(formula, '=>', JSON.stringify(await engine.evaluateArray(formula)))
  } catch (error) {
    console.log(formula, '=> (no result)', error.message)
    break
  }
}
await loader.close()
process.exit(0)
